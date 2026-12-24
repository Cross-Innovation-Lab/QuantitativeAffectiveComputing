import re
import unicodedata
from collections import OrderedDict
from pathlib import Path

import pandas as pd

# --- User settings ---
input_xlsx = "step2_4datasets.xlsx"
output_xlsx = "step3_merged_final_dedup.xlsx"
audit_xlsx = "step3_merged_final_dedup_audit.xlsx"

doi_col = "DOI"
author_col = "Authors"
title_col = "Title"
year_col = "Year"
keywords_col = "Keywords"
url_col = "Url"

# If True, rows without DOI can be deduplicated by strong fallback key.
DEDUP_NO_DOI_BY_FALLBACK = True

# If True, rows without DOI can join a DOI row when strong fallback key points to exactly one DOI.
ALLOW_NO_DOI_TO_JOIN_DOI = True

MISSING_STRINGS = {"", "nan", "none", "nat", "null", "<na>"}

def is_missing(value) -> bool:
    """Robust missing-value check for np.nan, pd.NA, None, and empty-like strings."""
    if pd.isna(value):
        return True
    return str(value).strip().lower() in MISSING_STRINGS


def safe_str(value) -> str:
    return "" if is_missing(value) else str(value).strip()


# --- Helper function to convert to initials + last name format for display ---
def convert_to_initials_lastname(author_string):
    """
    Convert common author formats to: Initial(s). Lastname.

    This is used for output readability only. Deduplication uses a separate author
    signature based on last names, to avoid making the key depend on display conversion.
    """
    if is_missing(author_string):
        return ""

    authors = str(author_string).strip()
    authors = re.sub(r"\s+and\s+", "; ", authors, flags=re.IGNORECASE)
    authors = re.sub(r"\s*&\s*", "; ", authors)

    if ";" in authors:
        author_list = [a.strip() for a in authors.split(";") if a.strip()]
    elif "," in authors and not re.search(r",\s*[A-Z](?:\.[A-Z])*\.?(?:\s|$)", authors):
        # Split by comma only when it does not look like Last, F.M.
        author_list = [a.strip() for a in authors.split(",") if a.strip()]
    else:
        author_list = [authors]

    standardized_authors = []

    for author in author_list:
        if not author:
            continue

        # Already like X. Liu or D.R. Sale
        if re.match(r"^([A-Z](?:\.[A-Z])*\.?)\s+[A-Z][a-zA-Z\-']+$", author):
            standardized_authors.append(author)
            continue

        # Lastname, Firstname / Lastname, Initials
        if "," in author:
            parts = [p.strip() for p in author.split(",") if p.strip()]
            if len(parts) >= 2:
                last_name = normalize_name_case(parts[0])
                first_part = parts[1]
                if "." in first_part:
                    initials = re.sub(r"\s+", "", first_part)
                    standardized_authors.append(f"{initials} {last_name}")
                elif re.fullmatch(r"[A-Z]+", first_part):
                    initials = ".".join(list(first_part)) + "."
                    standardized_authors.append(f"{initials} {last_name}")
                else:
                    name_parts = re.split(r"[\s\-]+", first_part)
                    initials = " ".join(part[0].upper() + "." for part in name_parts if part and part[0].isalpha())
                    standardized_authors.append(f"{initials} {last_name}" if initials else author)
            else:
                standardized_authors.append(author)
            continue

        # Firstname Lastname / LAST INITIAL
        if " " in author:
            parts = author.split()
            if len(parts) == 2:
                first_part, last_part = parts
                if first_part.isupper() and len(last_part) == 1:
                    standardized_authors.append(f"{last_part[0].upper()}. {normalize_name_case(first_part)}")
                elif re.match(r"^[A-Za-z]\.$", last_part):
                    standardized_authors.append(f"{last_part[0].upper()}. {normalize_name_case(first_part)}")
                elif "." in first_part:
                    standardized_authors.append(f"{first_part} {normalize_name_case(last_part)}")
                else:
                    standardized_authors.append(f"{first_part[0].upper()}. {normalize_name_case(last_part)}")
            elif len(parts) > 2:
                if any("." in part for part in parts):
                    standardized_authors.append(" ".join(parts))
                else:
                    standardized_authors.append(f"{parts[0][0].upper()}. {normalize_name_case(parts[-1])}")
            else:
                standardized_authors.append(author)
            continue

        standardized_authors.append(normalize_name_case(author))

    return "; ".join(standardized_authors)


def normalize_name_case(name: str) -> str:
    """Title-case simple name tokens while preserving hyphenated names reasonably."""
    name = safe_str(name)
    if not name:
        return ""
    return "-".join(token[:1].upper() + token[1:].lower() for token in name.split("-"))


# --- Year, DOI, keyword, and key normalization ---
def extract_year(year_value):
    if is_missing(year_value):
        return ""
    year_match = re.search(r"\b(19|20)\d{2}\b", str(year_value))
    return year_match.group() if year_match else ""


def standardize_keywords(keywords):
    if is_missing(keywords):
        return ""
    kws = [kw.strip() for kw in re.split(r"[;,|]", str(keywords)) if kw.strip()]
    seen = set()
    unique = []
    for kw in kws:
        key = normalize_text_for_key(kw)
        if key and key not in seen:
            seen.add(key)
            unique.append(kw)
    return ", ".join(unique)


def normalize_doi(value):
    """Normalize DOI regardless of whether it appears as DOI, doi:..., or URL."""
    if is_missing(value):
        return ""
    s = str(value).strip()
    s = re.sub(r"^https?://(?:dx\.)?doi\.org/", "", s, flags=re.IGNORECASE)
    s = re.sub(r"^doi\s*:\s*", "", s, flags=re.IGNORECASE)
    m = re.search(r"10\.\d{4,9}/\S+", s, flags=re.IGNORECASE)
    if not m:
        return ""
    doi = m.group(0).strip().lower()
    doi = doi.rstrip(".,;:)]}")
    return doi


def extract_doi_from_url(url):
    return normalize_doi(url)


def normalize_text_for_key(value):
    """Aggressive but Unicode-aware text normalization for keys."""
    if is_missing(value):
        return ""
    s = str(value).strip().lower()
    s = unicodedata.normalize("NFKD", s)
    s = s.replace("&amp;", "and")
    s = re.sub(r"[^\w]+", "", s, flags=re.UNICODE)
    return s


def split_authors(author_string):
    """Split common author-list formats without over-splitting Last, First."""
    if is_missing(author_string):
        return []
    s = str(author_string).strip()
    s = re.sub(r"\s+and\s+", ";", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*&\s*", ";", s)
    if ";" in s:
        return [a.strip() for a in s.split(";") if a.strip()]
    # Comma-separated author lists are ambiguous. Split only if there are many comma chunks
    # and they do not resemble Last, First pairs.
    chunks = [c.strip() for c in s.split(",") if c.strip()]
    if len(chunks) > 2 and not re.search(r",\s*[A-Z](?:[a-z]+|\.)", s):
        return chunks
    return [s]


def author_last_name(author):
    """Extract a conservative last-name token from one author string."""
    if is_missing(author):
        return ""
    a = str(author).strip()

    if "," in a:
        # Last, First
        last = a.split(",", 1)[0].strip()
    else:
        parts = a.split()
        if len(parts) == 2 and parts[0].isupper() and len(parts[1]) == 1:
            # FU H -> Fu
            last = parts[0]
        elif len(parts) == 2 and re.fullmatch(r"[A-Za-z]\.?", parts[1]):
            # Lian Y. -> Lian; common in CJK bibliographic formats
            last = parts[0]
        elif len(parts) >= 2:
            # Y. Wu / Yiming Wu -> Wu
            last = parts[-1]
        else:
            last = a

    last = re.sub(r"[^A-Za-z\-']+", "", last)
    return normalize_text_for_key(last)


def author_signature(author_string, max_authors=3):
    """
    Build an author signature from first few last names plus author count.
    This reduces false matches from initials while still tolerating first-name formats.
    """
    authors = split_authors(author_string)
    last_names = [author_last_name(a) for a in authors]
    last_names = [n for n in last_names if n]
    if not last_names:
        return ""
    return "+".join(last_names[:max_authors]) + f"::n{len(last_names)}"


def strong_fallback_key(row):
    """
    Conservative fallback key: title + year + author signature.
    Returns empty string when the key would be unsafe.
    """
    title = normalize_text_for_key(row.get(title_col, ""))
    year = extract_year(row.get(year_col, ""))
    authors = author_signature(row.get("_Authors_original", row.get(author_col, "")))

    # Title is mandatory. Year and author signature are required to reduce false deletion.
    if not title or not year or not authors:
        return ""
    return f"{title}||{authors}||{year}"


def choose_best_value(series):
    """Choose the longest non-missing value, which usually keeps the most informative field."""
    values = [v for v in series if not is_missing(v)]
    if not values:
        return ""
    return max(values, key=lambda x: len(str(x)))


def merge_unique_list(values, separator=", "):
    seen = OrderedDict()
    for value in values:
        if is_missing(value):
            continue
        parts = [p.strip() for p in str(value).split(separator) if p.strip()] if separator in str(value) else [str(value).strip()]
        for part in parts:
            key = normalize_text_for_key(part)
            if key and key not in seen:
                seen[key] = part
    return separator.join(seen.values())


# --- Load and process sheets ---
all_sheets = pd.read_excel(input_xlsx, sheet_name=None)
df_list = []

print("Processing sheets and standardizing fields:")
print("-" * 50)

for sheet_index, (sheet_name, df) in enumerate(all_sheets.items()):
    df = df.copy()
    print(f"\nSheet: {sheet_name}")
    print(f"  Original shape: {df.shape}")

    # Ensure required columns exist.
    for col in [doi_col, author_col, title_col, year_col, keywords_col]:
        if col not in df.columns:
            print(f"  Warning: '{col}' column not found; created empty column")
            df[col] = ""

    df["_row_id"] = [f"{sheet_name}::{i}" for i in range(len(df))]
    df["_Authors_original"] = df[author_col]
    df["_Title_original"] = df[title_col]

    # Normalize DOI from DOI field for all sheets, and from URL where possible.
    df[doi_col] = df[doi_col].apply(normalize_doi)
    if url_col in df.columns:
        url_doi = df[url_col].apply(extract_doi_from_url)
        df[doi_col] = [d if d else u for d, u in zip(df[doi_col], url_doi)]
        print("  DOI normalized and extracted from Url where possible")
    else:
        print("  DOI normalized")

    if len(df) > 0:
        print(f"  Original author sample: {df[author_col].iloc[0]}")

    df[author_col] = df[author_col].apply(convert_to_initials_lastname)

    if len(df) > 0:
        print(f"  Converted author sample: {df[author_col].iloc[0]}")

    df[year_col] = df[year_col].apply(extract_year)
    df[keywords_col] = df[keywords_col].apply(standardize_keywords)
    df["Sheet"] = sheet_name
    df_list.append(df)

merged_df = pd.concat(df_list, ignore_index=True)
print(f"\n{'=' * 50}")
print(f"Total rows after merging: {len(merged_df)}")


# --- Merge and deduplicate ---
def merge_and_dedup(df):
    df = df.copy()

    df["fallback_key"] = df.apply(strong_fallback_key, axis=1)

    # Map strong fallback keys to a unique DOI only when there is no DOI conflict.
    doi_rows = df[df[doi_col] != ""].copy()
    doi_counts = doi_rows[doi_rows["fallback_key"] != ""].groupby("fallback_key")[doi_col].nunique()
    unique_doi_fallbacks = set(doi_counts[doi_counts == 1].index)
    fallback_to_doi = (
        doi_rows[doi_rows["fallback_key"].isin(unique_doi_fallbacks)]
        .drop_duplicates(subset=["fallback_key"])
        .set_index("fallback_key")[doi_col]
        .to_dict()
    )

    def dedup_key_for_row(row):
        doi = row[doi_col]
        fallback = row["fallback_key"]
        if doi:
            return f"doi::{doi}"
        if ALLOW_NO_DOI_TO_JOIN_DOI and fallback and fallback in fallback_to_doi:
            return f"doi::{fallback_to_doi[fallback]}"
        if DEDUP_NO_DOI_BY_FALLBACK and fallback:
            return f"fallback::{fallback}"
        # Unsafe fallback: preserve as unique.
        return f"unique::{row['_row_id']}"

    df["dedup_key"] = df.apply(dedup_key_for_row, axis=1)

    print("\nMerging and deduplicating:")
    print(f"  Total rows before deduplication: {len(df)}")
    print(f"  Rows with DOI: {(df[doi_col] != '').sum()}")
    print(f"  Rows without DOI: {(df[doi_col] == '').sum()}")
    print(f"  Strong fallback keys available: {(df['fallback_key'] != '').sum()}")

    groups = list(df.groupby("dedup_key", sort=False, dropna=False))
    audit_rows = []
    output_rows = []

    sheet_names = list(all_sheets.keys())

    for key, group in groups:
        result = group.iloc[0].copy()

        # Prefer complete values field by field, not blindly the first row.
        for col in group.columns:
            if col in {keywords_col, "Sheet", "dedup_key", "fallback_key"}:
                continue
            if col.startswith("In_"):
                continue
            result[col] = choose_best_value(group[col])

        result[keywords_col] = merge_unique_list(group[keywords_col], separator=", ")

        sheets_ordered = [sheet for sheet in sheet_names if sheet in set(group["Sheet"])]
        result["Sheet"] = "; ".join(sheets_ordered)

        for sheet in sheet_names:
            col_name = f"In_{sheet.replace(' ', '').replace('-', '')}"
            result[col_name] = sheet in set(group["Sheet"])

        output_rows.append(result)

        audit_rows.append({
            "dedup_key": key,
            "n_rows_merged": len(group),
            "sheets": "; ".join(sheets_ordered),
            "titles": " || ".join(OrderedDict.fromkeys(safe_str(x) for x in group["_Title_original"] if not is_missing(x))),
            "authors": " || ".join(OrderedDict.fromkeys(safe_str(x) for x in group["_Authors_original"] if not is_missing(x))),
            "years": "; ".join(OrderedDict.fromkeys(safe_str(x) for x in group[year_col] if not is_missing(x))),
            "dois": "; ".join(OrderedDict.fromkeys(safe_str(x) for x in group[doi_col] if not is_missing(x))),
            "fallback_keys": "; ".join(OrderedDict.fromkeys(safe_str(x) for x in group["fallback_key"] if not is_missing(x))),
        })

    deduped = pd.DataFrame(output_rows).reset_index(drop=True)
    audit = pd.DataFrame(audit_rows)

    # Drop temporary helper columns from final output, keep audit in separate file.
    helper_cols = [
        "dedup_key", "fallback_key", "_row_id", "_Authors_original", "_Title_original"
    ]
    deduped = deduped.drop(columns=[c for c in helper_cols if c in deduped.columns])

    # Remove truly empty columns: all missing or all empty strings.
    empty_cols = []
    for col in deduped.columns:
        if all(is_missing(v) for v in deduped[col]):
            empty_cols.append(col)
    deduped = deduped.drop(columns=empty_cols)

    return deduped, audit


deduped_df, audit_df = merge_and_dedup(merged_df)

# --- Save outputs ---
deduped_df.to_excel(output_xlsx, index=False)

merged_groups = audit_df[audit_df["n_rows_merged"] > 1].copy()
with pd.ExcelWriter(audit_xlsx, engine="openpyxl") as writer:
    audit_df.to_excel(writer, sheet_name="All_groups", index=False)
    merged_groups.to_excel(writer, sheet_name="Merged_groups_only", index=False)

print(f"\n{'=' * 50}")
print("Summary:")
print(f"  Original total rows: {len(merged_df)}")
print(f"  Final unique rows: {len(deduped_df)}")
print(f"  Total duplicates removed: {len(merged_df) - len(deduped_df)}")
print(f"  Merged groups for audit: {len(merged_groups)}")
print(f"  Output saved to: {Path(output_xlsx).resolve()}")
print(f"  Audit saved to:  {Path(audit_xlsx).resolve()}")
