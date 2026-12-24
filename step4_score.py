import argparse
import re
from collections import Counter
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from textwrap import wrap
from zipfile import BadZipFile

from langdetect import DetectorFactory, LangDetectException, detect
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.exceptions import InvalidFileException


DetectorFactory.seed = 0  # To maintain a stable language detection

KEYWORDS_GOAL = (
    "quantitative", "quantify", "quantification", "emotion intensity",
    "intensity estimation", "vector quantization",
)
KEYWORDS_THEORY = (
    "ekman", "russell", "occ model", "basic emotion", "continuous emotion",
    "continuous affect", "pleasure", "valence", "arousal", "dominance",
    "pad model", "circumplex model", "emotion dimension", "dimensional theory of emotion",
    "valence-arousal", "valence-arousal-dominance", "dimensional emotion",
)
KEYWORDS_METHOD = (
    "machine learning", "deep learning", "neural network", "artificial intelligence",
    "large language model", "world model", "agent",
)
KEYWORDS_TECHNIQUE = (
    "facial expression", "audio", "speech", "text", "eeg", "ecg", "fmri",
    "thermal", "eda", "physiological signal", "biosignal", "multimodal",
)
KEYWORDS_CLASSIFICATION_ONLY = (
    "classification", "categorization", "recognition", "prediction",
)

OUTPUTS = {
    "manual": "read_manual_clean.xlsx", "high": "high_score_clean.xlsx",
    "included": "included_clean.xlsx", "all": "scores_clean.xlsx",
}
DETAIL_HEADERS = (
    "SourceRow", "Goal", "Theory", "Method", "TechniqueSubstrings",
    "ClassificationTriggers", "GoalPoints", "TheoryPoints", "MethodPoints",
    "Penalty", "Group",
)


@lru_cache(maxsize=None)
def pattern(word):
    return re.compile(r"\b" + re.escape(word) + r"\b")


def hits(words, text):
    # Same target word only counts once, while different ones should be accumulated.
    return tuple(w for w in words if w in text and pattern(w).search(text))


@lru_cache(maxsize=1024)
def is_english(prefix):
    if not prefix.strip() or prefix.strip().lower() in {"nan", "[no abstract available]"}:
        return False
    try:
        return detect(prefix) == "en"
    except LangDetectException:
        return True 


@dataclass(frozen=True)
class Result:
    decision: str
    reason: str
    score: int
    goal: tuple = ()
    theory: tuple = ()
    method: tuple = ()
    technique: tuple = ()
    triggers: tuple = ()

    @property
    def group(self):
        if self.decision == "Exclude":
            return "excluded"
        return "manual" if self.score <= 5 else "high"

    def details(self, row_number):
        words = (self.goal, self.theory, self.method, self.technique, self.triggers)
        return [row_number, *(", ".join(group) for group in words),
                3 * len(self.goal), 2 * len(self.theory), len(self.method),
                -len(self.technique) if self.triggers else 0, self.group]


def score_article(title, abstract, *, check_language=True):
    """Read Title and Abstract
    Return score, decision, and words hit"""
    abstract = str(abstract or "")
    if check_language and not is_english(abstract[:500]):
        return Result("Exclude", "Non-English", 0)

    text = (str(title or "") + " " + abstract).lower()
    goal = hits(KEYWORDS_GOAL, text)
    theory = hits(KEYWORDS_THEORY, text)
    method = hits(KEYWORDS_METHOD, text)
    triggers = hits(KEYWORDS_CLASSIFICATION_ONLY, text)

    # Categorical words only triggers one minus operation
    technique = tuple(w for w in KEYWORDS_TECHNIQUE if w in text)
    penalty = len(technique) if triggers else 0
    score = 3 * len(goal) + 2 * len(theory) + len(method) - penalty

    if goal and score >= 1:
        decision = "Include"

        visible = technique if hits(technique, text) else ()
        words = sorted(set(goal + theory + method + visible))
        reason = "Found core target word: " + ", ".join(words)
    else:
        decision = "Exclude"
        reason = "Not relevant or score too low."
    return Result(decision, reason, score, goal, theory, method, technique, triggers)


def read_articles(path):
    """Read the first occurrence of each field, including in legacy exports."""
    source = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = source["Sheet1"] if "Sheet1" in source.sheetnames else source.worksheets[0]
        sheet.reset_dimensions()
        rows = sheet.iter_rows(values_only=True)
        columns = {}
        for index, key in enumerate(next(rows, ())):
            columns.setdefault(str(key or "").strip().casefold(), index)
        if not {"title", "abstract"} <= columns.keys():
            raise ValueError(f"{path} must contain Title and Abstract columns.")
        fields = ("title", "year", "doi", "authors", "abstract")
        indices = [columns.get(name) for name in fields]
        for number, row in enumerate(rows, 2):
            if not any(x is not None for x in row):
                continue
            values = [row[i] if i is not None and i < len(row) else None for i in indices]
            if re.fullmatch(r"[0-9]{4}", str(values[1])):
                values[1] = int(values[1])
            yield number, values
    finally:
        source.close()


def format_sheet(sheet):
    """Keep a single sortable header row and text fields readable."""
    widths = {"Score": 10, "Title": 66, "Year": 10, "DOI": 39,
              "Authors": 45, "Abstract": 156, "Decision": 15, "Reason": 52}
    sheet.freeze_panes = "B2"
    sheet.sheet_view.showGridLines = False
    sheet.sheet_view.zoomScale = 85
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 23
    for header in sheet[1]:
        width = widths.get(header.value, max(len(header.value) + 5, 21))
        sheet.column_dimensions[header.column_letter].width = width
        header.font = Font(name="Arial", bold=True, size=10, color="FFFFFF")
        header.fill = PatternFill("solid", fgColor="254460")
        header.alignment = Alignment(horizontal="center", vertical="center")
    text = Alignment(wrap_text=True, vertical="top")
    number = Alignment(horizontal="center", vertical="top")
    shade = PatternFill("solid", fgColor="F1F6FA")
    font = Font(name="Arial", size=10, color="1B344A")
    score_font = Font(name="Arial", size=11, color="194966", bold=True)
    for i, row in enumerate(sheet.iter_rows(min_row=2), 2):
        lines = 1
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = "s"  # Preserve titles starting with '=' as literal text.
                w = int(sheet.column_dimensions[cell.column_letter].width * 1.09)
                count = sum(max(1, len(wrap(s, width=w))) for s in cell.value.splitlines())
                lines = max(lines, count)
            cell.font = score_font if cell.column == 1 else font
            cell.alignment = number if isinstance(cell.value, (int, float)) else text
            if i % 2:
                cell.fill = shade
        sheet.row_dimensions[i].height = min(405, 13.5 * lines + 6)


def filter_articles(input_path, output_path, *, mode="manual", details=False):
    """Write the selected scores to a new workbook. No reference file is used."""
    if mode not in OUTPUTS:
        raise ValueError(f"Unknown mode {mode!r}")
    target = Path(output_path)
    if target.suffix.lower() != ".xlsx":
        raise ValueError("The output must be an .xlsx file.")
    if target.exists() or target.resolve() == Path(input_path).resolve():
        raise FileExistsError(f"{target} already exists. Choose a new name with -o.")

    book = Workbook()
    sheet = book.active
    sheet.title = "Sheet1"
    columns = ["Score", "Title", "Year", "DOI", "Authors", "Abstract"]
    if mode == "all" or details:
        columns.append("Decision")
    if details:
        columns.extend(["Reason", *DETAIL_HEADERS])
    sheet.append(columns)
    counts = Counter()
    for row_number, metadata in read_articles(input_path):
        result = score_article(metadata[0], metadata[-1])
        counts[result.group] += 1
        selected = (mode == "all" or result.group == mode or
                    (mode == "included" and result.decision == "Include"))
        if not selected:
            continue
        values = [result.score, *metadata]
        if mode == "all" or details:
            values.append(result.decision)
        if details:
            values.extend([result.reason, *result.details(row_number)])
        sheet.append(values)
        counts["written"] += 1

    format_sheet(sheet)
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("xb") as stream:
        book.save(stream)
    book.close()
    print(f"Included 1–5: {counts['manual']} | Included 6+: {counts['high']} | "
          f"Excluded: {counts['excluded']}")
    print(f"Saved {counts['written']} rows to {target}")
    return counts


def main():
    parser = argparse.ArgumentParser(description="Score articles and save an Excel workbook.")
    parser.add_argument("input", nargs="?", default="step3_merged_final_dedup.xlsx",
                        help="Input XLSX with Title and Abstract")
    parser.add_argument("-o", "--output", default='step4_manual.xlsx', help="New XLSX filename")
    parser.add_argument("--mode", choices=OUTPUTS, default="manual",
                        help="manual: included scores 1–5; high: included scores 6+; "
                             "included: both groups; all: every row, including exclusions")
    parser.add_argument("--details", action="store_true", help="Append scoring details for auditing")
    args = parser.parse_args()
    try:
        filter_articles(args.input, args.output or OUTPUTS[args.mode],
                        mode=args.mode, details=args.details)
    except (ValueError, OSError, InvalidFileException, BadZipFile) as error:
        parser.error(str(error))


if __name__ == "__main__":
    main()
