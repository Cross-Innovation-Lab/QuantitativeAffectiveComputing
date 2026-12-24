# Quantitative Affective Computing

# In this paper, having reflected on the shortcomings of the existing computational paradigm in affective computing—which is predominantly classification-oriented—we explore how human emotions are quantified and how these quantitative measures can help us understand emotional processes.

Open `step6_cited.xlsx` for the **219 papers cited in the review**. Each row gives the information about cited source such as title and abstract. To reproduce deduplication and keyword screening, start with `step2_4datasets.xlsx`.

## Files and record counts

| Step | File | Contents | Records |
| --- | --- | --- | ---: |
| 1 | `step1_acm_2021_2026.csv` | ACM export | 2,328 |
| 1 | `step1_IEEE_2021_2024.csv` | IEEE export for 2021-2024| 932 |
| 1 | `step1_IEEE_2025_2026.csv` | IEEE export for 2025-2026| 348 |
| 1 | `step1_Scopus_2021_2026.csv` | Scopus export | 6,173 |
| 1 | `step1_WoS_2021_2026.xls` | Web of Science export | 1,115 |
| 2 | `step2_4datasets.xlsx` | Prepared worksheets for ACM, IEEE, Scopus and WoS | 10,896 |
| 3 | `step3_merged_final_dedup.xlsx` | One record per deduplication group | 9,816 |
| 3 | `step3_merged_final_dedup_audit.xlsx` | All groups, with 968 merged groups on a second sheet | 9,816 |
| 4 | `step4_manual.xlsx` | Candidates scoring 1–5 | 366 |
| 4 | `step4_high.xlsx` | Candidates scoring 6 or higher | 88 |
| 5 | `step5_filtered.xlsx` | First manual screening results | 236 |
| 6 | `step6_cited.xlsx` | Final cited items | 219 |

Step 1 is contains the search results from 4 datasets. The search standard is explained in our Supplementary file.
Step 2 combines the two IEEE exports in one worksheet and standardizes the field names across databases. The scripts produce 454 screening candidates. The final section explains how these relate to the 236 included papers.

The package includes no script for this preparation step. Use the `Year` column for publication dates.

## Reproduce Steps 3 and 4

Run these commands from the submission directory in a macOS or Linux shell. They use the package versions tested with Python 3.8.16.

```bash
pip install numpy==1.24.3 pandas==2.0.1 openpyxl==3.1.5 langdetect==1.0.9

python step3_merge4datasets.py
python step4_score.py step3_merged_final_dedup.xlsx --mode manual -o step4_manual.xlsx
python step4_score.py step3_merged_final_dedup.xlsx --mode high -o step4_high.xlsx
```

Use a fresh working directory for each run. 
Step 3 reads `step2_4datasets.xlsx` from the current directory and writes `step3_merged_final_dedup.xlsx` and `step3_merged_final_dedup_audit.xlsx`. Step 4 writes one workbook per command and refuses to overwrite an existing file.

## How deduplication works

`step3_merge4datasets.py` groups records by normalized DOI, checking `Url` when the DOI field is empty. For records without a DOI, it uses the normalized title, year, up to three author surnames in order and total surname count. Such a record joins a DOI group only if this combination identifies exactly one DOI. Otherwise, records with the same complete combination form a separate group. Records lacking both keys remain separate.

In the audit workbook, `All_groups` lists every group. `Merged_groups_only` contains 856 pairs and 112 triples. The column `n_rows_merged` includes the retained record, so the reduction is **856 + 2 × 112 = 1,080 records**.

For database attribution, use `In_ACM`, `In_IEEE`, `In_Scopus` and `In_WoS` or the audit column `sheets`. For 957 records found in multiple databases, the supplied workbook's `Sheet` column lists the first source and a rerun lists all sources. All other Step 3 cell values, both audit sheets and both Step 4 exports matched in the verification run.

## How screening works

`step4_score.py` checks the first 500 characters against non-English articles. It also excludes missing abstracts. It then searches the title and abstract together, ignoring case. Each distinct term counts once across both fields. The scripts produce 454 screening candidates. The final section explains how these relate to the 236 included papers.

| Match | Points per distinct term |
| --- | ---: |
| Goal | +3 |
| Theory | +2 |
| Method | +1 |
| Technique, when a classification trigger is present | −1 |

The script requires **at least one goal term and a score of 1 or more**. The six goal terms are `quantitative`, `quantify`, `quantification`, `emotion intensity`, `intensity estimation` and `vector quantization`.

Positive terms and the triggers `classification`, `categorization`, `recognition` and `prediction` use word boundaries. Any trigger activates the penalty once. Technique terms use substring matching, so `context` also matches `text`.

Step 4 retains **454 candidates** and excludes **9,362 records**. To inspect all 9,816 decisions, run this optional command from `rerun`. The output includes the source row, matched terms, point totals, penalty and screening group.

```bash
python ../step4_score.py step3_merged_final_dedup.xlsx --mode all --details -o screening_audit.xlsx
```

## How the final selection relates to screening
Results included in `step4_manual.xlsx` and `step4_high.xslx` are extensively read and 236 of them passed our manual filtering, this included in `step5_filtered.xlsx`.
Results included in `step5_filtered.xlsx` are intensively read and 121 of them are cited in the main manuscript, with 44 of them only kept in supplementary material. 10 occurred in both. We also found another 54 high-quality materials and cited them in our main manuscript. 
