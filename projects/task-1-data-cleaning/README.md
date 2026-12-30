# Task 1 — Data Cleaning & Preprocessing

**Level 2 · Task 1 (Core submission)** · [← Project website](../../index.html) · [All datasets](../DATASETS.md)

## Objective

Turn four messy, differently structured raw datasets into a single, trustworthy, analysis-ready
data layer — and document every repair so a reviewer can audit the path from raw input to result.

## Explanation & scope

Cleaning is not hidden inside ad-hoc code. Every issue found, the number of affected records, the
action taken and the equivalent Excel / Power Query technique are recorded in the 15-row cleaning
log (`04_Cleaning_Log` in the workbook and `cleaning_log` in
[`report_assets/metrics.json`](../../report_assets/metrics.json)). All four datasets are converted
into Excel Tables with consistent headers, numeric types and 30+ engineered fields that feed the
dashboards, PivotTables, statistical workbench and what-if model.

## Datasets used and sources

All four were supplied as part of the Codveda assignment; the exact raw copies are committed here:

| Dataset | Raw source file(s) | Cleaned output | Raw → clean |
| --- | --- | --- | --- |
| Social sentiment | [`data/raw/sentiment.csv`](../../data/raw/sentiment.csv) (`3) Sentiment dataset.csv`) | [`sentiment_cleaned.csv`](../../data/cleaned/sentiment_cleaned.csv), [`sentiment_label_map.csv`](../../data/cleaned/sentiment_label_map.csv) | 732 → 710 |
| Telecom churn | [`churn-bigml-80.csv`](../../data/raw/churn-bigml-80.csv) + [`churn-bigml-20.csv`](../../data/raw/churn-bigml-20.csv) (BigML 80/20 split) | [`churn_cleaned.csv`](../../data/cleaned/churn_cleaned.csv) | 3,333 → 3,333 |
| Boston house prices | [`data/raw/house.csv`](../../data/raw/house.csv) (`4) house Prediction Data Set.csv`, UCI Boston Housing) | [`house_cleaned.csv`](../../data/cleaned/house_cleaned.csv) | 506 → 506 |
| Iris flowers | [`data/raw/iris.csv`](../../data/raw/iris.csv) (`1) iris.csv`, Fisher/UCI Iris) | [`iris_cleaned.csv`](../../data/cleaned/iris_cleaned.csv) | 150 → 147 |

Full provenance: [Datasets & sources](../DATASETS.md).

## Analysis steps

1. **Inspect raw structure** — check headers, delimiters, dtypes, missing values and exact duplicates.
2. **Repair structure** — drop two unnamed index columns in sentiment; append the two churn files
   with a `source_file` flag; insert the 14 standard Boston housing column names into the headerless
   whitespace-delimited `house.csv`.
3. **Standardise text** — trim and collapse whitespace in sentiment text, platform, country and
   labels; normalise species capitalisation to `Setosa`, `Versicolor`, `Virginica`.
4. **Coerce types** — convert sentiment `Likes`, `Retweets` and date/time fields from text with `.0`
   suffixes; convert churn `TRUE`/`FALSE` to `1`/`0` plus a readable label.
5. **Map categories with an auditable lookup** — reduce 191 distinct raw sentiment/emotion labels to
   three polarity classes (`Positive`, `Neutral`, `Negative`) in
   [`sentiment_label_map.csv`](../../data/cleaned/sentiment_label_map.csv); 22 exact duplicate posts
   and 3 duplicate iris rows removed.
6. **Engineer analysis fields** — 30+ derived columns including sentiment `engagement`, `polarity`
   and `year`; churn `total_minutes`, `total_calls`, `total_charge`, `avg_charge_per_minute`,
   `service_call_band`, `high_value_flag`; house `price_band`, `room_category`, `log_medv`,
   `ceiling_flag`; iris `petal_area`, `sepal_area` and `petal_ratio`.
7. **Publish** — write cleaned CSVs, `metrics.json`, Excel Tables (`05`–`09`) and the cleaning log.

## Relevant formulas & Excel techniques

| Purpose | Formula / technique | Example used |
| --- | --- | --- |
| Strip stray whitespace | `=TRIM(CLEAN(SUBSTITUTE(A2,CHAR(160)," ")))` | Sentiment text, platform, country, labels |
| Fix casing | `=PROPER(TRIM(B2))` | Species and category labels |
| Convert text numbers | `=VALUE(SUBSTITUTE(J2,".0",""))` | Sentiment likes / retweets |
| Map 191 labels to 3 polarities | `=XLOOKUP(raw_label,'06_Sentiment_Label_Map'!$B$4:$B$194,'06_Sentiment_Label_Map'!$D$4:$D$194,"Not found")` (or `INDEX`/`MATCH`) | [Label map](../../data/cleaned/sentiment_label_map.csv) |
| Boolean to binary | `=IF(UPPER(TRIM(T2))="TRUE",1,0)` or `=--(T2=TRUE)` | Churn target column |
| Derived engagement | `=Likes + Retweets` | Sentiment `engagement` |
| Derived totals | `=SUM(D2:F2)` / `=AVERAGE(...)` | Churn total minutes, calls, charge |
| Conditional bands | `=IFS(price<15,"Under $15k",price<25,"15k-25k",price<35,"25k-35k",TRUE,"35k+")` | House price band, service-call band |
| Censoring flag | `=IF(medv>=50,1,0)` | 16 capped $50k Boston prices flagged, not deleted |
| Structural fixes | Power Query Append, Text to Columns, Remove Duplicates | Churn 80/20 append, headerless house file |

## Cleaning log summary

| Dataset | Issue | Records | Action |
| --- | --- | --- | --- |
| Sentiment | Two unnamed index columns | 2 | Removed |
| Sentiment | Leading/trailing/inner whitespace | 732 | `TRIM`, `CLEAN`, `SUBSTITUTE` |
| Sentiment | 191 inconsistent labels | 191 | Mapped to 3 polarity classes via lookup |
| Sentiment | Numeric fields stored as text with `.0` | 732 | `VALUE` → numbers; added `engagement` |
| Sentiment | Exact duplicate records | 22 | Removed |
| Churn | Split across 80% / 20% files | 2 | Appended with source flag |
| Churn | `TRUE`/`FALSE` text target | 3,333 | Converted to `1`/`0` + label |
| Churn | Missing total usage/charge fields | 3,333 | 7 engineered fields added |
| House | Missing header row, whitespace-delimited | 506 | 14 standard headers added |
| House | Prices censored at $50k | 16 | Flagged as censored, retained |
| House | No price / room bands | 506 | `IFS` bands + `LN(medv)` |
| Iris | Exact duplicate rows | 3 | Removed |
| Iris | Inconsistent species capitalisation | 147 | Standardised to 3 species |

## Charts & interpretation

![Sentiment polarity after cleaning](../../charts/sentiment_polarity_donut.png)

After standardising 191 raw labels, polarity resolves cleanly into **434 Positive (61.1%)**,
**191 Negative (26.9%)** and **85 Neutral (12.0%)** across 710 unique posts. Without the lookup
table these classes would have been fragmented across dozens of emotion strings.

![House price distribution after header repair](../../charts/house_price_hist.png)

With the 14 headers restored, `MEDV` is right-skewed around a mean of **$22.53k** (median $21.2k)
with a visible spike of **16 records at the $50k ceiling** — a censoring artefact of the source
dataset that is flagged rather than dropped.

## Key findings & insights

- **4,696 clean records** are delivered across four datasets with 25 duplicates removed
  (22 sentiment + 3 iris) and zero duplicates in churn or house.
- The sentiment label problem was a **categorical cardinality problem**, not a missing-value
  problem: 191 distinct strings collapsed into 3 reproducible polarities via a transparent map.
- Joining the two churn files yields a complete **3,333-customer** table with no duplicate keys;
  keeping the source flag preserves train/test provenance.
- Censoring in `MEDV` (16 rows at $50k) and outlying crime rates (`CRIM` max 88.98 vs median
  0.257) are **documented data properties**, so downstream models are interpreted with that
  limitation in mind.
- Every downstream sheet in the workbook references the cleaned tables, so refreshing or editing
  cleaned data propagates through dashboards and formulas.

## Access the files

- [Full 21-sheet workbook](../../deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx) — `03_Data_Dictionary`, `04_Cleaning_Log`, `05`–`09` data sheets
- [Written report (PDF)](../../deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.pdf) — cleaning methodology section
- [Rebuild script 01](../../scripts/01_clean_and_analyze.py) — deterministic cleaning + statistics pipeline
- [Full repository guide](../../How_To_Recreate_This_Project.md)

## Next project

[Task 2 — Pivot Tables & Dashboards →](../task-2-pivot-dashboards/README.md)
