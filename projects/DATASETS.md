# Datasets & sources

All four datasets were **supplied as part of the Codveda Advanced Excel & Data Analysis assignment**
and are committed to this repository so every result is reproducible. Raw files are in
[`data/raw/`](../data/raw/); cleaned, analysis-ready tables are in [`data/cleaned/`](../data/cleaned/).

| # | Dataset | Supplied file(s) | Clean file | Raw → clean rows | Public origin / provenance | Main question |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | Iris flowers | [`iris.csv`](../data/raw/iris.csv) | [`iris_cleaned.csv`](../data/cleaned/iris_cleaned.csv) | 150 → 147 | Fisher's Iris data, distributed via the UCI Machine Learning Repository; supplied by Codveda as `1) iris.csv` | Do petal and sepal measurements separate the three species? |
| 2 | Boston house prices | [`house.csv`](../data/raw/house.csv) | [`house_cleaned.csv`](../data/cleaned/house_cleaned.csv) | 506 → 506 | Boston Housing (`MEDV`) dataset, distributed via the UCI Machine Learning Repository; supplied by Codveda as `4) house Prediction Data Set.csv` (header row stripped in the supplied copy) | Which structural and neighbourhood factors drive median home value? |
| 3 | Social-media sentiment | [`sentiment.csv`](../data/raw/sentiment.csv) | [`sentiment_cleaned.csv`](../data/cleaned/sentiment_cleaned.csv) + [`sentiment_label_map.csv`](../data/cleaned/sentiment_label_map.csv) | 732 → 710 | Social-media posts with free-text emotion labels, supplied by Codveda as `3) Sentiment dataset.csv` | What is the polarity mix across platforms, countries and time, and how does it relate to engagement? |
| 4 | Telecom customer churn | [`churn-bigml-80.csv`](../data/raw/churn-bigml-80.csv), [`churn-bigml-20.csv`](../data/raw/churn-bigml-20.csv) | [`churn_cleaned.csv`](../data/cleaned/churn_cleaned.csv) | 3,333 → 3,333 | BigML "Churn in Telecoms" 80% / 20% split files, supplied by Codveda as `Churn Prdiction Data (80% + 20%)` | Which plan, usage and service factors predict customer churn? |

**Total:** 4,721 raw rows → **4,696 clean records** across 4 datasets.

## Field-level provenance

Detailed column definitions, engineered fields and the exact cleaning actions are documented in:

- [`projects/task-1-data-cleaning/README.md`](task-1-data-cleaning/README.md) — cleaning log, 30+ engineered fields, mapping table
- `04_Cleaning_Log` and `03_Data_Dictionary` inside [`deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx`](../deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx)
- Appendix C of [`deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.pdf`](../deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.pdf)

## Licensing & citation note

These are teaching/research datasets supplied for the internship assignment. The canonical
public sources (UCI Machine Learning Repository for Iris and Boston Housing, BigML for the
telecom churn split, and the supplied sentiment CSV) are acknowledged here; no external
download is required because the exact supplied copies are committed under `data/raw/`.
The authoritative computed results for every dataset live in
[`report_assets/metrics.json`](../report_assets/metrics.json).

## Explore by project

- [Task 1 — Data Cleaning & Preprocessing](task-1-data-cleaning/README.md)
- [Task 2 — Pivot Tables & Dashboards](task-2-pivot-dashboards/README.md)
- [Task 3 — Statistical & Data Analysis](task-3-statistical-analysis/README.md)
- [Task 4 — Scenario & What-If Analysis](task-4-what-if-analysis/README.md)
- [Back to the project website](../index.html)
