# Codveda Advanced Excel & Data Analysis Portfolio

**Imaan Abrahams** · Codveda Technology Data Analysis Internship · 04 December 2026

A complete, reproducible data-analysis portfolio built from four supplied datasets: Iris, Boston
house prices, social-media sentiment and customer churn. The centrepiece is a 21-sheet Excel
workbook with genuine Excel PivotTables and PivotCharts, live formula dashboards, statistical
workings and a what-if model. Everything is generated from the raw data by the scripts in this
repository, so the numbers can be audited and rebuilt.

![Executive dashboard](charts/linkedin_dashboard.png)

---

## Headline results

| Area | Result |
| --- | --- |
| Data prepared | 4,696 clean records across 4 datasets |
| Sentiment | 710 posts · 61.1% Positive · 26.9% Negative · 12.0% Neutral |
| Churn | 14.49% overall (483 of 3,333; 95% CI 13.34%–15.73%) |
| Strongest churn driver | International plan: 42.4% vs 11.5% (3.69× risk) |
| Service risk | 4+ calls: 51.7% churn vs 11.4% for 0–1 calls |
| House model | R² 0.679 · RM +$4,515/room · LSTAT −$572/point · PTRATIO −$931 |
| Iris ANOVA | F = 1,132.4 · p < 0.001 · η² = 0.940 |
| What-if | Base $22.53k · Optimistic $30.14k · Pessimistic $9.67k |
| Monte Carlo | P(price > $25k) = 37.3% · P(price < $15k) = 20.3% |

---

## What is in this repository

```
deliverables/
  Codveda_Advanced_Excel_Data_Analysis.xlsx          21-sheet Excel workbook (main artefact)
  Codveda_Advanced_Excel_Data_Analysis_Report.pdf    written report
  Codveda_Advanced_Excel_Data_Analysis_Report.docx   editable Word report
  Submission_By_Level/                               separate Level 2 / Level 3 submission copies
  Google_Sheets_Import/                              Google Sheets import (xlsx + CSVs + README)
charts/                                              PNG charts for workbook/report/LinkedIn
data/
  raw/                                               supplied datasets
  cleaned/                                           cleaned CSVs and sentiment label map
docs/                                                assignment brief
report_assets/metrics.json                           authoritative results
scripts/                                             rebuild pipeline (01-07)
README.md
How_To_Recreate_This_Project.md
LinkedIn_Video_Script.md
Submission_Checklist.md
requirements.txt
```

## Workbook tour

| Sheets | What they contain |
| --- | --- |
| `00_Cover`, `01_Dashboard` | Cover and executive dashboard with KPI cards and four linked charts |
| `02_Project_Brief`, `03_Data_Dictionary` | Task coverage matrix and field definitions |
| `04_Cleaning_Log` | Every cleaning issue, action and Excel technique |
| `05–09` | Cleaned sentiment, label map, churn, house and iris data |
| `10–13` | Formula-driven churn/sentiment dashboards plus **9 native PivotTables and charts** |
| `14–17` | Iris ANOVA, house regression, churn tests, sentiment tests |
| `18_WhatIf_House` | Live calculator, Goal Seek, scenarios, sensitivity tables, Monte Carlo |
| `19_Excel_Skills` | Live demonstrations of every function named in the brief |
| `20_ReadMe` | Guided tour, refresh steps, colour legend, submission checklist |

## Quick start

1. Open `deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx` in Excel 2021 or Microsoft 365.
2. Enable editing, then press **Ctrl + Alt + F9** to force a full recalculation.
3. Click inside any PivotTable and choose **Data → Refresh All**.
4. Read `20_ReadMe` for the tour, then `01_Dashboard` for the one-page story.

The PDF report is the fastest way to review the findings without opening Excel. The DOCX is there
if you want to edit the wording.

## Rebuild from scratch

```powershell
python -m pip install -r requirements.txt
python scripts/01_clean_and_analyze.py
python scripts/02_make_charts.py
python scripts/03_build_excel.py
python scripts/04_add_pivots.py        # requires Microsoft Excel (COM)
python scripts/05_verify_workbook.py
python scripts/06_build_report.py
python scripts/07_export_google_sheets.py
```

`pandas` is deliberately **not** required — an application-control policy on the build machine
blocked its DLL, so the pipeline uses the standard library plus numpy, scipy and matplotlib. See
[How_To_Recreate_This_Project.md](How_To_Recreate_This_Project.md) for details and troubleshooting.

## Verification

`scripts/05_verify_workbook.py` reopens the finished workbook, forces a full recalculation, scans
every sheet for Excel error values and checks key cells against `report_assets/metrics.json`. The
last run passed on all 21 sheets with no error cells.

## Google Sheets

Google Sheets cannot host native Excel PivotTable objects, so the import pack provides the cleaned
data, label map and static summary tables plus a guide for recreating the pivots in a few clicks.

- Upload `deliverables/Google_Sheets_Import/Google_Sheets_Import.xlsx` to Drive and open it with
  Google Sheets, or import it into the shared sheet.
- Use `deliverables/Google_Sheets_Import/csv/` to add one table per tab.
- Follow `deliverables/Google_Sheets_Import/README.md` for the pivot and chart steps.

Target shared sheet:
`https://docs.google.com/spreadsheets/d/13E5sOcX2nLVwAl5bTQG-5wqK5AjLvtFkSmUtcjt5T_s/edit`

## Data sources

All four datasets were supplied as part of the Codveda assignment: `iris.csv` (150 rows),
`house.csv` (506 rows), `sentiment.csv` (732 rows) and the two churn files
(`churn-bigml-80.csv` + `churn-bigml-20.csv`, 3,333 customers).

## Author

**Imaan Abrahams** — data analysis internship portfolio, Codveda Technology, December 2026.
