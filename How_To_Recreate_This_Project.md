# How to recreate this project

This guide explains how the portfolio was built, how to rebuild it on another Windows machine, and
how to fix the issues that are most likely to appear. The whole pipeline is scripted: the raw CSVs
go in, and the cleaned data, charts, workbook, report and Google Sheets pack come out.

---

## 1. What you need

| Requirement | Notes |
| --- | --- |
| Windows 10/11 | The PivotTable step uses Excel COM automation |
| Python 3.10+ | Built and tested with Python 3.15 |
| Microsoft Excel 2021 / 365 | Required only for `04_add_pivots.py`; the rest runs without Excel |
| Git (optional) | For publishing to GitHub |

Install the Python dependencies:

```powershell
python -m pip install -r requirements.txt
```

> **Why no pandas?** The build machine has an application-control policy that blocks pandas'
> compiled `nattype` DLL. The pipeline uses the standard library `csv` module plus numpy, scipy and
> matplotlib, so it runs in that environment. You can port `01_clean_and_analyze.py` to pandas if
> your machine allows it, but the current code is intentionally dependency-light.

---

## 2. Project layout

```
Codveda_Advanced_Excel_Data_Analysis/
├─ data/
│  ├─ raw/              churn-bigml-20.csv, churn-bigml-80.csv, house.csv, iris.csv, sentiment.csv
│  └─ cleaned/          *_cleaned.csv plus sentiment_label_map.csv
├─ docs/                assignment brief
├─ charts/              18 PNGs produced by script 02
├─ report_assets/       metrics.json (the single source of truth for every number)
├─ scripts/
│  ├─ 01_clean_and_analyze.py    clean the four datasets and compute all statistics
│  ├─ 02_make_charts.py          build the 18 charts
│  ├─ 03_build_excel.py          build the 21-sheet workbook with XlsxWriter
│  ├─ 04_add_pivots.py           add native PivotTables/PivotCharts with Excel COM
│  ├─ 05_verify_workbook.py      recalculate, scan for errors, check key cells
│  ├─ 06_build_report.py         build the PDF and DOCX report
│  └─ 07_export_google_sheets.py build the Google Sheets import pack
└─ deliverables/        finished artefacts
```

Run everything from the project root so the relative paths resolve.

---

## 3. Build order

```powershell
# 0. (optional) start clean
Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force

# 1. clean data + statistics -> data/cleaned, report_assets/metrics.json
python scripts/01_clean_and_analyze.py

# 2. charts -> charts/*.png
python scripts/02_make_charts.py

# 3. workbook -> deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx
python scripts/03_build_excel.py

# 4. native PivotTables and PivotCharts (needs Excel)
python scripts/04_add_pivots.py

# 5. recalculate, scan for errors, verify key cells
python scripts/05_verify_workbook.py

# 6. written report -> deliverables/*.pdf and *.docx
python scripts/06_build_report.py

# 7. Google Sheets pack -> deliverables/Google_Sheets_Import/
python scripts/07_export_google_sheets.py
```

### What each step does

**01 — clean and analyse.** Reads the five raw files, repairs the house header row, removes 22
duplicate sentiment posts and 3 duplicate iris rows, standardises text, maps 191 raw sentiment
labels to three polarities, engineers 30+ fields and writes `metrics.json`. This file is the only
source of numbers used by the workbook, report and Google Sheets pack.

**02 — charts.** Reads the cleaned CSVs and `metrics.json`, then writes 18 PNGs: sentiment donut,
platform and engagement charts, churn driver charts, regression diagnostics, iris boxplot,
sensitivity curves and the LinkedIn dashboard.

**03 — workbook.** Builds all 21 sheets with XlsxWriter: formatting, formulas, Excel tables,
native charts and embedded dashboard images. The sheet list is defined once in `SHEET_NAMES` so
charts can reference sheets created later.

**04 — pivots.** Opens the workbook with Excel COM and adds nine real PivotTables and their
PivotCharts. Two sheets are used: `11_Churn_PivotTables` (plan, service calls, voice mail, state,
customer value) and `13_Sentiment_PivotTables` (polarity, platform, country, year).

**05 — verify.** Reopens the workbook, forces a full recalculation, scans every used cell for
Excel error values (`#REF!`, `#NAME?`, `#DIV/0!`, etc.) and checks a set of key cells against
`metrics.json`.

**06 — report.** Builds a 15-page PDF with ReportLab and a matching Word document with
python-docx, using the metrics, tables and charts.

**07 — Google Sheets.** Writes a clean import workbook (11 tabs), 25 clean rectangular per-table CSVs and a README with
import and pivot-rebuild instructions.


**10 ? CSV polish.** Standardises every CSV in `data/raw/`, `data/cleaned/` and `deliverables/Google_Sheets_Import/csv/` (snake_case headers, UTF-8 BOM, CRLF, no unnamed index columns or blank rows, one table per file).
---

## 4. Design decisions worth knowing

### PivotTables are real Excel objects
XlsxWriter cannot create PivotTables, so `03_build_excel.py` lays out the sheets and
`04_add_pivots.py` adds them through COM. This means the workbook must be finished on a machine
with Excel. The pivot sheets are guarded: if they already contain PivotTables, script 04 stops and
asks you to rebuild with script 03 first. That prevents duplicate-pivot errors.

### Pivot charts must not set `PlotBy`
On a chart sourced from a PivotTable range, setting `chart.PlotBy` makes Excel transpose the
PivotTable itself (rows become columns). The chart helper deliberately does not set it. If you edit
`04_add_pivots.py`, leave `PlotBy` alone.

### Locale-aware pivot number formats
`PivotField.NumberFormat` is interpreted in the Excel UI locale. On a machine where the decimal
separator is a comma, `"0.0%"` can be rejected. `localize_format()` swaps the separators so the
format is accepted. XlsxWriter formats are not affected in the same way.

### Tables and headers
`worksheet.add_table(..., columns=..., data=...)` treats `data` as body rows, not including the
header. The workbook passes `data[1:]` so columns do not appear twice. The same fix applies to the
label-map table.

### Excel function compatibility
The build machine's Excel does not evaluate newer dynamic functions such as `XLOOKUP`, `IFS`,
`SWITCH`, `TEXTJOIN`, `SEQUENCE`, `UNIQUE`, `SORT` and `FILTER` (they return `#NAME?`). The
workbook still demonstrates them on `19_Excel_Skills`, but the result cells are seeded with the
expected output and the sheet explains the Excel 2021/365 requirement. Older equivalents
(`INDEX + MATCH`, nested `IF`, `CHOOSE`, `VLOOKUP`, `HLOOKUP`) are live.

---

## 5. Troubleshooting

| Symptom | Cause and fix |
| --- | --- |
| `This command is unavailable because the license to use this application has expired` | Excel is in reduced-functionality mode. Close Excel, sign in / activate Office, then rerun. The workbook itself is already saved; verification does not need to save. |
| `We couldn't insert your PivotTable ... there's already a PivotTable "..." there` | Script 04 was run against a workbook that already had pivots. Rerun `03_build_excel.py` first. |
| A PivotTable is transposed (segments in columns, values in rows) | `chart.PlotBy` was set on a pivot-sourced chart. Remove that line and rebuild. |
| Pivot number formats look wrong or raise an error | The Excel UI locale uses a comma decimal separator. Keep using `localize_format()`. |
| `#REF!` in the sensitivity grid | Column letters were off by one. Header values start in column B, so the first data column is `B$53`, not `A$53`. |
| `#NAME?` in `19_Excel_Skills` | The installed Excel lacks a newer function. Live example result cells are seeded; the formula text still demonstrates the function. |
| `ImportError: DLL load failed while importing nattype` | pandas is blocked by application-control policy. This pipeline does not need pandas. |
| Excel stays running after a COM error | `Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force` |
| Charts or images missing in the report | Run `02_make_charts.py` before `06_build_report.py`. |
| Google Sheets has no PivotTables | Expected. Recreate them with Insert → Pivot table; see the Google Sheets README. |

---

## 6. Changing the analysis

- **Add a metric:** compute it in `01_clean_and_analyze.py`, save it under the relevant section of
  `metrics.json`, then reference it in `03_build_excel.py` and `06_build_report.py`.
- **Add a workbook sheet:** add the name to `SHEET_NAMES`, create it in `create_sheets()`, write a
  `build_*` function and call it from `main()`. If it needs a PivotTable, add it to
  `04_add_pivots.py`.
- **Change the report:** edit `scripts/06_build_report.py`. The PDF and DOCX share the same
  metrics; update both `build_pdf()` and `build_docx()`.
- **Change the Google Sheets pack:** edit `sheet_rows()` in `07_export_google_sheets.py`. Data
  sheets are passed through; summary sheets are static tables built from `metrics.json`.

---

## 7. Verification checklist

Before submitting, confirm:

1. `05_verify_workbook.py` prints `OK` for all 21 sheets and no error cells.
2. Key cells match `metrics.json`: churn 14.5%, R² 0.679, iris F 1,132, prediction $22.53k.
3. The nine PivotTables exist on sheets 11 and 13 with the expected table ranges.
4. The PDF and DOCX open without missing images.
5. `Google_Sheets_Import.xlsx` opens with 11 tabs and the expected row counts.
6. The repository contains the raw data, cleaned data, scripts and deliverables.

---

## 8. Publishing

```powershell
git init
git add .
git commit -m "Codveda Advanced Excel & Data Analysis portfolio"
git branch -M main
git remote add origin https://github.com/imaanabrahams/Codveda_Advanced_Excel_Data_Analysis.git
git push -u origin main
```

If the remote already has commits, pull with `--allow-unrelated-histories` or push to a new branch
and open a pull request.
