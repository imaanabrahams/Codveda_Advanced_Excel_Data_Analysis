# Submission checklist

**Imaan Abrahams** · Codveda Advanced Excel & Data Analysis Internship · 04 December 2026

Use this page as the final gate before submitting. Tick each item, then submit the GitHub link and
the LinkedIn post through the Codveda form.

---

## 1. Assignment coverage

| Requirement | Status | Evidence |
| --- | --- | --- |
| Complete at least two tasks | ✅ Over-delivered: Level 2 Tasks 1, 2, 3 + Level 3 Task 3 bonus | `02_Project_Brief`, report section 2 |
| Level 2 Task 1 — data cleaning | ✅ Four datasets, 4,696 clean records, 25 duplicates removed, 30+ engineered fields | `04_Cleaning_Log`, `05–09` data sheets |
| Level 2 Task 2 — PivotTables / dashboard | ✅ 9 native PivotTables + 9 PivotCharts + 2 formula dashboards + executive dashboard | `10–13`, `01_Dashboard` |
| Level 2 Task 3 — statistical analysis | ✅ Descriptive stats, correlation, ANOVA, t-tests, chi-square, Kruskal-Wallis, regression, VIF | `14–17`, report sections 4–7 |
| Level 3 Task 3 — what-if (bonus) | ✅ Live calculator, Goal Seek, 5 scenarios, 1- and 2-way sensitivity, Monte Carlo | `18_WhatIf_House` |
| Excel functions from the brief | ✅ IF, IFS, AND, OR, NOT, SWITCH, CHOOSE, VLOOKUP, HLOOKUP, XLOOKUP, INDEX-MATCH, INDIRECT, OFFSET, SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT, TRIM, CLEAN, SUBSTITUTE, PROPER, VALUE, TEXT, LEN, TEXTJOIN | `19_Excel_Skills` |

---

## 2. Deliverables (Codveda requirements)

Codveda requires: complete 2 tasks (we completed Level 2 Tasks 1-3 + Level 3 what-if bonus), keep a separate file for each level, record a project video, upload to LinkedIn, tag @Codveda, and submit via the form.

| File | What it is | Check |
| --- | --- | --- |
| `deliverables/Submission_By_Level/Level_2_Advanced_Excel_Data_Analysis.xlsx` | **Level 2 submission file** (Tasks 1-3: cleaning, PivotTables/dashboard, statistics) | [ ] opens, recalculates, pivots refresh |
| `deliverables/Submission_By_Level/Level_3_Bonus_WhatIf_Analysis.xlsx` | **Level 3 submission file** (bonus what-if; see `18_WhatIf_House`) | [ ] opens |
| `deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.pdf` | Written report (project explanation/results) | [ ] opens |
| `deliverables/Google_Sheets_Import/Google_Sheets_Import.xlsx` | Google Sheets import version (clean data + summary tables) | [ ] imports into Google Sheets |
| `deliverables/Google_Sheets_Import/csv/` | 25 clean rectangular per-table CSVs (snake_case headers, CRLF, BOM) | [ ] present |
| `index.html` + `assets/` + `web/` | React/Vite showcase website linking the updated formatted Excel files, every project, chart and deliverable | [ ] opens, shows formatted downloads |
| `projects/` | Separate folder per task with objective, sources, formulas, steps, charts and findings | [ ] complete |
| `projects/DATASETS.md` | Dataset catalogue and sources | [ ] complete |
| `README.md` | Project overview + GitHub-ready explanation | [ ] clear |

---

## 3. Verification evidence

Run the verifier:

```powershell
python scripts/05_verify_workbook.py
```

Expected output:

- `Sheets: 21`
- `OK` for every sheet, with no error cells
- `B6 14.5%`, `E6 61.1%`, `H6 0.679`, `K6 1,132`
- Churn dashboard `D7` = `0.4241486068111455`
- Iris `F22` = `8.180545708674765e-89`
- House prediction `B11` = `22.534059154970002`
- Skills `IFS D13` = `Pass`
- `11_Churn_PivotTables: 5 pivot tables`
- `13_Sentiment_PivotTables: 4 pivot tables`

Last run: **all 21 sheets OK, no error cells, 9 PivotTables confirmed.**

---

## 4. Key numbers to quote

| Metric | Value |
| --- | --- |
| Clean records | 4,696 |
| Sentiment posts | 710 (434 positive, 191 negative, 85 neutral) |
| Sentiment shares | 61.1% / 26.9% / 12.0% |
| Churn | 483 of 3,333 = 14.49% (95% CI 13.34–15.73%) |
| International plan churn | 42.41% vs 11.50% (RR 3.69) |
| Service calls 4+ churn | 51.69% vs 11.40% |
| Voice mail churn | 8.68% vs 16.72% |
| High-value churn | 29.34% vs 9.53% |
| House R² / adj R² | 0.6786 / 0.6767 |
| House coefficients | RM +4.5154, LSTAT −0.5718, PTRATIO −0.9307 |
| Iris ANOVA | F 1,132.39, p ≈ 8.18e-89, η² 0.9402 |
| Monte Carlo | mean 22.50k, P5 7.76k, P95 38.19k |
| P(price > 25k) | 37.3% |

---

## 5. Google Sheets

The shared sheet cannot be written directly without Google API credentials, so the pack is designed
for a two-minute manual import.

1. Open the shared sheet:
   `https://docs.google.com/spreadsheets/d/13E5sOcX2nLVwAl5bTQG-5wqK5AjLvtFkSmUtcjt5T_s/edit`
2. Choose **File → Import → Upload**.
3. Select `deliverables/Google_Sheets_Import/Google_Sheets_Import.xlsx`.
4. Choose **Insert new sheets** and import.
5. Recreate the pivots with **Insert → Pivot table** using the steps in the pack README.

Run `python scripts/08_verify_site_and_docs.py` to confirm every website/documentation link, file,
styles header and explicit column width is verified (including all 9 native PivotTables).

Excel readability polish: `python scripts/09_polish_excel.py` refreshes all four `.xlsx` deliverables
with bold styled headings, 32pt header rows and sized columns without altering data or PivotTables.

CSV cleanliness: `python scripts/10_polish_csv.py` standardises all 35 CSVs (raw, cleaned and
Google Sheets tables) into rectangular, snake_case, UTF-8 BOM, CRLF, blank-free tables.

☐ Import workbook uploaded
☐ Executive_Summary and four data tabs visible
☐ Churn pivot rebuilt (international_plan; COUNTA and AVERAGE of churn)
☐ Sentiment pivot rebuilt (polarity; COUNTA of text)
☐ One chart added from a pivot
☐ Link shared with Codveda (view or comment access)

---

## 6. GitHub

Repository: `https://github.com/imaanabrahams/Codveda_Advanced_Excel_Data_Analysis`

```powershell
git init
git add .
git commit -m "Codveda Advanced Excel & Data Analysis portfolio"
git branch -M main
git remote add origin https://github.com/imaanabrahams/Codveda_Advanced_Excel_Data_Analysis.git
git push -u origin main
```

☐ Repository is public
☐ `README.md` renders with the dashboard image
☐ `.xlsx`, PDF, DOCX and Google Sheets pack are committed
☐ Raw and cleaned data are committed
☐ Commit history is clean (no temporary files, no `~$` Excel lock files)
☐ Repository link opens in a private browser window
☐ `npm install && npm run build` rebuilds the React website cleanly

> The `deliverables/` folder is intentionally committed. If you prefer a lighter repository, use
> Git LFS for the workbook, PDF and PNGs.

---

## 7. LinkedIn

☐ 3-minute video recorded (what / why / tools / how / results)
☐ Caption includes the headline findings
☐ `@Codveda` tagged
☐ `#CodvedaJourney` and `#CodvedaExperience` included
☐ Repository link in the first comment and pinned
☐ Video uploaded natively (not a YouTube link)
☐ Post visibility set to public

---

## 8. Final quality gate

| Check | Status |
| --- | --- |
| Workbook opens with no repair prompt | ☐ |
| All four Excel files have clear styled headings and readable column widths | ☐ |
| All 35 CSVs have clean snake_case headers, rectangular rows and no blank lines | ☐ |
| `Ctrl + Alt + F9` recalculates without errors | ☐ |
| Data → Refresh All updates all 9 pivots | ☐ |
| No `#REF!`, `#NAME?`, `#DIV/0!` or `#VALUE!` cells | ☐ |
| Report PDF pages in order, images not cropped | ☐ |
| Report numbers match workbook and `metrics.json` | ☐ |
| Google Sheets workbook has 11 tabs and correct row counts | ☐ |
| Repository has no secrets, credentials or personal data | ☐ |
| Submitted through the Codveda form | ☐ |

---

## 9. Submission message template

> Hi Codveda team,
>
> I've completed the Advanced Excel & Data Analysis internship tasks. I chose to cover all three
> Level 2 tasks plus the Level 3 what-if bonus, using the Iris, house price, sentiment and churn
> datasets.
>
> GitHub: https://github.com/imaanabrahams/Codveda_Advanced_Excel_Data_Analysis
> LinkedIn: [post link]
>
> The repository contains the 21-sheet Excel workbook, a 15-page report, the cleaned data, the
> Python pipeline that rebuilds everything, and a Google Sheets import pack. The workbook includes
> nine native PivotTables, a statistical workbench and a live house-price what-if model.
>
> Thank you,
> Imaan Abrahams
