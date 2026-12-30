"""
Codveda Advanced Excel & Data Analysis Internship
Step 7 - Build the Google Sheets import pack.

Creates:
    deliverables/Google_Sheets_Import/Google_Sheets_Import.xlsx
    deliverables/Google_Sheets_Import/csv/*.csv
    deliverables/Google_Sheets_Import/README.md

Run after scripts/01_clean_and_analyze.py and scripts/06_build_report.py:
    python scripts/07_export_google_sheets.py
"""
from __future__ import annotations

import csv
import json
from pathlib import Path

import xlsxwriter

PROJECT = Path(__file__).resolve().parents[1]
CLEAN = PROJECT / "data" / "cleaned"
OUT = PROJECT / "deliverables" / "Google_Sheets_Import"
CSV_DIR = OUT / "csv"

METRICS = json.loads((PROJECT / "report_assets" / "metrics.json").read_text(encoding="utf-8"))
S, C, H, I = METRICS["sentiment"], METRICS["churn"], METRICS["house"], METRICS["iris"]

NAVY = "#0B2545"
TEAL = "#138A8A"
GOLD = "#C9A227"
LIGHT = "#EEF3F8"
WHITE = "#FFFFFF"
MID = "#5A6B7F"


def read_csv(name: str) -> list[list[str]]:
    with (CLEAN / name).open(encoding="utf-8-sig", newline="") as fh:
        return [row for row in csv.reader(fh)]


def pct(x: float, dp: int = 1) -> str:
    return f"{x * 100:.{dp}f}%"


def sheet_rows() -> list[tuple[str, list[list[object]], str]]:
    """Return (name, rows, kind) where kind is data/summary/readme."""
    sentiment = read_csv("sentiment_cleaned.csv")
    label_map = read_csv("sentiment_label_map.csv")
    churn = read_csv("churn_cleaned.csv")
    house = read_csv("house_cleaned.csv")
    iris = read_csv("iris_cleaned.csv")

    # --- Executive summary -------------------------------------------
    exec_rows: list[list[object]] = [
        ["Codveda Advanced Excel & Data Analysis - Google Sheets edition"],
        ["Prepared by", "Imaan Abrahams"],
        ["Date", "04 December 2026"],
        ["Workbook", "Codveda_Advanced_Excel_Data_Analysis.xlsx"],
        [],
        ["Metric", "Value", "Notes"],
        ["Datasets", 4, "Iris, house prices, sentiment, churn"],
        ["Cleaned records", 4696, "710 + 3,333 + 506 + 147"],
        ["Sentiment posts", S["rows_clean"], "Cleaned social-media posts"],
        ["Positive sentiment share", S["polarity_counts"]["Positive"] / S["rows_clean"], "434 of 710 posts"],
        ["Negative sentiment share", S["polarity_counts"]["Negative"] / S["rows_clean"], "191 of 710 posts"],
        ["Neutral sentiment share", S["polarity_counts"]["Neutral"] / S["rows_clean"], "85 of 710 posts"],
        ["Churn rate", C["churn_rate"], "483 of 3,333 customers"],
        ["Churn 95% CI low", C["churn_ci"][0], ""],
        ["Churn 95% CI high", C["churn_ci"][1], ""],
        ["International plan churn", C["by_international_plan"]["Yes"]["churn_rate"], "vs 11.5% for no plan"],
        ["Service calls 4+ churn", C["by_service_call_band"]["4+"]["churn_rate"], "vs 11.4% for 0-1 calls"],
        ["House model R-squared", H["regression"]["r2"], "RM, LSTAT, PTRATIO (67.9%)"],
        ["Iris ANOVA F", I["anova_petal_length"]["f"], "petal length, p < 0.001"],
        ["Iris eta-squared", I["anova_petal_length"]["eta_squared"], "94.0% of variance explained"],
        ["Monte Carlo mean price ($000s)", H["monte_carlo"]["mean"], "5,000 simulated homes"],
    ]

    # --- Churn summaries --------------------------------------------
    churn_summary: list[list[object]] = [["Churn summary - static tables for Google Sheets pivot rebuild"]]
    churn_summary += [[], ["Churn by international plan"],
                      ["International plan", "Customers", "Churned", "Churn rate"]]
    for label, vals in C["by_international_plan"].items():
        churn_summary.append([label, vals["n"], vals["churned"], vals["churn_rate"]])
    churn_summary += [[], ["Churn by customer service calls"],
                      ["Service calls", "Customers", "Churned", "Churn rate"]]
    for label, vals in C["by_service_call_band"].items():
        churn_summary.append([label, vals["n"], vals["churned"], vals["churn_rate"]])
    churn_summary += [[], ["Churn by voice mail plan"],
                      ["Voice mail plan", "Customers", "Churned", "Churn rate"]]
    for label, vals in C["by_voice_mail_plan"].items():
        churn_summary.append([label, vals["n"], vals["churned"], vals["churn_rate"]])
    churn_summary += [[], ["Churn by customer value"],
                      ["High-value customer", "Customers", "Churned", "Churn rate"]]
    for label, vals in C["high_value_churn"].items():
        churn_summary.append([label, vals["n"], vals["churned"], vals["churn_rate"]])
    churn_summary += [[], ["Top 15 states by customers"],
                      ["State", "Customers", "Churned", "Churn rate"]]
    for state, vals in sorted(C["by_state"].items(), key=lambda kv: -kv[1]["n"])[:15]:
        churn_summary.append([state, vals["n"], vals["churned"], vals["churn_rate"]])

    # --- Sentiment summaries ----------------------------------------
    sent_summary: list[list[object]] = [["Sentiment summary - static tables for Google Sheets pivot rebuild"]]
    sent_summary += [[], ["Polarity distribution"],
                     ["Polarity", "Posts", "Share", "Avg engagement", "Avg likes"]]
    total = S["rows_clean"]
    for pol in ["Positive", "Neutral", "Negative"]:
        sent_summary.append([pol, S["polarity_counts"][pol], S["polarity_counts"][pol] / total,
                             S["avg_engagement"][pol], S["avg_likes"][pol]])
    sent_summary += [[], ["Polarity by platform"],
                     ["Platform", "Positive", "Neutral", "Negative", "Total"]]
    for platform, counts in S["by_platform"].items():
        pos, neu, neg = counts.get("Positive", 0), counts.get("Neutral", 0), counts.get("Negative", 0)
        sent_summary.append([platform, pos, neu, neg, pos + neu + neg])
    sent_summary += [[], ["Top 15 countries"],
                     ["Country", "Positive", "Neutral", "Negative", "Total"]]
    for country, counts in list(S["by_country_top"].items())[:15]:
        pos, neu, neg = counts.get("Positive", 0), counts.get("Neutral", 0), counts.get("Negative", 0)
        sent_summary.append([country, pos, neu, neg, pos + neu + neg])
    sent_summary += [[], ["Polarity by year"],
                     ["Year", "Positive", "Neutral", "Negative", "Total"]]
    for year, counts in S["by_year"].items():
        pos, neu, neg = counts.get("Positive", 0), counts.get("Neutral", 0), counts.get("Negative", 0)
        sent_summary.append([int(year), pos, neu, neg, pos + neu + neg])

    # --- House model -------------------------------------------------
    reg = H["regression"]
    house_summary: list[list[object]] = [["House price model - coefficients, scenarios and simulation"]]
    house_summary += [[], ["Model fit"],
                      ["Statistic", "Value"],
                      ["R-squared", reg["r2"]], ["Adjusted R-squared", reg["adj_r2"]],
                      ["Residual standard error", reg["rse"]], ["F statistic", reg["f"]],
                      ["F p-value", reg["f_p"]], ["Durbin-Watson", reg["durbin_watson"]],
                      [], ["Coefficients"],
                      ["Term", "Coefficient", "Std error", "t", "p-value", "CI low", "CI high"]]
    for coef in reg["coefficients"]:
        house_summary.append([coef["term"], coef["coef"], coef["se"], coef["t"], coef["p"],
                              coef["ci_low"], coef["ci_high"]])
    house_summary += [[], ["Variance inflation factors"],
                      ["Term", "R-squared vs others", "VIF"]]
    for vif in reg["vif"]:
        house_summary.append([vif["term"], vif["r2"], vif["vif"]])
    house_summary += [[], ["Saved scenarios"], ["Scenario", "Predicted price ($000s)"]]
    for name, value in H["scenarios"].items():
        house_summary.append([name, value])
    house_summary += [[], ["Rooms sensitivity (all else at averages)"],
                      ["Rooms", "Predicted price ($000s)"]]
    for row in H["rm_sensitivity"]:
        house_summary.append([row["rm"], row["predicted_price"]])
    house_summary += [[], ["Monte Carlo (5,000 runs)"], ["Statistic", "Value"]]
    for key in ["n", "mean", "median", "sd", "p05", "p25", "p75", "p95",
                "prob_above_25", "prob_above_30", "prob_below_15"]:
        house_summary.append([key, H["monte_carlo"][key]])

    # --- Iris stats --------------------------------------------------
    iris_summary: list[list[object]] = [["Iris - species means and ANOVA"]]
    iris_summary += [[], ["Species means"],
                     ["Species", "n", "Petal length", "Petal width", "Sepal length", "Sepal width"]]
    for species in ["Setosa", "Versicolor", "Virginica"]:
        d = I["descriptive_by_species"][species]
        iris_summary.append([species, d["n"], d["petal_length"]["mean"], d["petal_width"]["mean"],
                             d["sepal_length"]["mean"], d["sepal_width"]["mean"]])
    iris_summary += [[], ["One-way ANOVA - petal length"],
                     ["Statistic", "Value"],
                     ["F", I["anova_petal_length"]["f"]],
                     ["p-value", I["anova_petal_length"]["p"]],
                     ["Eta-squared", I["anova_petal_length"]["eta_squared"]],
                     ["Groups", ", ".join(I["anova_petal_length"]["groups"])],
                     [], ["Pairwise t-tests"],
                     ["Group A", "Group B", "t", "p", "Bonferroni p"]]
    for pair in I["pairwise_petal_length"]:
        iris_summary.append([pair["group_a"], pair["group_b"], pair["t"], pair["p"],
                             pair["p_bonferroni"]])

    return [
        ("README", [], "readme"),
        ("Executive_Summary", exec_rows, "summary"),
        ("Sentiment_Data", sentiment, "data"),
        ("Sentiment_Label_Map", label_map, "data"),
        ("Churn_Data", churn, "data"),
        ("House_Data", house, "data"),
        ("Iris_Data", iris, "data"),
        ("Churn_Summary", churn_summary, "summary"),
        ("Sentiment_Summary", sent_summary, "summary"),
        ("House_Model", house_summary, "summary"),
        ("Iris_Stats", iris_summary, "summary"),
    ]


README_LINES = [
    ("Codveda Advanced Excel & Data Analysis - Google Sheets import pack", ""),
    ("", ""),
    ("Prepared by", "Imaan Abrahams"),
    ("Date", "04 December 2026"),
    ("", ""),
    ("WHAT IS IN THIS PACK", ""),
    ("Google_Sheets_Import.xlsx", "11 sheets: cover, executive summary, four cleaned datasets, label map and four summary sheets."),
    ("csv/", "The same sheets as individual CSV files, for importing one sheet at a time."),
    ("", ""),
    ("HOW TO IMPORT THE WHOLE WORKBOOK", ""),
    ("1", "Open Google Drive in a browser and upload Google_Sheets_Import.xlsx."),
    ("2", "Right-click the uploaded file and choose Open with > Google Sheets."),
    ("3", "In Google Sheets choose File > Save as Google Sheets to keep an editable copy."),
    ("4", "Rename the copy to Codveda_Advanced_Excel_Data_Analysis_Google_Sheets."),
    ("", ""),
    ("HOW TO ADD IT TO THE SHARED GOOGLE SHEET", ""),
    ("1", "Open https://docs.google.com/spreadsheets/d/13E5sOcX2nLVwAl5bTQG-5wqK5AjLvtFkSmUtcjt5T_s/edit"),
    ("2", "Choose File > Import > Upload, select Google_Sheets_Import.xlsx and choose Insert new sheets."),
    ("3", "Repeat for individual CSVs if you want each table on its own tab."),
    ("", ""),
    ("HOW TO REBUILD THE EXCEL PIVOTTABLES", ""),
    ("Churn", "Select the Churn_Data tab, then Insert > Pivot table. Rows: international_plan; Values: COUNTA of churn and AVERAGE of churn."),
    ("Churn 2", "Rows: service_call_band or state; Values: COUNTA of churn and AVERAGE of churn."),
    ("Sentiment", "Select Sentiment_Data, then Insert > Pivot table. Rows: polarity; Values: COUNTA of text. Add platform or year as a column."),
    ("Charts", "Select the pivot output and choose Insert > Chart. Column, bar and donut charts match the Excel workbook."),
    ("", ""),
    ("WHAT TRANSFERS AND WHAT DOES NOT", ""),
    ("Transfers", "Data, formulas, number formats, merged cells, conditional formatting and most chart images."),
    ("Does not transfer", "Native Excel PivotTable objects, PivotCharts and slicers. Recreate them with Google Sheets pivot tables using the steps above."),
    ("", ""),
    ("SHEET GUIDE", ""),
    ("Executive_Summary", "Headline metrics from the report."),
    ("Sentiment_Data", "710 cleaned posts, 21 columns."),
    ("Sentiment_Label_Map", "191 raw labels mapped to Positive / Neutral / Negative."),
    ("Churn_Data", "3,333 cleaned customers, 28 columns."),
    ("House_Data", "506 cleaned homes, 17 columns."),
    ("Iris_Data", "147 cleaned flowers, 8 columns."),
    ("Churn_Summary", "Static churn tables ready to chart."),
    ("Sentiment_Summary", "Polarity, platform, country and year tables."),
    ("House_Model", "Regression coefficients, scenarios, sensitivity and Monte Carlo."),
    ("Iris_Stats", "Species means, ANOVA and pairwise tests."),
]


def build_workbook(sheets: list[tuple[str, list[list[object]], str]]) -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    path = OUT / "Google_Sheets_Import.xlsx"
    wb = xlsxwriter.Workbook(str(path))
    wb.set_properties({
        "title": "Codveda Advanced Excel & Data Analysis - Google Sheets import pack",
        "author": "Imaan Abrahams",
        "subject": "Clean data and summary tables for Google Sheets",
    })
    title_fmt = wb.add_format({"bold": True, "font_size": 16, "font_color": WHITE,
                               "bg_color": NAVY, "valign": "vcenter"})
    head_fmt = wb.add_format({"bold": True, "font_size": 10, "font_color": WHITE,
                              "bg_color": TEAL, "border": 1, "border_color": WHITE,
                              "valign": "vcenter", "text_wrap": True})
    text_fmt = wb.add_format({"font_size": 10, "valign": "top"})
    wrap_fmt = wb.add_format({"font_size": 10, "valign": "top", "text_wrap": True})
    int_fmt = wb.add_format({"font_size": 10, "num_format": "#,##0"})
    dec_fmt = wb.add_format({"font_size": 10, "num_format": "#,##0.00"})
    pct_fmt = wb.add_format({"font_size": 10, "num_format": "0.0%"})
    pval_fmt = wb.add_format({"font_size": 10, "num_format": "0.0000"})

    for name, rows, kind in sheets:
        ws = wb.add_worksheet(name)
        ws.set_tab_color(NAVY if kind == "readme" else TEAL)
        ws.hide_gridlines(2)
        ws.freeze_panes(1 if kind == "data" else 0, 0)

        if kind == "readme":
            ws.set_column("A:A", 26)
            ws.set_column("B:B", 105)
            ws.merge_range(0, 0, 0, 1, "Codveda Advanced Excel & Data Analysis - Google Sheets import pack", title_fmt)
            ws.set_row(0, 30)
            r = 2
            for label, text in README_LINES:
                if not label and not text:
                    r += 1
                    continue
                ws.write(r, 0, label, wrap_fmt)
                ws.write(r, 1, text, wrap_fmt)
                ws.set_row(r, 30 if len(text) > 90 else 16)
                r += 1
            continue

        if kind == "data":
            ws.autofilter(0, 0, len(rows) - 1, len(rows[0]) - 1)
            for c, value in enumerate(rows[0]):
                ws.write(0, c, value, head_fmt)
            for r, row in enumerate(rows[1:], start=1):
                for c, value in enumerate(row):
                    text = str(value)
                    if text and text.lstrip("-").replace(".", "", 1).isdigit() and not (
                            text.startswith("0") and len(text) > 1 and "." not in text):
                        number = float(text)
                        if number.is_integer() and abs(number) < 1e15:
                            ws.write_number(r, c, int(number), int_fmt)
                        else:
                            ws.write_number(r, c, number, dec_fmt)
                    else:
                        ws.write_string(r, c, text, text_fmt)
            ws.set_row(0, 28)
            for c in range(len(rows[0])):
                width = min(28, max(10, max(len(str(row[c])) for row in rows[:80]) + 2))
                ws.set_column(c, c, width)
            continue

        # summary sheets: style the first row if it is a long title, and any
        # "header-like" rows (first cell text, following cells short labels).
        max_cols = max(len(r) for r in rows)
        for c in range(max_cols):
            width = 12
            for r in rows:
                if c < len(r):
                    width = max(width, min(60, len(str(r[c])) + 2))
            ws.set_column(c, c, width)
        headers: list[str] = []
        for r, row in enumerate(rows):
            if not row:
                continue
            if r == 0:
                if len(row) > 1:
                    ws.merge_range(0, 0, 0, len(row) - 1, str(row[0]), title_fmt)
                else:
                    ws.write(0, 0, str(row[0]), title_fmt)
                ws.set_row(0, 26)
                continue
            is_header = (
                len(row) > 1
                and isinstance(row[1], str)
                and str(row[1]) in {"Value", "Customers", "Posts", "Positive", "Term", "Statistic",
                                    "Species", "Country", "Year", "Rooms", "Platform", "Scenario",
                                    "International plan", "Service calls", "Voice mail plan",
                                    "High-value customer", "State", "Group A", "Polarity",
                                    "Predicted price ($000s)", "R-squared vs others", "Coefficient"}
            )
            if is_header:
                headers = [str(value).lower() for value in row]
                for c, value in enumerate(row):
                    ws.write(r, c, str(value), head_fmt)
                continue
            # section labels sit alone in column A
            if len(row) == 1:
                ws.write(r, 0, str(row[0]), wb.add_format(
                    {"bold": True, "font_size": 11, "font_color": NAVY}))
                continue
            for c, value in enumerate(row):
                if isinstance(value, (int, float)):
                    h = headers[c] if c < len(headers) else ""
                    label = str(row[0]).strip().lower()
                    is_pct = (
                        "rate" in label
                        or "share" in label
                        or "churn" in label
                        or "r-squared" in label
                        or "eta-squared" in label
                        or label.startswith("prob_")
                        or label.startswith("p(price")
                        or " ci " in f" {label} "
                        or "rate" in h
                        or "share" in h
                        or h.startswith("prob")
                    )
                    is_pvalue = ("p-value" in h or h in {"p", "bonferroni p"} or label in {"p-value", "f p-value"})
                    # keep F/count-like values as numbers, not percents
                    if label in {"f", "f statistic", "durbin-watson"} or h in {"f", "t", "coefficient", "std error", "ci low", "ci high", "avg engagement", "avg likes"}:
                        is_pct = False
                    if is_pvalue:
                        if 0 < abs(value) < 0.0001:
                            ws.write(r, c, "< 0.0001", text_fmt)
                        else:
                            ws.write_number(r, c, value, pval_fmt)
                    elif is_pct:
                        ws.write_number(r, c, value, pct_fmt)
                    elif isinstance(value, int):
                        ws.write_number(r, c, value, int_fmt)
                    else:
                        ws.write_number(r, c, value, dec_fmt)
                else:
                    ws.write(r, c, str(value), wrap_fmt)

    wb.close()
    print("Saved", path)


def write_csvs(sheets: list[tuple[str, list[list[object]], str]]) -> None:
    CSV_DIR.mkdir(parents=True, exist_ok=True)
    for name, rows, kind in sheets:
        if name == "README":
            continue
        path = CSV_DIR / f"{name}.csv"
        with path.open("w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.writer(fh)
            for row in rows:
                writer.writerow(row)
        print("Saved", path)
    import importlib.util
    spec = importlib.util.spec_from_file_location("polish_csv", Path(__file__).with_name("10_polish_csv.py"))
    polish = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(polish)
    polish.polish_google_sheets_csv(CSV_DIR)


def write_readme() -> None:
    path = OUT / "README.md"
    lines = [
        "# Google Sheets import pack",
        "",
        "Prepared by **Imaan Abrahams** - Codveda Advanced Excel & Data Analysis internship - 04 December 2026.",
        "",
        "This folder makes the Excel analysis usable in Google Sheets without losing the cleaned data.",
        "",
        "## Files",
        "",
        "- `Google_Sheets_Import.xlsx` - 11 tabs: README, Executive_Summary, the four cleaned datasets, the",
        "  sentiment label map and four summary tabs.",
        "- `csv/` - one clean, rectangular CSV per table (snake_case headers, UTF-8 BOM, CRLF), ready for a single-table import.",
        "",
        "## Import the whole workbook",
        "",
        "1. Upload `Google_Sheets_Import.xlsx` to Google Drive.",
        "2. Right-click it and choose **Open with > Google Sheets**.",
        "3. Choose **File > Save as Google Sheets** to keep an editable copy.",
        "",
        "## Add it to the shared Google Sheet",
        "",
        "Open the target sheet:",
        "https://docs.google.com/spreadsheets/d/13E5sOcX2nLVwAl5bTQG-5wqK5AjLvtFkSmUtcjt5T_s/edit",
        "",
        "Then choose **File > Import > Upload**, select the xlsx and pick **Insert new sheets**.",
        "Use the clean per-table files in `csv/` if you prefer to import one table at a time.",
        "",
        "## Rebuild the pivot analysis in Google Sheets",
        "",
        "Google Sheets does not keep native Excel PivotTable objects. The data and summary tables transfer;",
        "the pivots are quick to recreate:",
        "",
        "1. **Churn by plan:** select the `Churn_Data` tab -> Insert > Pivot table. Rows: `international_plan`;",
        "   Values: COUNTA of `churn` and AVERAGE of `churn`.",
        "2. **Churn by service calls / state:** same data, rows `service_call_band` or `state`.",
        "3. **Churn by value:** rows `high_value_customer`, same two values.",
        "4. **Sentiment by polarity:** select `Sentiment_Data` -> Insert > Pivot table. Rows: `polarity`;",
        "   Values: COUNTA of `text`. Add `platform` or `year` as a column.",
        "5. **Charts:** select the pivot output -> Insert > Chart. Column, bar and donut charts match the workbook.",
        "",
        "## What transfers",
        "",
        "- Cleaned data, formulas, number formats, merged cells and conditional formatting.",
        "- The static summary tables on `Churn_Summary`, `Sentiment_Summary`, `House_Model` and `Iris_Stats`.",
        "",
        "## What does not transfer",
        "",
        "- Native Excel PivotTables, PivotCharts and slicers. Recreate them with the steps above.",
        "- Embedded PNG images (the dashboard images) - add them from the `charts/` folder if needed.",
        "",
        "## Tab guide",
        "",
        "| Tab | Contents |",
        "| --- | --- |",
        "| Executive_Summary | Headline metrics from the report |",
        "| Sentiment_Data | 710 cleaned posts, 21 columns |",
        "| Sentiment_Label_Map | 191 raw labels mapped to three polarities |",
        "| Churn_Data | 3,333 cleaned customers, 28 columns |",
        "| House_Data | 506 cleaned homes, 17 columns |",
        "| Iris_Data | 147 cleaned flowers, 8 columns |",
        "| Churn_Summary | Static churn tables ready to chart |",
        "| Sentiment_Summary | Polarity, platform, country and year tables |",
        "| House_Model | Regression, scenarios, sensitivity and Monte Carlo |",
        "| Iris_Stats | Species means, ANOVA and pairwise tests |",
        "",
        "## CSV table files",
        "",
        "Every summary tab is also exported as separate clean per-table CSVs in `csv/` so each file has",
        "one header row, consistent columns, no blank rows and snake_case names:",
        "",
        "- `Executive_Metadata.csv`, `Headline_Metrics.csv`",
        "- `Churn_By_International_Plan.csv`, `Churn_By_Service_Calls.csv`, `Churn_By_Voice_Mail.csv`, `Churn_By_Customer_Value.csv`, `Churn_Top_States.csv`",
        "- `Sentiment_Polarity_Distribution.csv`, `Sentiment_By_Platform.csv`, `Sentiment_Top_Countries.csv`, `Sentiment_By_Year.csv`",
        "- `House_Model_Fit.csv`, `House_Coefficients.csv`, `House_VIF.csv`, `House_Scenarios.csv`, `House_Rooms_Sensitivity.csv`, `House_Monte_Carlo.csv`",
        "- `Iris_Species_Means.csv`, `Iris_ANOVA.csv`, `Iris_Pairwise_T_Tests.csv`",
        "- `Churn_Data.csv`, `Sentiment_Data.csv`, `House_Data.csv`, `Iris_Data.csv`, `Sentiment_Label_Map.csv`",
    ]
    path.write_text("\n".join(lines), encoding="utf-8")
    print("Saved", path)


def main() -> None:
    sheets = sheet_rows()
    build_workbook(sheets)
    write_csvs(sheets)
    write_readme()


if __name__ == "__main__":
    main()
