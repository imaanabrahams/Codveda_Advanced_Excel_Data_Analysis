"""
Codveda Advanced Excel & Data Analysis Internship
Step 3 - Build the Excel workbook with xlsxwriter.

The workbook is created with formatting, formulas, native charts and images.
A second script (04_add_pivots.py) opens it in Excel and adds real
PivotTables and PivotCharts.

Run from the project root:
    python scripts/03_build_excel.py
"""

import csv
import json
import math
from pathlib import Path

import xlsxwriter
from PIL import Image

PROJECT = Path(__file__).resolve().parents[1]
CLEAN = PROJECT / "data" / "cleaned"
CHARTS = PROJECT / "charts"
OUT = PROJECT / "deliverables"
OUT.mkdir(parents=True, exist_ok=True)
WORKBOOK_PATH = OUT / "Codveda_Advanced_Excel_Data_Analysis.xlsx"

# ---------------------------------------------------------------------------
# Brand palette
# ---------------------------------------------------------------------------
NAVY = "#0B1F3A"
NAVY_2 = "#132B4A"
TEAL = "#1F7A8C"
GOLD = "#D4A017"
CORAL = "#E4572E"
GREEN = "#2A9D8F"
RED = "#C0392B"
BLUE = "#2E86AB"
GRAY = "#5C677D"
MID_GRAY = "#8A97A8"
LIGHT = "#EEF3F8"
LIGHT_2 = "#F7F9FC"
WHITE = "#FFFFFF"
BORDER = "#D5DCE6"

# ---------------------------------------------------------------------------
# Load data and metrics
# ---------------------------------------------------------------------------


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def load_metrics():
    with open(PROJECT / "report_assets" / "metrics.json", encoding="utf-8") as f:
        return json.load(f)


METRICS = load_metrics()
SENTIMENT = read_csv(CLEAN / "sentiment_cleaned.csv")
CHURN = read_csv(CLEAN / "churn_cleaned.csv")
HOUSE = read_csv(CLEAN / "house_cleaned.csv")
IRIS = read_csv(CLEAN / "iris_cleaned.csv")
LABEL_MAP = read_csv(CLEAN / "sentiment_label_map.csv")

# ---------------------------------------------------------------------------
# Workbook and formats
# ---------------------------------------------------------------------------

wb = xlsxwriter.Workbook(str(WORKBOOK_PATH))
SHEETS = {}
SHEET_NAMES = [
    "00_Cover",
    "01_Dashboard",
    "02_Project_Brief",
    "03_Data_Dictionary",
    "04_Cleaning_Log",
    "05_Sentiment_Data",
    "06_Sentiment_Label_Map",
    "07_Churn_Data",
    "08_House_Data",
    "09_Iris_Data",
    "10_Churn_Pivot_Dashboard",
    "11_Churn_PivotTables",
    "12_Sentiment_Pivot_Dashboard",
    "13_Sentiment_PivotTables",
    "14_Stats_Iris",
    "15_Stats_House",
    "16_Stats_Churn",
    "17_Stats_Sentiment",
    "18_WhatIf_House",
    "19_Excel_Skills",
    "20_ReadMe",
]


def create_sheets():
    """Create every sheet up front so charts can reference later sheets."""
    for name in SHEET_NAMES:
        SHEETS[name] = wb.add_worksheet(name)

wb.set_properties({
    "title": "Codveda Advanced Excel & Data Analysis Portfolio",
    "subject": "Data cleaning, pivot analysis, statistics and scenario modelling",
    "author": "Imaan Abraham",
    "company": "Codveda Technology Internship",
    "comments": "Built from four cleaned datasets: Iris, House Prices, Sentiment and Churn.",
})
wb.set_calc_mode("auto")
wb.set_size(1700, 980)
wb.formats[0].set_font_name("Aptos")
wb.formats[0].set_font_size(10)


def fmt(**kwargs):
    base = {"font_name": "Aptos", "font_size": 10, "font_color": NAVY, "valign": "vcenter"}
    base.update(kwargs)
    return wb.add_format(base)


F = {
    "title": fmt(font_name="Aptos Display", font_size=26, bold=True, font_color=WHITE, bg_color=NAVY),
    "title_dark": fmt(font_name="Aptos Display", font_size=24, bold=True, font_color=NAVY),
    "subtitle": fmt(font_size=11, font_color=MID_GRAY, italic=True),
    "subtitle_white": fmt(font_size=11, font_color="#C9D6E8"),
    "section": fmt(font_size=12, bold=True, font_color=TEAL),
    "section_white": fmt(font_size=12, bold=True, font_color=GOLD),
    "body": fmt(font_size=10, font_color=NAVY, text_wrap=True, valign="top"),
    "body_center": fmt(font_size=10, font_color=NAVY, align="center"),
    "body_bold": fmt(font_size=10, bold=True, font_color=NAVY),
    "small": fmt(font_size=9, font_color=GRAY),
    "small_white": fmt(font_size=9, font_color="#C9D6E8"),
    "tiny": fmt(font_size=8, font_color=MID_GRAY),
    "note": fmt(font_size=9, font_color=GRAY, italic=True, text_wrap=True, valign="top"),
    "kpi_value": fmt(font_name="Aptos Display", font_size=26, bold=True, font_color=GOLD, bg_color=NAVY_2, align="center"),
    "kpi_label": fmt(font_size=9, font_color="#D8E2F0", bg_color=NAVY_2, align="center"),
    "header": fmt(font_size=10, bold=True, font_color=WHITE, bg_color=TEAL, align="center", text_wrap=True, border=1, border_color=WHITE),
    "header_left": fmt(font_size=10, bold=True, font_color=WHITE, bg_color=TEAL, align="left", text_wrap=True, border=1, border_color=WHITE),
    "header_navy": fmt(font_size=10, bold=True, font_color=WHITE, bg_color=NAVY, align="center", text_wrap=True, border=1, border_color=NAVY_2),
    "label": fmt(font_size=9, bold=True, font_color=NAVY, bg_color=LIGHT, border=1, border_color=BORDER),
    "cell": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER),
    "cell_center": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER, align="center"),
    "cell_wrap": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER, text_wrap=True, valign="top"),
    "num": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER, num_format="0.00"),
    "num1": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER, num_format="0.0"),
    "num3": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER, num_format="0.000"),
    "pct1": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER, num_format="0.0%"),
    "pct2": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER, num_format="0.00%"),
    "int": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER, num_format="#,##0"),
    "money": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER, num_format="$#,##0.00"),
    "money1": fmt(font_size=9, font_color=NAVY, border=1, border_color=BORDER, num_format="$#,##0.0"),
    "link": fmt(font_size=10, bold=True, font_color=WHITE, bg_color=TEAL, align="center", border=1, border_color=WHITE),
    "link_dark": fmt(font_size=10, bold=True, font_color=TEAL, underline=1),
    "green": fmt(font_size=9, font_color=GREEN, bold=True, border=1, border_color=BORDER, align="center"),
    "red": fmt(font_size=9, font_color=RED, bold=True, border=1, border_color=BORDER, align="center"),
    "gold": fmt(font_size=9, font_color=GOLD, bold=True, border=1, border_color=BORDER, align="center"),
    "callout": fmt(font_size=10, font_color=NAVY, bg_color="#FFF7E0", border=1, border_color=GOLD, text_wrap=True, valign="top"),
    "callout_teal": fmt(font_size=10, font_color=NAVY, bg_color="#E8F4F6", border=1, border_color=TEAL, text_wrap=True, valign="top"),
}

# Formats for tables - use a single format per type
TABLE_FMT = {
    "text": fmt(font_size=9, font_color=NAVY),
    "int": fmt(font_size=9, font_color=NAVY, num_format="#,##0"),
    "num": fmt(font_size=9, font_color=NAVY, num_format="0.00"),
    "num3": fmt(font_size=9, font_color=NAVY, num_format="0.000"),
    "num5": fmt(font_size=9, font_color=NAVY, num_format="0.00000"),
    "pct": fmt(font_size=9, font_color=NAVY, num_format="0.0%"),
    "money": fmt(font_size=9, font_color=NAVY, num_format="$#,##0.00"),
}


def sheet_title(ws, title, subtitle, last_col=13, dark=False):
    """Standard title block for analysis sheets."""
    bg = NAVY if dark else WHITE
    fg = WHITE if dark else NAVY
    title_fmt = fmt(font_name="Aptos Display", font_size=22, bold=True, font_color=fg, bg_color=bg)
    sub_fmt = fmt(font_size=10, font_color="#C9D6E8" if dark else MID_GRAY, bg_color=bg, italic=True)
    ws.merge_range(0, 0, 0, last_col, title, title_fmt)
    ws.merge_range(1, 0, 1, last_col, subtitle, sub_fmt)
    ws.set_row(0, 34)
    ws.set_row(1, 20)


def section(ws, row, text, last_col=13, color=TEAL):
    f = fmt(font_size=12, bold=True, font_color=color)
    ws.merge_range(row, 0, row, last_col, text, f)
    ws.set_row(row, 22)


def note(ws, row, text, last_col=13):
    ws.merge_range(row, 0, row, last_col, text, F["note"])
    ws.set_row(row, 30)


def insert_image_fit(ws, row, col, filename, target_width=620, offset_x=5, offset_y=5):
    """Insert a PNG at a target width in pixels, preserving aspect ratio."""
    with Image.open(filename) as im:
        w, h = im.size
    scale = target_width / w
    ws.insert_image(row, col, str(filename), {
        "x_scale": scale,
        "y_scale": scale,
        "x_offset": offset_x,
        "y_offset": offset_y,
    })


def write_headers(ws, row, col, headers, fmt=None):
    fmt = fmt or F["header_left"]
    for j, h in enumerate(headers):
        ws.write(row, col + j, h, fmt)


def wf(ws, row, col, formula, value, cell_format=None):
    """Write a formula with a cached value so it displays before recalculation."""
    ws.write_formula(row, col, formula, cell_format or F["num"], value)


def write_kpi(ws, row, col, value, label, value_fmt=None, label_fmt=None, width_cols=2):
    """Write a two-row KPI card over merged cells."""
    value_fmt = value_fmt or F["kpi_value"]
    label_fmt = label_fmt or F["kpi_label"]
    ws.merge_range(row, col, row, col + width_cols - 1, value, value_fmt)
    ws.merge_range(row + 1, col, row + 1, col + width_cols - 1, label, label_fmt)
    ws.set_row(row, 38)
    ws.set_row(row + 1, 18)


# ---------------------------------------------------------------------------
# Data sheet helpers
# ---------------------------------------------------------------------------

SCHEMAS = {
    "sentiment": {
        "headers": [
            "text", "sentiment_raw", "emotion", "polarity", "sentiment_score",
            "timestamp", "date", "year", "month", "day", "hour", "user", "platform",
            "country", "hashtags", "hashtag_count", "retweets", "likes", "engagement",
            "text_length", "word_count",
        ],
        "numeric": {"sentiment_score", "year", "month", "day", "hour", "hashtag_count",
                    "retweets", "likes", "engagement", "text_length", "word_count"},
        "table": "tblSentiment",
        "style": "Table Style Medium 2",
    },
    "churn": {
        "headers": [
            "state", "account_length", "area_code", "international_plan", "voice_mail_plan",
            "number_vmail_messages", "total_day_minutes", "total_day_calls", "total_day_charge",
            "total_eve_minutes", "total_eve_calls", "total_eve_charge", "total_night_minutes",
            "total_night_calls", "total_night_charge", "total_intl_minutes", "total_intl_calls",
            "total_intl_charge", "customer_service_calls", "churn", "data_split", "total_minutes",
            "total_calls", "total_charge", "avg_charge_per_minute", "churn_label",
            "service_call_band", "high_value_customer",
        ],
        "numeric": {
            "account_length", "number_vmail_messages", "total_day_minutes", "total_day_calls",
            "total_day_charge", "total_eve_minutes", "total_eve_calls", "total_eve_charge",
            "total_night_minutes", "total_night_calls", "total_night_charge", "total_intl_minutes",
            "total_intl_calls", "total_intl_charge", "customer_service_calls", "churn",
            "total_minutes", "total_calls", "total_charge", "avg_charge_per_minute",
        },
        "table": "tblChurn",
        "style": "Table Style Medium 9",
    },
    "house": {
        "headers": [
            "crim", "zn", "indus", "chas", "nox", "rm", "age", "dis", "rad", "tax",
            "ptratio", "b", "lstat", "medv", "price_band", "rooms_category", "log_medv",
        ],
        "numeric": {"crim", "zn", "indus", "chas", "nox", "rm", "age", "dis", "rad", "tax",
                    "ptratio", "b", "lstat", "medv", "log_medv"},
        "table": "tblHouse",
        "style": "Table Style Medium 5",
    },
    "iris": {
        "headers": [
            "sepal_length", "sepal_width", "petal_length", "petal_width", "species",
            "petal_area", "sepal_area", "petal_ratio",
        ],
        "numeric": {"sepal_length", "sepal_width", "petal_length", "petal_width",
                    "petal_area", "sepal_area", "petal_ratio"},
        "table": "tblIris",
        "style": "Table Style Medium 6",
    },
}

DATA_ROWS = {
    "sentiment": SENTIMENT,
    "churn": CHURN,
    "house": HOUSE,
    "iris": IRIS,
}


def table_data(key):
    schema = SCHEMAS[key]
    rows = DATA_ROWS[key]
    data = [schema["headers"]]
    for r in rows:
        row = []
        for h in schema["headers"]:
            value = r[h]
            if h in schema["numeric"]:
                if value in ("", None):
                    row.append(None)
                elif h in {"sentiment_score", "year", "month", "day", "hour", "hashtag_count",
                           "retweets", "likes", "engagement", "text_length", "word_count",
                           "account_length", "number_vmail_messages", "total_day_calls",
                           "total_eve_calls", "total_night_calls", "total_intl_calls",
                           "customer_service_calls", "churn", "total_calls", "chas", "rad"}:
                    row.append(int(float(value)))
                else:
                    row.append(float(value))
            else:
                row.append(value)
        data.append(row)
    return data


def write_data_sheet(name, key, tab_color, freeze_col=2):
    ws = SHEETS[name]
    ws.set_tab_color(tab_color)
    ws.hide_gridlines(2)
    ws.set_zoom(85)
    schema = SCHEMAS[key]
    data = table_data(key)
    nrows = len(data) - 1
    ncols = len(schema["headers"])
    # Column widths - text columns get more room
    widths = []
    for h in schema["headers"]:
        if h in {"text", "hashtags", "timestamp"}:
            widths.append(42 if h == "text" else 30)
        elif h in {"user", "country", "platform", "price_band", "rooms_category", "data_split", "churn_label", "service_call_band"}:
            widths.append(16)
        else:
            widths.append(13)
    for i, w in enumerate(widths):
        ws.set_column(i, i, w)
    columns = [{"header": h, "format": TABLE_FMT["int" if h in schema["numeric"] else "text"]}
               for h in schema["headers"]]
    ws.add_table(0, 0, nrows, ncols - 1, {
        "name": schema["table"],
        "style": schema["style"],
        "header_row": True,
        "data": data[1:],
        "columns": columns,
        "autofilter": True,
    })
    ws.freeze_panes(1, freeze_col)
    ws.set_row(0, 30)
    ws.set_landscape()
    ws.set_paper(9)
    ws.set_margins(0.3, 0.3, 0.4, 0.4)
    ws.set_header(f"&L&\"Aptos,Bold\"&10Codveda Data Analysis  |  {name}&R&\"Aptos\"&9&A")
    ws.set_footer("&L&9Cleaned dataset&R&9Page &P of &N")
    # Conditional formatting for churn and polarity
    if key == "churn":
        churn_col = schema["headers"].index("churn")
        ws.conditional_format(1, churn_col, nrows, churn_col, {
            "type": "cell", "criteria": "==", "value": 1,
            "format": wb.add_format({"bg_color": "#F8D7DA", "font_color": RED, "bold": True}),
        })
    if key == "sentiment":
        pol_col = schema["headers"].index("polarity")
        ws.conditional_format(1, pol_col, nrows, pol_col, {
            "type": "text", "criteria": "containing", "value": "Positive",
            "format": wb.add_format({"bg_color": "#D8F3E6", "font_color": GREEN, "bold": True}),
        })
        ws.conditional_format(1, pol_col, nrows, pol_col, {
            "type": "text", "criteria": "containing", "value": "Negative",
            "format": wb.add_format({"bg_color": "#F8D7DA", "font_color": RED, "bold": True}),
        })
        ws.conditional_format(1, pol_col, nrows, pol_col, {
            "type": "text", "criteria": "containing", "value": "Neutral",
            "format": wb.add_format({"bg_color": "#FFF3CD", "font_color": "#8A6D00", "bold": True}),
        })
    return ws


# ---------------------------------------------------------------------------
# 00 Cover
# ---------------------------------------------------------------------------

def build_cover():
    ws = SHEETS["00_Cover"]
    ws.hide_gridlines(2)
    ws.set_tab_color(NAVY)
    ws.set_column("A:A", 2)
    ws.set_column("B:M", 12)
    ws.set_column("N:N", 2)
    navy_fmt = fmt(bg_color=NAVY)
    for r in range(0, 46):
        ws.set_row(r, 18, navy_fmt)
    ws.set_column("A:A", 2, navy_fmt)
    ws.set_column("B:M", 12, navy_fmt)
    ws.set_column("N:N", 2, navy_fmt)
    # Top accent
    ws.merge_range("A1:N2", "", fmt(bg_color=GOLD))
    ws.merge_range("B4:M4", "CODVEVA TECHNOLOGY  ·  DATA ANALYSIS INTERNSHIP", fmt(font_size=11, bold=True, font_color=GOLD, bg_color=NAVY))
    ws.merge_range("B6:M8", "ADVANCED EXCEL\n& DATA ANALYSIS", fmt(font_name="Aptos Display", font_size=38, bold=True, font_color=WHITE, bg_color=NAVY, text_wrap=True, valign="vcenter"))
    ws.merge_range("B9:M10", "Customer & Market Insights Portfolio", fmt(font_name="Aptos Display", font_size=22, font_color="#C9D6E8", bg_color=NAVY, italic=True, valign="vcenter"))
    ws.merge_range("B12:M12", "Prepared for: Codveda Technology", fmt(font_size=12, bold=True, font_color=GOLD, bg_color=NAVY))
    ws.merge_range("B13:M13", "Prepared by: Imaan Abraham", fmt(font_size=12, font_color=WHITE, bg_color=NAVY))
    ws.merge_range("B14:M14", "Date: 04 December 2026", fmt(font_size=12, font_color=WHITE, bg_color=NAVY))
    ws.merge_range("B16:M16", "TASKS COMPLETED", fmt(font_size=10, bold=True, font_color=GOLD, bg_color=NAVY))
    tasks = [
        "Level 2 · Task 1  —  Data Cleaning & Preprocessing",
        "Level 2 · Task 2  —  Pivot Tables & Pivot Charts",
        "Level 2 · Task 3  —  Statistical & Data Analysis",
        "Level 3 · Task 3  —  Scenario & What-If Analysis (bonus)",
    ]
    for i, t in enumerate(tasks):
        ws.merge_range(17 + i, 1, 17 + i, 12, "  " + t, fmt(font_size=10, font_color=WHITE, bg_color=NAVY))
    ws.merge_range("B22:M22", "DATASETS", fmt(font_size=10, bold=True, font_color=GOLD, bg_color=NAVY))
    datasets = [
        "Iris — 147 clean records, 3 species, 4 measurements",
        "House Prices — 506 neighbourhoods, 14 predictors, median value target",
        "Social Sentiment — 710 posts, 3 platforms, 191 raw emotion labels standardised",
        "Customer Churn — 3,333 customers, 28 engineered fields, 14.5% churn rate",
    ]
    for i, t in enumerate(datasets):
        ws.merge_range(23 + i, 1, 23 + i, 12, "  " + t, fmt(font_size=10, font_color="#D8E2F0", bg_color=NAVY))
    # Navigation buttons
    buttons = [
        ("Executive dashboard", "01_Dashboard", 28, 1),
        ("Cleaning evidence", "04_Cleaning_Log", 28, 5),
        ("Pivot analysis", "10_Churn_Pivot_Dashboard", 28, 9),
        ("Statistical analysis", "14_Stats_Iris", 31, 1),
        ("What-if model", "18_WhatIf_House", 31, 5),
        ("Excel skills map", "19_Excel_Skills", 31, 9),
    ]
    for label, target, row, col in buttons:
        ws.merge_range(row, col, row, col + 2, label, F["link"])
        ws.write_url(row, col, f"internal:'{target}'!A1", F["link"], label)
    ws.merge_range("B35:M35", "The workbook is self-contained: every number can be traced to a cleaned data sheet, a formula or a documented calculation.", F["small_white"])
    ws.merge_range("B37:M37", "Tip: start with 01_Dashboard, then open 20_ReadMe for a guided tour.", fmt(font_size=9, italic=True, font_color=GOLD, bg_color=NAVY))
    ws.set_landscape()
    ws.set_paper(9)
    ws.set_margins(0.2, 0.2, 0.2, 0.2)
    return ws


# ---------------------------------------------------------------------------
# 01 Dashboard
# ---------------------------------------------------------------------------

def build_dashboard():
    ws = SHEETS["01_Dashboard"]
    ws.set_tab_color(GOLD)
    ws.hide_gridlines(2)
    ws.set_zoom(85)
    ws.set_column("A:A", 2)
    ws.set_column("B:M", 11.5)
    ws.set_column("N:N", 2)
    navy_fmt = fmt(bg_color=NAVY)
    for r in range(0, 52):
        if r < 3:
            ws.set_row(r, 17, navy_fmt)
        else:
            ws.set_row(r, 17)
    ws.merge_range("A1:N2", "EXECUTIVE DASHBOARD", fmt(font_name="Aptos Display", font_size=24, bold=True, font_color=WHITE, bg_color=NAVY))
    ws.merge_range("A3:N3", "Four datasets · Three Level 2 tasks · One advanced what-if model", fmt(font_size=10, font_color="#C9D6E8", bg_color=NAVY, italic=True))

    # KPI cards
    churn_rate = METRICS["churn"]["churn_rate"]
    pos_share = METRICS["sentiment"]["polarity_counts"]["Positive"] / METRICS["sentiment"]["rows_clean"]
    r2 = METRICS["house"]["regression"]["r2"]
    f_stat = METRICS["iris"]["anova_petal_length"]["f"]
    cards = [
        (f"{churn_rate*100:.1f}%", "Customer churn rate", B5 if False else CORAL),
        (f"{pos_share*100:.1f}%", "Positive social sentiment", GREEN),
        (f"{r2:.3f}", "House price model R²", TEAL),
        (f"{f_stat:,.0f}", "Iris ANOVA F-statistic", GOLD),
    ]
    starts = [1, 4, 7, 10]
    for (value, label, color), col in zip(cards, starts):
        val_fmt = fmt(font_name="Aptos Display", font_size=24, bold=True, font_color=color, bg_color=NAVY_2, align="center")
        lab_fmt = fmt(font_size=9, font_color="#D8E2F0", bg_color=NAVY_2, align="center")
        write_kpi(ws, 5, col, value, label, val_fmt, lab_fmt, width_cols=3)

    # Section: charts
    section(ws, 9, "What the data is telling us", last_col=13)
    # Chart 1: churn by plan
    chart1 = wb.add_chart({"type": "column"})
    chart1.add_series({
        "name": "Churn rate",
        "categories": "='10_Churn_Pivot_Dashboard'!$A$7:$A$8",
        "values": "='10_Churn_Pivot_Dashboard'!$D$7:$D$8",
        "fill": {"color": CORAL},
        "data_labels": {"value": True, "num_format": "0.0%", "font": {"size": 9, "color": NAVY}},
    })
    chart1.set_title({"name": "Churn rate by international plan", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart1.set_y_axis({"num_format": "0%", "major_gridlines": {"visible": True, "line": {"color": "#E4E9F0"}}, "min": 0, "max": 0.5})
    chart1.set_legend({"none": True})
    chart1.set_size({"width": 520, "height": 300})
    chart1.set_style(10)
    ws.insert_chart("B11", chart1, {"x_offset": 5, "y_offset": 5})

    # Chart 2: sentiment doughnut
    chart2 = wb.add_chart({"type": "doughnut"})
    chart2.add_series({
        "name": "Sentiment mix",
        "categories": "='12_Sentiment_Pivot_Dashboard'!$A$7:$A$9",
        "values": "='12_Sentiment_Pivot_Dashboard'!$B$7:$B$9",
        "points": [{"fill": {"color": GREEN}}, {"fill": {"color": GOLD}}, {"fill": {"color": RED}}],
        "data_labels": {"percentage": True, "num_format": "0.0%", "font": {"size": 9, "color": WHITE, "bold": True}},
    })
    chart2.set_title({"name": "Sentiment mix of 710 posts", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart2.set_legend({"position": "bottom", "font": {"size": 8}})
    chart2.set_size({"width": 520, "height": 300})
    chart2.set_style(10)
    ws.insert_chart("G11", chart2, {"x_offset": 5, "y_offset": 5})

    # Chart 3: service calls
    chart3 = wb.add_chart({"type": "column"})
    chart3.add_series({
        "name": "Churn rate",
        "categories": "='10_Churn_Pivot_Dashboard'!$A$14:$A$16",
        "values": "='10_Churn_Pivot_Dashboard'!$D$14:$D$16",
        "fill": {"color": TEAL},
        "data_labels": {"value": True, "num_format": "0.0%", "font": {"size": 9, "color": NAVY}},
    })
    chart3.set_title({"name": "Churn rate by customer service calls", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart3.set_y_axis({"num_format": "0%", "major_gridlines": {"visible": True, "line": {"color": "#E4E9F0"}}, "min": 0, "max": 0.6})
    chart3.set_legend({"none": True})
    chart3.set_size({"width": 520, "height": 300})
    chart3.set_style(10)
    ws.insert_chart("B26", chart3, {"x_offset": 5, "y_offset": 5})

    # Chart 4: sentiment by platform
    chart4 = wb.add_chart({"type": "bar", "subtype": "stacked"})
    chart4.add_series({
        "name": "Positive",
        "categories": "='12_Sentiment_Pivot_Dashboard'!$A$14:$A$16",
        "values": "='12_Sentiment_Pivot_Dashboard'!$B$14:$B$16",
        "fill": {"color": GREEN},
    })
    chart4.add_series({
        "name": "Neutral",
        "categories": "='12_Sentiment_Pivot_Dashboard'!$A$14:$A$16",
        "values": "='12_Sentiment_Pivot_Dashboard'!$C$14:$C$16",
        "fill": {"color": GOLD},
    })
    chart4.add_series({
        "name": "Negative",
        "categories": "='12_Sentiment_Pivot_Dashboard'!$A$14:$A$16",
        "values": "='12_Sentiment_Pivot_Dashboard'!$D$14:$D$16",
        "fill": {"color": RED},
    })
    chart4.set_title({"name": "Sentiment mix by platform", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart4.set_x_axis({"major_gridlines": {"visible": True, "line": {"color": "#E4E9F0"}}})
    chart4.set_legend({"position": "bottom", "font": {"size": 8}})
    chart4.set_size({"width": 520, "height": 300})
    chart4.set_style(10)
    ws.insert_chart("G26", chart4, {"x_offset": 5, "y_offset": 5})

    # Key findings
    section(ws, 41, "Key findings", last_col=13)
    findings = [
        "International-plan customers churn at 42.4%, almost 4× the 11.5% rate of other customers.",
        "Customers who contact support 4+ times churn at 51.7% — a strong early-warning signal.",
        "Positive posts attract 69.6 average engagements vs 53.7 for negative posts.",
        "House price is driven mainly by LSTAT (−) and RM (+); the model explains 67.9% of variation.",
        "Petal length separates the three iris species almost perfectly (ANOVA p < 0.001, η² = 0.94).",
    ]
    for i, text in enumerate(findings):
        ws.merge_range(42 + i, 1, 42 + i, 12, "•  " + text, F["body"])
        ws.set_row(42 + i, 17)
    note(ws, 48, "Colour key: green = positive / good, red = negative / risk, gold = key metric. All charts are linked to the summary tables later in the workbook.", 13)
    ws.set_landscape()
    ws.set_paper(9)
    ws.set_margins(0.3, 0.3, 0.35, 0.35)
    ws.set_header("&L&\"Aptos,Bold\"&10Codveda Data Analysis  |  Executive Dashboard&R&\"Aptos\"&9&A")
    ws.set_footer("&L&9Prepared by Imaan Abraham&R&9Page &P of &N")
    return ws


# ---------------------------------------------------------------------------
# 02 Project brief
# ---------------------------------------------------------------------------

def build_brief():
    ws = SHEETS["02_Project_Brief"]
    ws.set_tab_color(TEAL)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_column("A:A", 2)
    ws.set_column("B:B", 10)
    ws.set_column("C:H", 24)
    ws.set_column("I:M", 18)
    ws.set_column("N:N", 2)
    sheet_title(ws, "Project brief & task coverage", "What was asked, what was delivered, and where to find the evidence", 13)
    section(ws, 3, "Assignment requirement", 13)
    text = ("The Codveda Advanced Excel & Data Analysis internship asks interns to select and complete any two tasks. "
            "This portfolio completes all three Level 2 tasks as the core submission and adds a Level 3 what-if model as a bonus. "
            "Level 1 skills are demonstrated in the Excel Skills sheet.")
    ws.merge_range(4, 1, 5, 13, text, F["callout_teal"])
    ws.set_row(4, 30); ws.set_row(5, 30)

    section(ws, 7, "Task coverage matrix", 13)
    headers = ["Level", "Task", "Status", "Datasets used", "Key deliverable", "Evidence sheet"]
    widths = [8, 28, 12, 22, 34, 24]
    for j, h in enumerate(headers):
        ws.write(8, j + 1, h, F["header_left"])
    rows = [
        ["Level 1", "Logical, lookup, array & dynamic-array functions", "Foundation", "All", "Function demonstrations with live formulas", "19_Excel_Skills"],
        ["Level 2", "Task 1 — Data Cleaning & Preprocessing", "Complete", "Sentiment, Churn, House, Iris", "Cleaning log, label map, cleaned data tables", "04, 05, 06, 07, 08, 09"],
        ["Level 2", "Task 2 — Pivot Tables & Pivot Charts", "Complete", "Churn, Sentiment", "Formula-driven dashboards + real PivotTables", "10, 11, 12, 13"],
        ["Level 2", "Task 3 — Statistical & Data Analysis", "Complete", "Iris, House, Churn, Sentiment", "Descriptive stats, regression, t-tests, ANOVA, chi-square", "14, 15, 16, 17"],
        ["Level 3", "Task 3 — Scenario & What-If Analysis", "Bonus", "House", "Goal Seek, data tables, scenarios, Monte Carlo", "18_WhatIf_House"],
    ]
    for i, row in enumerate(rows, start=9):
        for j, val in enumerate(row):
            f = F["body_bold"] if j == 0 else F["cell_wrap"]
            if j == 2:
                f = F["green"] if val == "Complete" else (F["gold"] if val == "Bonus" else F["cell_center"])
            ws.write(i, j + 1, val, f)
        ws.set_row(i, 30)

    section(ws, 16, "What makes this portfolio stand out", 13)
    bullets = [
        "Cleaning is documented, not hidden: 191 messy sentiment labels are mapped to 3 polarity classes in a transparent lookup table.",
        "Every insight is traceable: the dashboard charts point to summary tables, which point to cleaned data rows.",
        "Real Excel PivotTables and PivotCharts are included, not just static screenshots.",
        "Statistics are interpreted in business language, not just reported as p-values.",
        "The what-if model turns a regression equation into a practical pricing / valuation tool.",
        "The report and LinkedIn dashboard are ready to share with the company.",
    ]
    for i, b in enumerate(bullets):
        ws.merge_range(17 + i, 1, 17 + i, 13, "•  " + b, F["body"])
        ws.set_row(17 + i, 18)

    section(ws, 24, "Deliverables in this package", 13)
    deliverables = [
        ("Codveda_Advanced_Excel_Data_Analysis.xlsx", "This workbook — cleaning, pivots, statistics and what-if model"),
        ("Codveda_Data_Analysis_Report.pdf", "Professional written report with methodology, results and recommendations"),
        ("Codveda_Data_Analysis_Report.docx", "Editable version of the report"),
        ("linkedin_dashboard.png", "Shareable visual summary for LinkedIn"),
        ("README.md / How_To_Recreate_This_Project.md", "Reproducibility and step-by-step Excel guide"),
        ("LinkedIn_Video_Script.md", "A 3-minute script for the required video"),
    ]
    for i, (name, desc) in enumerate(deliverables, start=25):
        ws.write(i, 1, name, F["body_bold"])
        ws.merge_range(i, 2, i, 13, desc, F["cell_wrap"])
        ws.set_row(i, 24)
    return ws


# ---------------------------------------------------------------------------
# 03 Data dictionary
# ---------------------------------------------------------------------------

def build_dictionary():
    ws = SHEETS["03_Data_Dictionary"]
    ws.set_tab_color(BLUE)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_column("A:A", 2)
    ws.set_column("B:B", 18)
    ws.set_column("C:C", 9)
    ws.set_column("D:D", 9)
    ws.set_column("E:F", 26)
    ws.set_column("G:M", 18)
    ws.set_column("N:N", 2)
    sheet_title(ws, "Data dictionary", "The four datasets, their targets, and the engineered fields used in the analysis", 13)
    section(ws, 3, "Dataset overview", 13)
    headers = ["Dataset", "Rows", "Columns", "Target / question", "Source file", "What it is used for"]
    for j, h in enumerate(headers):
        ws.write(4, j + 1, h, F["header_left"])
    rows = [
        ["Iris", 147, 8, "Species classification", "1) iris.csv", "Descriptive statistics, ANOVA, classification visuals"],
        ["House Prices", 506, 17, "MEDV — median home value", "4) house Prediction Data Set.csv", "Correlation, multiple regression, what-if scenario model"],
        ["Social Sentiment", 710, 21, "Polarity — Positive / Neutral / Negative", "3) Sentiment dataset.csv", "Cleaning, label mapping, pivot analysis, engagement statistics"],
        ["Customer Churn", 3333, 28, "Churn — 1 = churned, 0 = retained", "Churn Prdiction Data (80% + 20% files)", "Cleaning, pivot analysis, hypothesis tests, churn drivers"],
    ]
    for i, row in enumerate(rows, start=5):
        for j, val in enumerate(row):
            f = F["body_bold"] if j == 0 else F["cell_wrap"]
            if j in {1, 2}:
                f = F["int"]
            ws.write(i, j + 1, val, f)
        ws.set_row(i, 28)

    section(ws, 11, "Engineered fields (created during cleaning)", 13)
    eng_headers = ["Dataset", "New field", "Definition", "Why it matters"]
    for j, h in enumerate(eng_headers):
        ws.write(12, j + 1, h, F["header_left"])
    eng = [
        ["Churn", "total_minutes", "Day + evening + night + international minutes", "Overall usage intensity"],
        ["Churn", "total_calls", "Sum of all call counts", "Engagement breadth"],
        ["Churn", "total_charge", "Sum of all four charge columns", "Revenue at risk"],
        ["Churn", "avg_charge_per_minute", "total_charge ÷ total_minutes", "Price efficiency / plan fit"],
        ["Churn", "service_call_band", "0–1, 2–3, 4+ calls", "Non-linear support-risk signal"],
        ["Churn", "high_value_customer", "Top 25% by total_charge", "Prioritise retention spend"],
        ["Sentiment", "emotion", "Canonical title-case emotion from 191 raw labels", "Makes categories usable"],
        ["Sentiment", "polarity", "Positive / Neutral / Negative", "Target for sentiment analysis"],
        ["Sentiment", "sentiment_score", "+1 / 0 / −1", "Numeric correlation with engagement"],
        ["Sentiment", "engagement", "Retweets + likes", "Measures post reach"],
        ["Sentiment", "hashtag_count", "Number of # symbols", "Content-style driver"],
        ["House", "price_band", "Under 15k, 15k–25k, 25k–35k, 35k+", "Segment-level analysis"],
        ["House", "rooms_category", "5 or fewer, 6, 7+", "Simple business segmentation"],
        ["Iris", "petal_area / sepal_area", "Length × width", "More stable size measure"],
        ["Iris", "petal_ratio", "Petal length ÷ petal width", "Shape feature"],
    ]
    for i, row in enumerate(eng, start=13):
        for j, val in enumerate(row):
            f = F["body_bold"] if j == 0 else F["cell_wrap"]
            ws.write(i, j + 1, val, f)
        ws.set_row(i, 24)
    note(ws, 30, "All raw rows are preserved in data/raw. Cleaned rows are in data/cleaned and in the 05–09 data sheets. Cleaning decisions are logged in 04_Cleaning_Log.", 13)
    return ws


# ---------------------------------------------------------------------------
# 04 Cleaning log
# ---------------------------------------------------------------------------

def build_cleaning_log():
    ws = SHEETS["04_Cleaning_Log"]
    ws.set_tab_color(CORAL)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_column("A:A", 2)
    ws.set_column("B:B", 8)
    ws.set_column("C:C", 16)
    ws.set_column("D:D", 10)
    ws.set_column("E:F", 40)
    ws.set_column("G:G", 28)
    ws.set_column("H:H", 18)
    ws.set_column("I:N", 14)
    sheet_title(ws, "Data cleaning & preprocessing log", "Every issue found, the action taken, and the Excel technique used", 13)
    section(ws, 3, "Cleaning log", 13)
    headers = ["#", "Dataset", "Issue found", "Records", "Action taken", "Excel / Power Query technique"]
    for j, h in enumerate(headers):
        ws.write(4, j + 1, h, F["header_left"])
    log = METRICS["cleaning_log"]
    for i, item in enumerate(log, start=5):
        ws.write(i, 1, i - 4, F["cell_center"])
        ws.write(i, 2, item["dataset"], F["body_bold"])
        ws.write(i, 3, item["issue"], F["cell_wrap"])
        ws.write(i, 4, item["count"], F["int"])
        ws.write(i, 5, item["action"], F["cell_wrap"])
        ws.write(i, 6, item["excel_function"], F["cell_wrap"])
        ws.set_row(i, 32)

    section(ws, 21, "Before → after examples", 13)
    examples = [
        ("Sentiment label", "' Positive  '", "Positive", "TRIM + PROPER + XLOOKUP mapping table"),
        ("Sentiment label", "' Joy '", "Positive (emotion: Joy)", "TRIM + XLOOKUP to a 191-row lookup table"),
        ("Platform", "' Twitter  '", "Twitter", "TRIM + PROPER + Find & Replace"),
        ("Country", "' USA          '", "USA", "TRIM + PROPER + mapping for USA / UK"),
        ("Churn flag", "TRUE / FALSE", "1 / 0", "IF(churn=\"TRUE\",1,0) or VALUE / --"),
        ("House headers", "No header row", "14 named columns", "Text to Columns / Power Query"),
        ("Iris duplicates", "150 rows", "147 rows", "Remove Duplicates"),
        ("Sentiment duplicates", "732 rows", "710 rows", "Remove Duplicates on all meaningful columns"),
    ]
    ws.write(22, 1, "Field", F["header_left"])
    ws.write(22, 2, "Before", F["header_left"])
    ws.merge_range(22, 3, 22, 5, "After", F["header_left"])
    ws.merge_range(22, 6, 22, 7, "Technique", F["header_left"])
    for i, (field, before, after, tech) in enumerate(examples, start=23):
        ws.write(i, 1, field, F["body_bold"])
        ws.write(i, 2, before, F["cell_wrap"])
        ws.merge_range(i, 3, i, 5, after, F["cell_wrap"])
        ws.merge_range(i, 6, i, 7, tech, F["cell_wrap"])
        ws.set_row(i, 26)

    section(ws, 32, "Cleaning scorecard", 13)
    score = [
        ("Sentiment", "732 raw → 710 clean", "22 exact duplicates removed; 191 raw labels → 3 polarity classes"),
        ("Churn", "3,333 clean records", "Two source files appended; no exact duplicates; 7 engineered fields"),
        ("House", "506 clean records", "Headers added; 16 prices at the $50k ceiling flagged as censored"),
        ("Iris", "150 raw → 147 clean", "3 exact duplicates removed; 3 species retained"),
    ]
    for i, (ds, headline, detail) in enumerate(score, start=33):
        ws.write(i, 1, ds, F["body_bold"])
        ws.merge_range(i, 2, i, 4, headline, F["cell_center"])
        ws.merge_range(i, 5, i, 12, detail, F["cell_wrap"])
        ws.set_row(i, 24)
    note(ws, 39, "Reproducibility: the same cleaning steps are implemented in Python in scripts/01_clean_and_analyze.py. The cleaned CSVs are in data/cleaned.", 13)
    return ws


# ---------------------------------------------------------------------------
# 05 Sentiment data + 06 label map
# ---------------------------------------------------------------------------

def build_sentiment_data():
    ws = write_data_sheet("05_Sentiment_Data", "sentiment", CORAL, freeze_col=3)
    ws.set_header("&L&\"Aptos,Bold\"&10Codveda Data Analysis  |  Cleaned Sentiment Data&R&\"Aptos\"&9&A")
    return ws


def build_label_map():
    ws = SHEETS["06_Sentiment_Label_Map"]
    ws.set_tab_color(CORAL)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_column("A:A", 2)
    ws.set_column("B:B", 34)
    ws.set_column("C:C", 24)
    ws.set_column("D:D", 12)
    ws.set_column("E:E", 10)
    ws.set_column("F:N", 12)
    sheet_title(ws, "Sentiment label mapping", "191 messy raw labels → cleaned emotion → Positive / Neutral / Negative", 13)
    data = [["sentiment_raw", "emotion_clean", "polarity", "records"]]
    for r in LABEL_MAP:
        data.append([r["sentiment_raw"], r["emotion_clean"], r["polarity"], int(r["records"])])
    ws.add_table(3, 1, 3 + len(LABEL_MAP), 4, {
        "name": "tblSentimentLabelMap",
        "style": "Table Style Medium 2",
        "data": data[1:],
        "columns": [
            {"header": "Raw label", "format": TABLE_FMT["text"]},
            {"header": "Clean emotion", "format": TABLE_FMT["text"]},
            {"header": "Polarity", "format": TABLE_FMT["text"]},
            {"header": "Records", "format": TABLE_FMT["int"]},
        ],
    })
    ws.freeze_panes(4, 2)
    # Conditional formatting polarity
    ws.conditional_format(4, 3, 3 + len(LABEL_MAP), 3, {
        "type": "text", "criteria": "containing", "value": "Positive",
        "format": wb.add_format({"bg_color": "#D8F3E6", "font_color": GREEN, "bold": True}),
    })
    ws.conditional_format(4, 3, 3 + len(LABEL_MAP), 3, {
        "type": "text", "criteria": "containing", "value": "Negative",
        "format": wb.add_format({"bg_color": "#F8D7DA", "font_color": RED, "bold": True}),
    })
    ws.conditional_format(4, 3, 3 + len(LABEL_MAP), 3, {
        "type": "text", "criteria": "containing", "value": "Neutral",
        "format": wb.add_format({"bg_color": "#FFF3CD", "font_color": "#8A6D00", "bold": True}),
    })
    note(ws, 3 + len(LABEL_MAP) + 2, "Use this table as a lookup: =XLOOKUP(raw_label, '06_Sentiment_Label_Map'!$B$4:$B$194, '06_Sentiment_Label_Map'!$D$4:$D$194, \"Not found\").", 13)
    return ws


# ---------------------------------------------------------------------------
# 07-09 data sheets
# ---------------------------------------------------------------------------

def build_churn_data():
    return write_data_sheet("07_Churn_Data", "churn", TEAL, freeze_col=2)


def build_house_data():
    return write_data_sheet("08_House_Data", "house", BLUE, freeze_col=2)


def build_iris_data():
    return write_data_sheet("09_Iris_Data", "iris", GREEN, freeze_col=2)


# ---------------------------------------------------------------------------
# 10 Churn pivot dashboard (formula-driven summaries)
# ---------------------------------------------------------------------------

def build_churn_dashboard():
    ws = SHEETS["10_Churn_Pivot_Dashboard"]
    ws.set_tab_color(CORAL)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_column("A:A", 20)
    ws.set_column("B:D", 13)
    ws.set_column("E:E", 2)
    ws.set_column("F:F", 20)
    ws.set_column("G:J", 13)
    ws.set_column("K:K", 2)
    ws.set_column("L:R", 10)
    sheet_title(ws, "Churn dashboard", "Formula-driven summary tables that feed the Executive Dashboard", 17)
    total = METRICS["churn"]["rows"]
    churned = METRICS["churn"]["churned"]

    # International plan
    section(ws, 3, "Churn by international plan", 4)
    write_headers(ws, 5, 0, ["International plan", "Customers", "Churned", "Churn rate"])
    plan = METRICS["churn"]["by_international_plan"]
    for i, key in enumerate(["Yes", "No"], start=6):
        d = plan[key]
        ws.write(i, 0, key, F["body_bold"])
        wf(ws, i, 1, f"=COUNTIFS('07_Churn_Data'!$D$2:$D${total+1},$A{i+1})", d["n"], F["int"])
        wf(ws, i, 2, f"=COUNTIFS('07_Churn_Data'!$D$2:$D${total+1},$A{i+1},'07_Churn_Data'!$T$2:$T${total+1},1)", d["churned"], F["int"])
        wf(ws, i, 3, f"=IF(B{i+1}=0,0,C{i+1}/B{i+1})", d["churn_rate"], F["pct1"])
    ws.write(8, 0, "All customers", F["body_bold"])
    wf(ws, 8, 1, f"=COUNTA('07_Churn_Data'!$A$2:$A${total+1})", total, F["int"])
    wf(ws, 8, 2, f"=SUM('07_Churn_Data'!$T$2:$T${total+1})", churned, F["int"])
    wf(ws, 8, 3, "=IF(B9=0,0,C9/B9)", METRICS["churn"]["churn_rate"], F["pct1"])

    # Voice mail plan
    section(ws, 4, "", 4)
    ws.merge_range(4, 5, 4, 8, "Churn by voice mail plan", fmt(font_size=12, bold=True, font_color=TEAL))
    write_headers(ws, 5, 5, ["Voice mail plan", "Customers", "Churned", "Churn rate"])
    vmail = METRICS["churn"]["by_voice_mail_plan"]
    for i, key in enumerate(["No", "Yes"], start=6):
        d = vmail[key]
        ws.write(i, 5, key, F["body_bold"])
        wf(ws, i, 6, f"=COUNTIFS('07_Churn_Data'!$E$2:$E${total+1},$F{i+1})", d["n"], F["int"])
        wf(ws, i, 7, f"=COUNTIFS('07_Churn_Data'!$E$2:$E${total+1},$F{i+1},'07_Churn_Data'!$T$2:$T${total+1},1)", d["churned"], F["int"])
        wf(ws, i, 8, f"=IF(G{i+1}=0,0,H{i+1}/G{i+1})", d["churn_rate"], F["pct1"])
    ws.write(8, 5, "All customers", F["body_bold"])
    wf(ws, 8, 6, f"=COUNTA('07_Churn_Data'!$A$2:$A${total+1})", total, F["int"])
    wf(ws, 8, 7, f"=SUM('07_Churn_Data'!$T$2:$T${total+1})", churned, F["int"])
    wf(ws, 8, 8, "=IF(G9=0,0,H9/G9)", METRICS["churn"]["churn_rate"], F["pct1"])

    # Service calls
    section(ws, 11, "Churn by customer service calls", 4)
    write_headers(ws, 12, 0, ["Service call band", "Customers", "Churned", "Churn rate"])
    service = METRICS["churn"]["by_service_call_band"]
    for i, key in enumerate(["0-1", "2-3", "4+"], start=13):
        d = service[key]
        ws.write(i, 0, key, F["body_bold"])
        wf(ws, i, 1, f"=COUNTIFS('07_Churn_Data'!$AA$2:$AA${total+1},$A{i+1})", d["n"], F["int"])
        wf(ws, i, 2, f"=COUNTIFS('07_Churn_Data'!$AA$2:$AA${total+1},$A{i+1},'07_Churn_Data'!$T$2:$T${total+1},1)", d["churned"], F["int"])
        wf(ws, i, 3, f"=IF(B{i+1}=0,0,C{i+1}/B{i+1})", d["churn_rate"], F["pct1"])
    ws.write(16, 0, "All customers", F["body_bold"])
    wf(ws, 16, 1, f"=COUNTA('07_Churn_Data'!$A$2:$A${total+1})", total, F["int"])
    wf(ws, 16, 2, f"=SUM('07_Churn_Data'!$T$2:$T${total+1})", churned, F["int"])
    wf(ws, 16, 3, "=IF(B17=0,0,C17/B17)", METRICS["churn"]["churn_rate"], F["pct1"])

    # High value
    section(ws, 18, "Churn by customer value", 4)
    write_headers(ws, 19, 0, ["High-value customer", "Customers", "Churned", "Churn rate"])
    hv = METRICS["churn"]["high_value_churn"]
    for i, key in enumerate(["Yes", "No"], start=20):
        d = hv[key]
        ws.write(i, 0, key, F["body_bold"])
        wf(ws, i, 1, f"=COUNTIFS('07_Churn_Data'!$AB$2:$AB${total+1},$A{i+1})", d["n"], F["int"])
        wf(ws, i, 2, f"=COUNTIFS('07_Churn_Data'!$AB$2:$AB${total+1},$A{i+1},'07_Churn_Data'!$T$2:$T${total+1},1)", d["churned"], F["int"])
        wf(ws, i, 3, f"=IF(B{i+1}=0,0,C{i+1}/B{i+1})", d["churn_rate"], F["pct1"])
    ws.write(22, 0, "All customers", F["body_bold"])
    wf(ws, 22, 1, f"=COUNTA('07_Churn_Data'!$A$2:$A${total+1})", total, F["int"])
    wf(ws, 22, 2, f"=SUM('07_Churn_Data'!$T$2:$T${total+1})", churned, F["int"])
    wf(ws, 22, 3, "=IF(B23=0,0,C23/B23)", METRICS["churn"]["churn_rate"], F["pct1"])

    # Top states
    ws.merge_range(11, 5, 11, 9, "Highest churn states (≥40 customers)", fmt(font_size=12, bold=True, font_color=TEAL))
    write_headers(ws, 12, 5, ["State", "Customers", "Churned", "Churn rate", "Rank"])
    states = [(k, v) for k, v in METRICS["churn"]["by_state"].items() if v["n"] >= 40]
    states = sorted(states, key=lambda x: -x[1]["churn_rate"])[:12]
    for rank, (state, d) in enumerate(states, start=1):
        r = 12 + rank
        ws.write(r, 5, state, F["body_bold"])
        wf(ws, r, 6, f"=COUNTIFS('07_Churn_Data'!$A$2:$A${total+1},$F{r+1})", d["n"], F["int"])
        wf(ws, r, 7, f"=COUNTIFS('07_Churn_Data'!$A$2:$A${total+1},$F{r+1},'07_Churn_Data'!$T$2:$T${total+1},1)", d["churned"], F["int"])
        wf(ws, r, 8, f"=IF(G{r+1}=0,0,H{r+1}/G{r+1})", d["churn_rate"], F["pct1"])
        ws.write(r, 9, rank, F["cell_center"])

    # Drivers
    section(ws, 28, "What correlates with churn?", 9)
    write_headers(ws, 29, 5, ["Feature", "Correlation", "Absolute"])
    corr = METRICS["churn"]["corr_with_churn"]
    for i, (feature, val) in enumerate(list(corr.items())[:10], start=30):
        ws.write(i, 5, feature.replace("_", " ").title(), F["body"])
        wf(ws, i, 6, f"=CORREL('07_Churn_Data'!$X$2:$X${total+1},'07_Churn_Data'!$T$2:$T${total+1})" if feature == "total_charge" else str(round(val, 6)), val, F["num3"])
        wf(ws, i, 7, f"=ABS(G{i+1})", abs(val), F["num3"])

    # Charts
    chart1 = wb.add_chart({"type": "column"})
    chart1.add_series({
        "name": "Churn rate",
        "categories": "='10_Churn_Pivot_Dashboard'!$A$7:$A$8",
        "values": "='10_Churn_Pivot_Dashboard'!$D$7:$D$8",
        "fill": {"color": CORAL},
        "data_labels": {"value": True, "num_format": "0.0%", "font": {"size": 9, "color": NAVY}},
    })
    chart1.set_title({"name": "Churn rate by international plan", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart1.set_y_axis({"num_format": "0%", "min": 0, "max": 0.5, "major_gridlines": {"visible": True, "line": {"color": "#E4E9F0"}}})
    chart1.set_legend({"none": True})
    chart1.set_size({"width": 520, "height": 300})
    chart1.set_style(10)
    ws.insert_chart("L5", chart1, {"x_offset": 5, "y_offset": 5})

    chart2 = wb.add_chart({"type": "column"})
    chart2.add_series({
        "name": "Churn rate",
        "categories": "='10_Churn_Pivot_Dashboard'!$A$14:$A$16",
        "values": "='10_Churn_Pivot_Dashboard'!$D$14:$D$16",
        "fill": {"color": TEAL},
        "data_labels": {"value": True, "num_format": "0.0%", "font": {"size": 9, "color": NAVY}},
    })
    chart2.set_title({"name": "Churn rate by customer service calls", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart2.set_y_axis({"num_format": "0%", "min": 0, "max": 0.6, "major_gridlines": {"visible": True, "line": {"color": "#E4E9F0"}}})
    chart2.set_legend({"none": True})
    chart2.set_size({"width": 520, "height": 300})
    chart2.set_style(10)
    ws.insert_chart("L24", chart2, {"x_offset": 5, "y_offset": 5})

    chart3 = wb.add_chart({"type": "bar"})
    chart3.add_series({
        "name": "Churn rate",
        "categories": "='10_Churn_Pivot_Dashboard'!$F$14:$F$25",
        "values": "='10_Churn_Pivot_Dashboard'!$I$14:$I$25",
        "fill": {"color": CORAL},
        "data_labels": {"value": True, "num_format": "0.0%", "font": {"size": 8, "color": NAVY}},
    })
    chart3.set_title({"name": "Highest churn states", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart3.set_x_axis({"num_format": "0%", "min": 0, "max": 0.3, "major_gridlines": {"visible": True, "line": {"color": "#E4E9F0"}}})
    chart3.set_legend({"none": True})
    chart3.set_size({"width": 520, "height": 340})
    chart3.set_style(10)
    ws.insert_chart("L43", chart3, {"x_offset": 5, "y_offset": 5})

    chart4 = wb.add_chart({"type": "bar"})
    chart4.add_series({
        "name": "Correlation with churn",
        "categories": "='10_Churn_Pivot_Dashboard'!$F$31:$F$40",
        "values": "='10_Churn_Pivot_Dashboard'!$G$31:$G$40",
        "fill": {"color": TEAL},
        "data_labels": {"value": True, "num_format": "0.00", "font": {"size": 8, "color": NAVY}},
    })
    chart4.set_title({"name": "Correlation of usage metrics with churn", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart4.set_x_axis({"num_format": "0.00", "major_gridlines": {"visible": True, "line": {"color": "#E4E9F0"}}})
    chart4.set_legend({"none": True})
    chart4.set_size({"width": 520, "height": 340})
    chart4.set_style(10)
    ws.insert_chart("L62", chart4, {"x_offset": 5, "y_offset": 5})

    note(ws, 27, "The tables above use COUNTIFS / AVERAGEIFS so they update automatically when the cleaned data changes. Real Excel PivotTables are on 11_Churn_PivotTables.", 9)
    ws.set_landscape()
    ws.set_paper(9)
    return ws


# ---------------------------------------------------------------------------
# 11 Churn PivotTables placeholder (filled by COM)
# ---------------------------------------------------------------------------

def build_churn_pivots():
    ws = SHEETS["11_Churn_PivotTables"]
    ws.set_tab_color(CORAL)
    ws.hide_gridlines(2)
    ws.set_zoom(85)
    ws.set_column("A:J", 14)
    ws.set_column("K:L", 3)
    ws.set_column("M:S", 12)
    sheet_title(ws, "Churn PivotTables & PivotCharts", "Real Excel PivotTables — refresh with Data → Refresh All", 18)
    ws.merge_range(2, 0, 2, 18, "This sheet is populated with live Excel PivotTables by scripts/04_add_pivots.py. "
                   "Use the slicers/filters or Data → Refresh All to update after changing the cleaned data.", F["callout_teal"])
    ws.set_row(2, 30)
    ws.set_landscape()
    ws.set_paper(9)
    return ws


# ---------------------------------------------------------------------------
# 12 Sentiment pivot dashboard
# ---------------------------------------------------------------------------

def build_sentiment_dashboard():
    ws = SHEETS["12_Sentiment_Pivot_Dashboard"]
    ws.set_tab_color(GREEN)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_column("A:A", 18)
    ws.set_column("B:G", 12)
    ws.set_column("H:H", 2)
    ws.set_column("I:P", 10)
    sheet_title(ws, "Sentiment dashboard", "Formula-driven summary tables that feed the Executive Dashboard", 15)
    s = METRICS["sentiment"]
    n = s["rows_clean"]
    total_eng = sum(int(r["engagement"]) for r in SENTIMENT)
    avg_eng = total_eng / n

    # Polarity
    section(ws, 3, "Sentiment distribution", 5)
    write_headers(ws, 5, 0, ["Polarity", "Posts", "Share", "Avg engagement", "Avg likes"])
    order = ["Positive", "Neutral", "Negative"]
    for i, pol in enumerate(order, start=6):
        count = s["polarity_counts"][pol]
        ws.write(i, 0, pol, F["body_bold"])
        wf(ws, i, 1, f"=COUNTIF('05_Sentiment_Data'!$D$2:$D${n+1},$A{i+1})", count, F["int"])
        wf(ws, i, 2, f"=IF($B$10=0,0,B{i+1}/$B$10)", count / n, F["pct1"])
        wf(ws, i, 3, f"=AVERAGEIF('05_Sentiment_Data'!$D$2:$D${n+1},$A{i+1},'05_Sentiment_Data'!$S$2:$S${n+1})", s["avg_engagement"][pol], F["num1"])
        wf(ws, i, 4, f"=AVERAGEIF('05_Sentiment_Data'!$D$2:$D${n+1},$A{i+1},'05_Sentiment_Data'!$R$2:$R${n+1})", s["avg_likes"][pol], F["num1"])
    ws.write(9, 0, "All posts", F["body_bold"])
    wf(ws, 9, 1, f"=COUNTA('05_Sentiment_Data'!$D$2:$D${n+1})", n, F["int"])
    wf(ws, 9, 2, "=IF(B10=0,0,B10/B10)", 1.0, F["pct1"])
    wf(ws, 9, 3, f"=AVERAGE('05_Sentiment_Data'!$S$2:$S${n+1})", avg_eng, F["num1"])
    wf(ws, 9, 4, f"=AVERAGE('05_Sentiment_Data'!$R$2:$R${n+1})", sum(int(r["likes"]) for r in SENTIMENT)/n, F["num1"])

    # Platform
    section(ws, 11, "Sentiment by platform", 6)
    write_headers(ws, 12, 0, ["Platform", "Positive", "Neutral", "Negative", "Total", "Positive share"])
    platforms = ["Facebook", "Instagram", "Twitter"]
    for i, p in enumerate(platforms, start=13):
        d = s["by_platform"][p]
        total_p = sum(d.values())
        ws.write(i, 0, p, F["body_bold"])
        for j, pol in enumerate(order[:3]):
            wf(ws, i, 1 + j, f"=COUNTIFS('05_Sentiment_Data'!$M$2:$M${n+1},$A{i+1},'05_Sentiment_Data'!$D$2:$D${n+1},\"{pol}\")", d.get(pol, 0), F["int"])
        wf(ws, i, 4, f"=SUM(B{i+1}:D{i+1})", total_p, F["int"])
        wf(ws, i, 5, f"=IF(E{i+1}=0,0,B{i+1}/E{i+1})", d.get("Positive", 0)/total_p, F["pct1"])
    ws.write(16, 0, "All platforms", F["body_bold"])
    for j in range(1, 5):
        wf(ws, 16, j, f"=SUM({chr(64+j)}13:{chr(64+j)}15)", sum(s["by_platform"][p].get(order[j-1], 0) for p in platforms) if j <= 3 else n, F["int"])
    wf(ws, 16, 5, "=IF(E17=0,0,B17/E17)", s["polarity_counts"]["Positive"]/n, F["pct1"])

    # Countries
    section(ws, 18, "Sentiment by country (highest volume, ≥20 posts)", 7)
    write_headers(ws, 19, 0, ["Country", "Posts", "Positive", "Neutral", "Negative", "Positive share", "Negative share"])
    country_rows = []
    for country, d in s["by_country_top"].items():
        cnt = sum(d.values())
        if cnt >= 20:
            country_rows.append((country, cnt, d))
    country_rows = sorted(country_rows, key=lambda x: -x[1])[:8]
    for i, (country, cnt, d) in enumerate(country_rows, start=20):
        ws.write(i, 0, country, F["body_bold"])
        wf(ws, i, 1, f"=COUNTIF('05_Sentiment_Data'!$N$2:$N${n+1},$A{i+1})", cnt, F["int"])
        for j, pol in enumerate(order[:3]):
            wf(ws, i, 2 + j, f"=COUNTIFS('05_Sentiment_Data'!$N$2:$N${n+1},$A{i+1},'05_Sentiment_Data'!$D$2:$D${n+1},\"{pol}\")", d.get(pol, 0), F["int"])
        wf(ws, i, 5, f"=IF(B{i+1}=0,0,C{i+1}/B{i+1})", d.get("Positive", 0)/cnt, F["pct1"])
        wf(ws, i, 6, f"=IF(B{i+1}=0,0,E{i+1}/B{i+1})", d.get("Negative", 0)/cnt, F["pct1"])

    # Year
    section(ws, 29, "Sentiment over time", 5)
    write_headers(ws, 30, 0, ["Year", "Positive", "Neutral", "Negative", "Total", "Positive share"])
    years = sorted(s["by_year"].keys(), key=lambda x: int(x))
    for i, year in enumerate(years, start=31):
        d = s["by_year"][year]
        cnt = sum(d.values())
        ws.write(i, 0, int(year), F["body_bold"])
        for j, pol in enumerate(order[:3]):
            wf(ws, i, 1 + j, f"=COUNTIFS('05_Sentiment_Data'!$H$2:$H${n+1},$A{i+1},'05_Sentiment_Data'!$D$2:$D${n+1},\"{pol}\")", d.get(pol, 0), F["int"])
        wf(ws, i, 4, f"=SUM(B{i+1}:D{i+1})", cnt, F["int"])
        wf(ws, i, 5, f"=IF(E{i+1}=0,0,B{i+1}/E{i+1})", d.get("Positive", 0)/cnt, F["pct1"])

    # Charts
    chart1 = wb.add_chart({"type": "doughnut"})
    chart1.add_series({
        "name": "Sentiment mix",
        "categories": "='12_Sentiment_Pivot_Dashboard'!$A$7:$A$9",
        "values": "='12_Sentiment_Pivot_Dashboard'!$B$7:$B$9",
        "points": [{"fill": {"color": GREEN}}, {"fill": {"color": GOLD}}, {"fill": {"color": RED}}],
        "data_labels": {"percentage": True, "num_format": "0.0%", "font": {"size": 9, "color": WHITE, "bold": True}},
    })
    chart1.set_title({"name": "Sentiment mix", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart1.set_legend({"position": "bottom", "font": {"size": 8}})
    chart1.set_size({"width": 520, "height": 300})
    chart1.set_style(10)
    ws.insert_chart("I5", chart1, {"x_offset": 5, "y_offset": 5})

    chart2 = wb.add_chart({"type": "bar", "subtype": "stacked"})
    for pol, color in [("Positive", GREEN), ("Neutral", GOLD), ("Negative", RED)]:
        chart2.add_series({
            "name": pol,
            "categories": "='12_Sentiment_Pivot_Dashboard'!$A$14:$A$16",
            "values": f"='12_Sentiment_Pivot_Dashboard'!${chr(66 + order.index(pol))}$14:${chr(66 + order.index(pol))}$16",
            "fill": {"color": color},
        })
    chart2.set_title({"name": "Sentiment mix by platform", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart2.set_x_axis({"major_gridlines": {"visible": True, "line": {"color": "#E4E9F0"}}})
    chart2.set_legend({"position": "bottom", "font": {"size": 8}})
    chart2.set_size({"width": 520, "height": 300})
    chart2.set_style(10)
    ws.insert_chart("I24", chart2, {"x_offset": 5, "y_offset": 5})

    chart3 = wb.add_chart({"type": "column"})
    chart3.add_series({
        "name": "Avg engagement",
        "categories": "='12_Sentiment_Pivot_Dashboard'!$A$7:$A$9",
        "values": "='12_Sentiment_Pivot_Dashboard'!$D$7:$D$9",
        "fill": {"color": TEAL},
        "data_labels": {"value": True, "num_format": "0", "font": {"size": 9, "color": NAVY}},
    })
    chart3.set_title({"name": "Average engagement by sentiment", "name_font": {"size": 11, "bold": True, "color": NAVY}})
    chart3.set_y_axis({"major_gridlines": {"visible": True, "line": {"color": "#E4E9F0"}}})
    chart3.set_legend({"none": True})
    chart3.set_size({"width": 520, "height": 300})
    chart3.set_style(10)
    ws.insert_chart("I43", chart3, {"x_offset": 5, "y_offset": 5})

    insert_image_fit(ws, 61, 8, CHARTS / "sentiment_top_countries.png", target_width=600)
    note(ws, 10, "The tables use COUNTIF / COUNTIFS / AVERAGEIF so they update with the cleaned data. Real PivotTables are on 13_Sentiment_PivotTables.", 7)
    ws.set_landscape()
    ws.set_paper(9)
    return ws


# ---------------------------------------------------------------------------
# 13 Sentiment PivotTables placeholder (filled by COM)
# ---------------------------------------------------------------------------

def build_sentiment_pivots():
    ws = SHEETS["13_Sentiment_PivotTables"]
    ws.set_tab_color(GREEN)
    ws.hide_gridlines(2)
    ws.set_zoom(85)
    ws.set_column("A:J", 14)
    ws.set_column("K:L", 3)
    ws.set_column("M:S", 12)
    sheet_title(ws, "Sentiment PivotTables & PivotCharts", "Real Excel PivotTables — refresh with Data → Refresh All", 18)
    ws.merge_range(2, 0, 2, 18, "This sheet is populated with live Excel PivotTables by scripts/04_add_pivots.py. "
                   "Use the filters or Data → Refresh All to update after changing the cleaned data.", F["callout_teal"])
    ws.set_row(2, 30)
    ws.set_landscape()
    ws.set_paper(9)
    return ws


# ---------------------------------------------------------------------------
# 14 Statistics - Iris
# ---------------------------------------------------------------------------

def build_stats_iris():
    ws = SHEETS["14_Stats_Iris"]
    ws.set_tab_color(GREEN)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_column("A:A", 22)
    ws.set_column("B:J", 11)
    ws.set_column("K:K", 2)
    ws.set_column("L:R", 10)
    sheet_title(ws, "Iris — statistical analysis", "Descriptive statistics, one-way ANOVA and pairwise comparisons", 17)
    ir = METRICS["iris"]
    species = ["Setosa", "Versicolor", "Virginica"]

    # KPI row
    cards = [
        (f"{ir['rows']}", "Clean records", TEAL),
        ("3", "Species", GOLD),
        (f"{ir['anova_petal_length']['f']:,.0f}", "ANOVA F", CORAL),
        ("<0.001", "ANOVA p-value", GREEN),
        (f"{ir['anova_petal_length']['eta_squared']:.3f}", "Effect size η²", BLUE),
    ]
    starts = [0, 3, 6, 9, 12]
    for (value, label, color), col in zip(cards, starts):
        val_fmt = fmt(font_name="Aptos Display", font_size=20, bold=True, font_color=color, bg_color=NAVY_2, align="center")
        lab_fmt = fmt(font_size=8, font_color="#D8E2F0", bg_color=NAVY_2, align="center")
        write_kpi(ws, 3, col, value, label, val_fmt, lab_fmt, width_cols=3)

    section(ws, 6, "Petal length by species", 9)
    write_headers(ws, 7, 0, ["Species", "N", "Mean", "Median", "SD", "Min", "Q1", "Q3", "Max", "IQR"])
    for i, s in enumerate(species, start=8):
        d = ir["descriptive_by_species"][s]["petal_length"]
        ws.write(i, 0, s, F["body_bold"])
        for j, key in enumerate(["n", "mean", "median", "sd", "min", "q1", "q3", "max", "iqr"]):
            f = F["int"] if key == "n" else F["num"]
            ws.write(i, 1 + j, d[key], f)

    section(ws, 12, "Overall descriptive statistics", 9)
    write_headers(ws, 13, 0, ["Feature", "N", "Mean", "Median", "SD", "Min", "Q1", "Q3", "Max", "IQR"])
    for i, feat in enumerate(["sepal_length", "sepal_width", "petal_length", "petal_width"], start=14):
        d = ir["overall_descriptive"][feat]
        ws.write(i, 0, feat.replace("_", " ").title(), F["body_bold"])
        for j, key in enumerate(["n", "mean", "median", "sd", "min", "q1", "q3", "max", "iqr"]):
            f = F["int"] if key == "n" else F["num"]
            ws.write(i, 1 + j, d[key], f)

    # ANOVA SS
    groups = [[float(r["petal_length"]) for r in IRIS if r["species"] == s] for s in species]
    grand = sum(sum(g) for g in groups) / sum(len(g) for g in groups)
    ss_between = sum(len(g) * (sum(g) / len(g) - grand) ** 2 for g in groups)
    ss_within = sum(sum((x - sum(g) / len(g)) ** 2 for x in g) for g in groups)
    ss_total = ss_between + ss_within
    df_b, df_w = 2, ir["rows"] - 3
    ms_b, ms_w = ss_between / df_b, ss_within / df_w
    f_val = ms_b / ms_w
    section(ws, 19, "One-way ANOVA — petal length by species", 9)
    write_headers(ws, 20, 0, ["Source", "Sum of squares", "df", "Mean square", "F", "p-value", "Effect size"])
    ws.write(21, 0, "Between groups", F["body_bold"])
    ws.write(21, 1, ss_between, F["num"])
    ws.write(21, 2, df_b, F["int"])
    ws.write(21, 3, ms_b, F["num"])
    wf(ws, 21, 4, "=D22/D23", f_val, F["num"])
    wf(ws, 21, 5, "=_xlfn.F.DIST.RT(E22,C22,C23)", ir["anova_petal_length"]["p"], F["num3"])
    ws.write(21, 6, ir["anova_petal_length"]["eta_squared"], F["num3"])
    ws.write(22, 0, "Within groups", F["body_bold"])
    ws.write(22, 1, ss_within, F["num"])
    ws.write(22, 2, df_w, F["int"])
    ws.write(22, 3, ms_w, F["num"])
    ws.write(23, 0, "Total", F["body_bold"])
    ws.write(23, 1, ss_total, F["num"])
    ws.write(23, 2, df_b + df_w, F["int"])

    section(ws, 25, "Pairwise t-tests (Bonferroni-corrected)", 9)
    write_headers(ws, 26, 0, ["Group A", "Group B", "t-statistic", "p-value", "Bonferroni p", "Significant?"])
    for i, row in enumerate(ir["pairwise_petal_length"], start=27):
        ws.write(i, 0, row["group_a"], F["body"])
        ws.write(i, 1, row["group_b"], F["body"])
        ws.write(i, 2, row["t"], F["num"])
        ws.write(i, 3, row["p"], F["num3"])
        ws.write(i, 4, row["p_bonferroni"], F["num3"])
        ws.write(i, 5, "Yes" if row["p_bonferroni"] < 0.05 else "No", F["green"] if row["p_bonferroni"] < 0.05 else F["cell_center"])

    section(ws, 31, "Correlation matrix", 9)
    cols = ["sepal_length", "sepal_width", "petal_length", "petal_width"]
    labels = ["Sepal length", "Sepal width", "Petal length", "Petal width"]
    ws.write(32, 0, "", F["header_left"])
    for j, lab in enumerate(labels):
        ws.write(32, 1 + j, lab, F["header"])
    for i, a in enumerate(cols, start=33):
        ws.write(i, 0, labels[cols.index(a)], F["body_bold"])
        for j, b in enumerate(cols):
            ws.write(i, 1 + j, ir["corr_table"][a][b], F["num"])
    ws.conditional_format(33, 1, 36, 4, {
        "type": "3_color_scale", "min_color": RED, "mid_color": WHITE, "max_color": GREEN,
    })

    insert_image_fit(ws, 5, 11, CHARTS / "iris_boxplot.png", target_width=580)
    insert_image_fit(ws, 24, 11, CHARTS / "iris_scatter.png", target_width=580)

    ws.merge_range(38, 0, 42, 9,
        "Interpretation: petal length is almost perfectly separated by species (F = 1,132, p < 0.001, η² = 0.94). "
        "All three pairwise comparisons remain significant after Bonferroni correction. Petal measurements are therefore "
        "far more useful than sepal measurements for identifying the species.", F["callout_teal"])
    ws.set_landscape()
    ws.set_paper(9)
    return ws


# ---------------------------------------------------------------------------
# 15 Statistics - House
# ---------------------------------------------------------------------------

def build_stats_house():
    ws = SHEETS["15_Stats_House"]
    ws.set_tab_color(BLUE)
    ws.hide_gridlines(2)
    ws.set_zoom(85)
    ws.set_column("A:A", 20)
    ws.set_column("B:O", 8.5)
    ws.set_column("P:P", 2)
    sheet_title(ws, "House prices — statistical analysis", "Descriptive statistics, correlation matrix and multiple regression", 15)
    h = METRICS["house"]
    reg = h["regression"]

    cards = [
        (f"{h['rows']}", "Neighbourhoods", TEAL),
        (f"{reg['r2']:.3f}", "R²", GREEN),
        (f"{reg['adj_r2']:.3f}", "Adjusted R²", GOLD),
        (f"{reg['rse']:.2f}", "Residual SE (k)", CORAL),
        (f"{reg['f']:,.0f}", "F-statistic", BLUE),
    ]
    starts = [0, 3, 6, 9, 12]
    for (value, label, color), col in zip(cards, starts):
        val_fmt = fmt(font_name="Aptos Display", font_size=20, bold=True, font_color=color, bg_color=NAVY_2, align="center")
        lab_fmt = fmt(font_size=8, font_color="#D8E2F0", bg_color=NAVY_2, align="center")
        write_kpi(ws, 3, col, value, label, val_fmt, lab_fmt, width_cols=3)

    section(ws, 6, "Descriptive statistics", 8)
    write_headers(ws, 7, 0, ["Variable", "Mean", "Median", "SD", "Min", "Q1", "Q3", "Max"])
    features = ["crim", "zn", "indus", "chas", "nox", "rm", "age", "dis", "rad", "tax", "ptratio", "b", "lstat", "medv"]
    for i, feat in enumerate(features, start=8):
        d = h["descriptive"][feat]
        ws.write(i, 0, feat.upper(), F["body_bold"])
        for j, key in enumerate(["mean", "median", "sd", "min", "q1", "q3", "max"]):
            ws.write(i, 1 + j, d[key], F["num"])

    section(ws, 23, "Correlation matrix", 15)
    ws.write(24, 0, "", F["header_left"])
    for j, feat in enumerate(features):
        ws.write(24, 1 + j, feat.upper(), F["header"])
    for i, a in enumerate(features, start=25):
        ws.write(i, 0, a.upper(), F["body_bold"])
        for j, b in enumerate(features):
            ws.write(i, 1 + j, h["corr_table"][a][b], F["num"])
    ws.conditional_format(25, 1, 38, 14, {
        "type": "3_color_scale", "min_color": RED, "mid_color": WHITE, "max_color": GREEN,
    })

    section(ws, 40, "Multiple regression: MEDV ~ RM + LSTAT + PTRATIO", 8)
    write_headers(ws, 41, 0, ["Term", "Coefficient", "Std error", "t-statistic", "p-value", "95% CI low", "95% CI high", "VIF"])
    vif = {v["term"]: v["vif"] for v in reg["vif"]}
    for i, coef in enumerate(reg["coefficients"], start=42):
        ws.write(i, 0, coef["term"].capitalize(), F["body_bold"])
        ws.write(i, 1, coef["coef"], F["num"])
        ws.write(i, 2, coef["se"], F["num"])
        ws.write(i, 3, coef["t"], F["num"])
        ws.write(i, 4, coef["p"], F["num3"])
        ws.write(i, 5, coef["ci_low"], F["num"])
        ws.write(i, 6, coef["ci_high"], F["num"])
        ws.write(i, 7, vif.get(coef["term"], "—"), F["num"] if coef["term"] in vif else F["cell_center"])

    section(ws, 47, "Model fit", 8)
    fit_items = [
        ("R²", reg["r2"], "0.000"),
        ("Adjusted R²", reg["adj_r2"], "0.000"),
        ("Residual standard error", reg["rse"], "0.00"),
        ("F-statistic", reg["f"], "0.00"),
        ("F p-value", reg["f_p"], "0.000"),
        ("Durbin-Watson", reg["durbin_watson"], "0.000"),
        ("Observations", reg["n"], "0"),
    ]
    for i, (label, value, fmt_str) in enumerate(fit_items, start=48):
        ws.write(i, 0, label, F["body_bold"])
        ws.write(i, 1, value, F["num"])

    insert_image_fit(ws, 55, 0, CHARTS / "house_actual_vs_predicted.png", target_width=520)
    insert_image_fit(ws, 55, 8, CHARTS / "house_residuals.png", target_width=620)

    ws.merge_range(77, 0, 82, 15,
        "Interpretation: the model explains 67.9% of the variation in median home value. Holding other factors constant, "
        "one extra room adds about $4,515, a one-point increase in LSTAT (share of low-income residents) reduces value by "
        "about $572, and a one-point increase in PTRATIO reduces value by about $931. All three predictors are significant "
        "at the 1% level and VIF values are below 2, so multicollinearity is not a concern.", F["callout_teal"])
    ws.set_landscape()
    ws.set_paper(9)
    return ws


# ---------------------------------------------------------------------------
# 16 Statistics - Churn
# ---------------------------------------------------------------------------

def build_stats_churn():
    ws = SHEETS["16_Stats_Churn"]
    ws.set_tab_color(CORAL)
    ws.hide_gridlines(2)
    ws.set_zoom(85)
    ws.set_column("A:A", 22)
    ws.set_column("B:H", 13)
    ws.set_column("I:I", 2)
    ws.set_column("J:P", 10)
    sheet_title(ws, "Customer churn — statistical analysis", "Segment analysis, hypothesis tests and churn drivers", 15)
    c = METRICS["churn"]

    cards = [
        (f"{c['churn_rate']*100:.2f}%", "Churn rate", CORAL),
        (f"{c['churned']:,}", "Churned customers", RED),
        (f"{c['retained']:,}", "Retained", GREEN),
        (f"{c['rows']:,}", "Total customers", TEAL),
        (f"{c['churn_ci'][0]*100:.1f}–{c['churn_ci'][1]*100:.1f}%", "95% CI", GOLD),
    ]
    starts = [0, 3, 6, 9, 12]
    for (value, label, color), col in zip(cards, starts):
        val_fmt = fmt(font_name="Aptos Display", font_size=19, bold=True, font_color=color, bg_color=NAVY_2, align="center")
        lab_fmt = fmt(font_size=8, font_color="#D8E2F0", bg_color=NAVY_2, align="center")
        write_kpi(ws, 3, col, value, label, val_fmt, lab_fmt, width_cols=3)

    section(ws, 6, "Churn by segment", 7)
    write_headers(ws, 7, 0, ["Segment", "Group", "Customers", "Churned", "Churn rate", "Lift vs overall", "Risk"])
    row = 8
    def add_segment(label, group, d):
        nonlocal row
        ws.write(row, 0, label, F["body_bold"])
        ws.write(row, 1, group, F["body"])
        ws.write(row, 2, d["n"], F["int"])
        ws.write(row, 3, d["churned"], F["int"])
        ws.write(row, 4, d["churn_rate"], F["pct1"])
        ws.write(row, 5, d["churn_rate"] / c["churn_rate"] - 1, F["pct1"])
        ws.write(row, 6, "High" if d["churn_rate"] > c["churn_rate"] * 1.5 else ("Low" if d["churn_rate"] < c["churn_rate"] * 0.75 else "Medium"),
                 F["red"] if d["churn_rate"] > c["churn_rate"] * 1.5 else (F["green"] if d["churn_rate"] < c["churn_rate"] * 0.75 else F["gold"]))
        row += 1
    for key in ["Yes", "No"]:
        add_segment("International plan", key, c["by_international_plan"][key])
    for key in ["Yes", "No"]:
        add_segment("Voice mail plan", key, c["by_voice_mail_plan"][key])
    for key in ["0-1", "2-3", "4+"]:
        add_segment("Service calls", key, c["by_service_call_band"][key])
    for key in ["Yes", "No"]:
        add_segment("High-value customer", key, c["high_value_churn"][key])

    section(ws, 19, "Hypothesis tests", 7)
    write_headers(ws, 20, 0, ["Test", "Statistic", "p-value", "Decision", "Interpretation"])
    tests = [
        ("Chi-square: churn vs international plan", c["chi_intl"]["chi2"], c["chi_intl"]["p"], "Reject H0", "Churn depends on the international plan"),
        ("Chi-square: churn vs voice mail plan", c["chi_vmail"]["chi2"], c["chi_vmail"]["p"], "Reject H0", "Churn depends on the voice mail plan"),
        ("Chi-square: churn vs service-call band", c["chi_service"]["chi2"], c["chi_service"]["p"], "Reject H0", "Churn depends on support-contact frequency"),
        ("Welch t-test: day minutes", c["ttest_day_minutes"]["t"], c["ttest_day_minutes"]["p"], "Reject H0", "Churners use more day minutes"),
        ("Welch t-test: service calls", c["ttest_service_calls"]["t"], c["ttest_service_calls"]["p"], "Reject H0", "Churners call support more often"),
        ("Welch t-test: international charge", c["ttest_intl_charge"]["t"], c["ttest_intl_charge"]["p"], "Reject H0", "Churners spend slightly more internationally"),
    ]
    for i, (name, stat, p, decision, interp) in enumerate(tests, start=21):
        ws.write(i, 0, name, F["body"])
        ws.write(i, 1, stat, F["num"])
        ws.write(i, 2, p, F["num3"])
        ws.write(i, 3, decision, F["green"])
        ws.merge_range(i, 4, i, 7, interp, F["cell_wrap"])
        ws.set_row(i, 24)

    section(ws, 28, "Churn drivers — correlation with churn", 7)
    write_headers(ws, 29, 0, ["Feature", "Correlation", "Direction", "Business meaning"])
    meanings = {
        "total_charge": "Higher bills are associated with churn",
        "customer_service_calls": "More support contacts signal dissatisfaction",
        "total_day_minutes": "Heavy day usage is a risk marker",
        "total_day_charge": "Higher day charges accompany churn",
        "total_minutes": "Overall usage intensity",
        "avg_charge_per_minute": "Plan price efficiency",
        "total_eve_minutes": "Evening usage",
        "number_vmail_messages": "Voice-mail adoption is protective",
        "total_intl_charge": "International spend",
        "total_intl_minutes": "International usage",
        "total_intl_calls": "International call frequency",
        "total_night_minutes": "Night usage",
        "total_day_calls": "Day call frequency",
        "account_length": "Tenure has almost no linear relationship",
    }
    for i, (feature, val) in enumerate(list(c["corr_with_churn"].items())[:12], start=30):
        ws.write(i, 0, feature.replace("_", " ").title(), F["body_bold"])
        ws.write(i, 1, val, F["num3"])
        ws.write(i, 2, "Positive" if val > 0 else "Negative", F["red"] if val > 0 else F["green"])
        ws.merge_range(i, 3, i, 7, meanings.get(feature, ""), F["cell_wrap"])

    section(ws, 43, "Highest churn states (≥40 customers)", 7)
    write_headers(ws, 44, 0, ["State", "Customers", "Churned", "Churn rate", "Lift vs overall"])
    states = [(k, v) for k, v in c["by_state"].items() if v["n"] >= 40]
    states = sorted(states, key=lambda x: -x[1]["churn_rate"])[:10]
    for i, (state, d) in enumerate(states, start=45):
        ws.write(i, 0, state, F["body_bold"])
        ws.write(i, 1, d["n"], F["int"])
        ws.write(i, 2, d["churned"], F["int"])
        ws.write(i, 3, d["churn_rate"], F["pct1"])
        ws.write(i, 4, d["churn_rate"] / c["churn_rate"] - 1, F["pct1"])

    insert_image_fit(ws, 6, 9, CHARTS / "churn_rate_by_plan.png", target_width=560)
    insert_image_fit(ws, 22, 9, CHARTS / "churn_service_calls.png", target_width=520)
    insert_image_fit(ws, 38, 9, CHARTS / "churn_drivers.png", target_width=560)

    ws.merge_range(57, 0, 62, 15,
        "Interpretation: churn is not random. International-plan customers churn at 42.4% (3.7× the rate of other customers), "
        "and customers who call support 4+ times churn at 51.7%. High-value customers also churn at 29.3%. These three signals "
        "can be combined into a simple retention watch-list: international plan + 4+ support calls + high bill.", F["callout_teal"])
    ws.set_landscape()
    ws.set_paper(9)
    return ws


# ---------------------------------------------------------------------------
# 17 Statistics - Sentiment
# ---------------------------------------------------------------------------

def build_stats_sentiment():
    ws = SHEETS["17_Stats_Sentiment"]
    ws.set_tab_color(GREEN)
    ws.hide_gridlines(2)
    ws.set_zoom(85)
    ws.set_column("A:A", 22)
    ws.set_column("B:H", 13)
    ws.set_column("I:I", 2)
    ws.set_column("J:P", 10)
    sheet_title(ws, "Social sentiment — statistical analysis", "Polarity distribution, platform differences and engagement drivers", 15)
    s = METRICS["sentiment"]
    n = s["rows_clean"]
    order = ["Positive", "Neutral", "Negative"]
    total_eng = sum(int(r["engagement"]) for r in SENTIMENT)

    cards = [
        (f"{n:,}", "Clean posts", TEAL),
        (f"{s['polarity_counts']['Positive']/n*100:.1f}%", "Positive", GREEN),
        (f"{s['polarity_counts']['Neutral']/n*100:.1f}%", "Neutral", GOLD),
        (f"{s['polarity_counts']['Negative']/n*100:.1f}%", "Negative", RED),
        (f"{total_eng/n:,.0f}", "Avg engagement", BLUE),
    ]
    starts = [0, 3, 6, 9, 12]
    for (value, label, color), col in zip(cards, starts):
        val_fmt = fmt(font_name="Aptos Display", font_size=20, bold=True, font_color=color, bg_color=NAVY_2, align="center")
        lab_fmt = fmt(font_size=8, font_color="#D8E2F0", bg_color=NAVY_2, align="center")
        write_kpi(ws, 3, col, value, label, val_fmt, lab_fmt, width_cols=3)

    section(ws, 6, "Polarity summary", 7)
    write_headers(ws, 7, 0, ["Polarity", "Posts", "Share", "Avg engagement", "Avg likes", "Total engagement"])
    for i, pol in enumerate(order, start=8):
        cnt = s["polarity_counts"][pol]
        ws.write(i, 0, pol, F["body_bold"])
        ws.write(i, 1, cnt, F["int"])
        ws.write(i, 2, cnt / n, F["pct1"])
        ws.write(i, 3, s["avg_engagement"][pol], F["num1"])
        ws.write(i, 4, s["avg_likes"][pol], F["num1"])
        ws.write(i, 5, cnt * s["avg_engagement"][pol], F["int"])
    ws.write(11, 0, "All posts", F["body_bold"])
    ws.write(11, 1, n, F["int"])
    ws.write(11, 2, 1.0, F["pct1"])
    ws.write(11, 3, total_eng / n, F["num1"])
    ws.write(11, 4, sum(int(r["likes"]) for r in SENTIMENT) / n, F["num1"])
    ws.write(11, 5, total_eng, F["int"])

    section(ws, 13, "Platform comparison", 7)
    write_headers(ws, 14, 0, ["Platform", "Posts", "Positive %", "Neutral %", "Negative %", "Avg engagement"])
    for i, p in enumerate(["Facebook", "Instagram", "Twitter"], start=15):
        d = s["by_platform"][p]
        cnt = sum(d.values())
        ws.write(i, 0, p, F["body_bold"])
        ws.write(i, 1, cnt, F["int"])
        ws.write(i, 2, d.get("Positive", 0) / cnt, F["pct1"])
        ws.write(i, 3, d.get("Neutral", 0) / cnt, F["pct1"])
        ws.write(i, 4, d.get("Negative", 0) / cnt, F["pct1"])
        ws.write(i, 5, sum(int(r["engagement"]) for r in SENTIMENT if r["platform"] == p) / cnt, F["num1"])

    section(ws, 20, "Statistical tests", 7)
    write_headers(ws, 21, 0, ["Test", "Statistic", "p-value", "Decision", "Interpretation"])
    tests = [
        ("Chi-square: polarity vs platform", s["chi_platform"]["chi2"], s["chi_platform"]["p"], "Fail to reject H0", "Sentiment mix does not differ significantly by platform"),
        ("Kruskal-Wallis: engagement by polarity", s["kruskal_engagement"]["h"], s["kruskal_engagement"]["p"], "Reject H0", "Engagement differs across sentiment groups"),
        ("Spearman: sentiment score vs engagement", s["spearman_score_engagement"]["rho"], s["spearman_score_engagement"]["p"], "Reject H0", "More positive posts tend to earn more engagement"),
    ]
    for i, (name, stat, p, decision, interp) in enumerate(tests, start=22):
        ws.write(i, 0, name, F["body"])
        ws.write(i, 1, stat, F["num"])
        ws.write(i, 2, p, F["num3"])
        ws.write(i, 3, decision, F["green"] if "Reject" in decision else F["gold"])
        ws.merge_range(i, 4, i, 7, interp, F["cell_wrap"])
        ws.set_row(i, 24)

    section(ws, 27, "Highest-volume countries", 7)
    write_headers(ws, 28, 0, ["Country", "Posts", "Positive %", "Neutral %", "Negative %"])
    country_rows = []
    for country, d in s["by_country_top"].items():
        cnt = sum(d.values())
        if cnt >= 20:
            country_rows.append((country, cnt, d))
    country_rows = sorted(country_rows, key=lambda x: -x[1])[:8]
    for i, (country, cnt, d) in enumerate(country_rows, start=29):
        ws.write(i, 0, country, F["body_bold"])
        ws.write(i, 1, cnt, F["int"])
        ws.write(i, 2, d.get("Positive", 0) / cnt, F["pct1"])
        ws.write(i, 3, d.get("Neutral", 0) / cnt, F["pct1"])
        ws.write(i, 4, d.get("Negative", 0) / cnt, F["pct1"])

    insert_image_fit(ws, 6, 9, CHARTS / "sentiment_polarity_donut.png", target_width=470)
    insert_image_fit(ws, 22, 9, CHARTS / "sentiment_engagement.png", target_width=540)
    insert_image_fit(ws, 38, 9, CHARTS / "sentiment_top_countries.png", target_width=540)

    ws.merge_range(38, 0, 43, 7,
        "Interpretation: 61.1% of posts are positive, and positive posts earn 69.6 engagements on average versus 53.7 for "
        "negative posts. Platform is not a significant driver of sentiment (p = 0.881), but engagement differs significantly "
        "by sentiment (p < 0.001). The practical lesson: celebrate positive customer stories and respond quickly to negative "
        "posts, because negativity travels with lower engagement and higher brand risk.", F["callout_teal"])
    ws.set_landscape()
    ws.set_paper(9)
    return ws


# ---------------------------------------------------------------------------
# 18 What-if analysis
# ---------------------------------------------------------------------------

def build_whatif():
    ws = SHEETS["18_WhatIf_House"]
    ws.set_tab_color(GOLD)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_column("A:A", 24)
    ws.set_column("B:H", 14)
    ws.set_column("I:I", 2)
    ws.set_column("J:P", 10)
    sheet_title(ws, "House price what-if model", "Goal Seek, scenario analysis, sensitivity tables and Monte Carlo simulation", 15)
    h = METRICS["house"]
    reg = h["regression"]
    coef = {c["term"]: c["coef"] for c in reg["coefficients"]}
    means = h["means"]

    ws.merge_range(3, 0, 3, 15,
        "Predicted MEDV = 18.567 + 4.515 × RM − 0.572 × LSTAT − 0.931 × PTRATIO    (all values in $000s)",
        F["callout"])
    ws.set_row(3, 26)

    section(ws, 5, "Live prediction calculator", 6)
    write_headers(ws, 6, 0, ["Input", "Your value", "Dataset average", "Range / comment"])
    inputs = [
        ("Average rooms (RM)", means["rm"], "3.6 – 8.8 rooms"),
        ("Low-income share (LSTAT)", means["lstat"], "1.7 – 37.9%"),
        ("Pupil-teacher ratio (PTRATIO)", means["ptratio"], "12.6 – 22.0"),
    ]
    for i, (label, value, comment) in enumerate(inputs, start=7):
        ws.write(i, 0, label, F["body_bold"])
        ws.write(i, 1, round(value, 3), F["num"])
        ws.write(i, 2, round(value, 3), F["num"])
        ws.merge_range(i, 3, i, 6, comment, F["cell_wrap"])
    ws.write(10, 0, "Predicted median value ($000s)", F["body_bold"])
    wf(ws, 10, 1, "=$B$15+$B$16*B8+$B$17*B9+$B$18*B10", h["scenarios"]["Base case (averages)"], F["money1"])
    wf(ws, 10, 2, "=$B$15+$B$16*C8+$B$17*C9+$B$18*C10", h["scenarios"]["Base case (averages)"], F["money1"])
    ws.merge_range(10, 3, 10, 6, "Change the yellow input cells to update the prediction", F["note"])

    # Coefficients
    section(ws, 12, "Regression coefficients", 4)
    write_headers(ws, 13, 0, ["Term", "Coefficient", "Std error", "p-value"])
    for i, c in enumerate(reg["coefficients"], start=14):
        ws.write(i, 0, c["term"].capitalize(), F["body_bold"])
        ws.write(i, 1, c["coef"], F["num"])
        ws.write(i, 2, c["se"], F["num"])
        ws.write(i, 3, c["p"], F["num3"])

    # Scenario table
    section(ws, 19, "Scenario analysis", 6)
    write_headers(ws, 20, 0, ["Scenario", "RM", "LSTAT", "PTRATIO", "Predicted price", "Change vs base"])
    base_price = h["scenarios"]["Base case (averages)"]
    scenario_inputs = [
        ("Base case (averages)", means["rm"], means["lstat"], means["ptratio"]),
        ("Optimistic (7.0 rooms, low LSTAT)", 7.0, 5.0, means["ptratio"]),
        ("Pessimistic (5.0 rooms, high LSTAT)", 5.0, 25.0, means["ptratio"]),
        ("Large home (7.5 rooms)", 7.5, means["lstat"], means["ptratio"]),
        ("High poverty area (LSTAT 30)", means["rm"], 30.0, means["ptratio"]),
        ("High pupil-teacher ratio (22)", means["rm"], means["lstat"], 22.0),
    ]
    for i, (name, rm, lstat, ptratio) in enumerate(scenario_inputs, start=21):
        ws.write(i, 0, name, F["body"])
        ws.write(i, 1, rm, F["num"])
        ws.write(i, 2, lstat, F["num"])
        ws.write(i, 3, ptratio, F["num"])
        wf(ws, i, 4, f"=$B$15+$B$16*B{i+1}+$B$17*C{i+1}+$B$18*D{i+1}", h["scenarios"][name], F["money1"])
        wf(ws, i, 5, f"=IF($E$22=0,0,E{i+1}/$E$22-1)", h["scenarios"][name]/base_price - 1, F["pct1"])

    # Goal seek
    section(ws, 28, "Goal Seek — required rooms for a target price", 6)
    ws.write(29, 0, "Target median value ($000s)", F["body_bold"])
    ws.write(29, 1, 30.0, fmt(font_size=10, bold=True, font_color=NAVY, bg_color="#FFF2CC", border=1, border_color=GOLD, num_format="0.0"))
    ws.write(30, 0, "Required rooms (RM)", F["body_bold"])
    wf(ws, 30, 1, "=IF($B$16=0,0,(B30-$B$15-$B$17*B9-$B$18*B10)/$B$16)", (30 - coef["intercept"] - coef["lstat"] * means["lstat"] - coef["ptratio"] * means["ptratio"]) / coef["rm"], F["num"])
    ws.merge_range(29, 3, 30, 7,
        "In Excel: Data → What-If Analysis → Goal Seek. Set the predicted price cell to your target by changing the RM input cell. "
        "The formula above solves the same equation directly.", F["note"])
    ws.set_row(29, 28)

    # One-way sensitivity
    section(ws, 32, "One-way sensitivity: rooms (RM)", 2)
    write_headers(ws, 33, 0, ["RM", "Predicted price"])
    for i, row in enumerate(h["rm_sensitivity"], start=34):
        ws.write(i, 0, row["rm"], F["num"])
        wf(ws, i, 1, f"=$B$15+$B$16*A{i+1}+$B$17*$B$9+$B$18*$B$10", row["predicted_price"], F["money1"])

    ws.merge_range(32, 3, 32, 7, "One-way sensitivity: LSTAT", fmt(font_size=12, bold=True, font_color=TEAL))
    write_headers(ws, 33, 3, ["LSTAT", "Predicted price"])
    for i, row in enumerate(h["lstat_sensitivity"], start=34):
        ws.write(i, 3, row["lstat"], F["num"])
        wf(ws, i, 4, f"=$B$15+$B$16*$B$8+$B$17*D{i+1}+$B$18*$B$10", row["predicted_price"], F["money1"])

    # Two-way table
    section(ws, 51, "Two-way sensitivity grid: rooms (RM) across, LSTAT down", 9)
    ws.write(52, 0, "LSTAT \\ RM", F["header_left"])
    for j, rm in enumerate(h["two_way_rm_values"], start=1):
        ws.write(52, j, rm, F["header"])
    for i, row in enumerate(h["two_way"], start=53):
        ws.write(i, 0, row["lstat"], F["body_bold"])
        for j, rm in enumerate(h["two_way_rm_values"], start=1):
            wf(ws, i, j, f"=$B$15+$B$16*{chr(65+j)}$53+$B$17*$A{i+1}+$B$18*$B$10", row[f"rm_{rm}"], F["money1"])
    ws.conditional_format(53, 1, 60, 7, {
        "type": "3_color_scale", "min_color": RED, "mid_color": "#FFF2CC", "max_color": GREEN,
    })

    # Monte Carlo
    section(ws, 63, "Monte Carlo simulation — 5,000 scenarios", 6)
    write_headers(ws, 64, 0, ["Statistic", "Value"])
    mc = h["monte_carlo"]
    mc_items = [
        ("Mean", mc["mean"], "money1"),
        ("Median", mc["median"], "money1"),
        ("Standard deviation", mc["sd"], "money1"),
        ("5th percentile", mc["p05"], "money1"),
        ("25th percentile", mc["p25"], "money1"),
        ("75th percentile", mc["p75"], "money1"),
        ("95th percentile", mc["p95"], "money1"),
        ("P(price > 25k)", mc["prob_above_25"], "pct1"),
        ("P(price > 30k)", mc["prob_above_30"], "pct1"),
        ("P(price < 15k)", mc["prob_below_15"], "pct1"),
    ]
    for i, (label, value, f) in enumerate(mc_items, start=65):
        ws.write(i, 0, label, F["body_bold"])
        ws.write(i, 1, value, F[f])

    insert_image_fit(ws, 32, 9, CHARTS / "house_sensitivity.png", target_width=560)
    insert_image_fit(ws, 55, 9, CHARTS / "house_monte_carlo.png", target_width=560)

    ws.merge_range(78, 0, 83, 15,
        "How to use: change the yellow input cells to test a neighbourhood. Use the scenario table for board-level stories, "
        "the two-way grid for pricing conversations, and the Monte Carlo summary to express uncertainty as a range rather than "
        "a single number. The model is explanatory, not a substitute for a professional valuation.", F["callout_teal"])
    ws.set_landscape()
    ws.set_paper(9)
    return ws


# ---------------------------------------------------------------------------
# 19 Excel skills map
# ---------------------------------------------------------------------------

def build_skills():
    ws = SHEETS["19_Excel_Skills"]
    ws.set_tab_color(TEAL)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_column("A:A", 2)
    ws.set_column("B:B", 18)
    ws.set_column("C:C", 46)
    ws.set_column("D:D", 24)
    ws.set_column("E:E", 34)
    ws.set_column("F:F", 16)
    ws.set_column("G:G", 46)
    ws.set_column("H:H", 22)
    ws.set_column("I:P", 8)
    sheet_title(ws, "Excel skills map", "Live formula demonstrations for the functions listed in the Codveda brief", 15)

    section(ws, 3, "Example data (used by the formulas below)", 5)
    write_headers(ws, 4, 1, ["Name", "Score", "Plan", "Comment"])
    data = [("Ava", 92, "Gold", "Top performer"), ("Ben", 68, "Silver", "Solid"),
            ("Cara", 45, "Bronze", "Needs support"), ("Dan", 0, "None", "Inactive")]
    for i, (name, score, plan, comment) in enumerate(data, start=5):
        ws.write(i, 1, name, F["cell"])
        ws.write(i, 2, score, F["int"])
        ws.write(i, 3, plan, F["cell"])
        ws.write(i, 4, comment, F["cell_wrap"])
    ws.set_row(4, 22)

    # ------------------------------------------------------------------
    section(ws, 10, "Logical & conditional functions", 5)
    write_headers(ws, 11, 1, ["Function", "Formula used", "Result", "Where it is used"])
    logical = [
        ("IF", '=IF(C5>=50,"Pass","Fail")', "Pass", "Pass/fail flags", True),
        ("IFS", '=IFS(C5>=90,"A",C5>=70,"B",C5>=50,"C",TRUE,"D")', "A", "Grade bands (Excel 2021/365)", False),
        ("AND", '=AND(C5>=50,D5="Gold")', True, "Combined conditions", True),
        ("OR", '=OR(C7>=50,D7="Gold")', False, "Alternative conditions", True),
        ("NOT", '=NOT(C7>=50)', True, "Reverse a condition", True),
        ("Nested IF", '=IF(C5>=90,"Excellent",IF(C5>=70,"Good",IF(C5>=50,"Pass","Fail")))', "Excellent", "Multi-level logic without IFS", True),
        ("CHOOSE", '=CHOOSE(2,"Gold","Silver","Bronze")', "Silver", "Position-based lookup", True),
        ("SWITCH", '=SWITCH(D5,"Gold",1,"Silver",2,"Bronze",3,0)', 1, "Clean value mapping (Excel 2021/365)", False),
        ("ISERROR", '=ISERROR(1/0)', True, "Error detection", True),
        ("ISBLANK", '=ISBLANK(E5)', True, "Empty-cell test", True),
        ("ISNUMBER", '=ISNUMBER(C5)', True, "Numeric test", True),
        ("IFERROR", '=IFERROR(1/0,"Not valid")', "Not valid", "Graceful error handling", True),
    ]
    for i, (func, formula, result, use, live) in enumerate(logical, start=12):
        ws.write(i, 1, func, F["body_bold"])
        ws.write_string(i, 2, formula, F["cell_wrap"])
        if live:
            ws.write_formula(i, 3, formula, F["cell_wrap"] if isinstance(result, str) else F["cell_center"], result)
        else:
            ws.write(i, 3, result, F["cell_wrap"] if isinstance(result, str) else F["cell_center"])
        ws.write(i, 4, use, F["cell_wrap"])
        ws.set_row(i, 24)

    # ------------------------------------------------------------------
    section(ws, 25, "Lookup & reference functions", 5)
    write_headers(ws, 26, 1, ["Name", "Score", "Plan", "Comment"])
    for i, (name, score, plan, _) in enumerate(data[:3], start=27):
        ws.write(i, 1, name, F["cell"])
        ws.write(i, 2, score, F["int"])
        ws.write(i, 3, plan, F["cell"])
    # horizontal lookup table for HLOOKUP
    ws.write(31, 1, "Name", F["header_left"])
    for j, name in enumerate(["Ava", "Ben", "Cara"], start=2):
        ws.write(31, j, name, F["header_left"])
    ws.write(32, 1, "Score", F["header_left"])
    for j, score in enumerate([92, 68, 45], start=2):
        ws.write(32, j, score, F["int"])

    write_headers(ws, 26, 5, ["Function", "Formula used", "Result"])
    lookups = [
        ("VLOOKUP", '=VLOOKUP("Cara",$B$28:$D$30,2,FALSE)', 45, True),
        ("HLOOKUP", '=HLOOKUP("Ben",$B$32:$D$33,2,FALSE)', 68, True),
        ("XLOOKUP", '=_xlfn.XLOOKUP("Cara",$B$28:$B$30,$D$28:$D$30,"Not found")', "Bronze", False),
        ("INDEX + MATCH", '=INDEX($C$28:$C$30,MATCH("Ben",$B$28:$B$30,0))', 68, True),
        ("INDIRECT", '=INDIRECT("C28")', 92, True),
        ("OFFSET", '=OFFSET($B$28,2,1)', 45, True),
    ]
    for i, (func, formula, result, live) in enumerate(lookups, start=27):
        ws.write(i, 5, func, F["body_bold"])
        ws.write_string(i, 6, formula.replace("_xlfn.", ""), F["cell_wrap"])
        if live:
            ws.write_formula(i, 7, formula, F["cell_center"] if not isinstance(result, str) else F["cell_wrap"], result)
        else:
            ws.write(i, 7, result, F["cell_center"] if not isinstance(result, str) else F["cell_wrap"])
        ws.set_row(i, 24)

    # ------------------------------------------------------------------
    section(ws, 34, "Dynamic arrays & aggregation", 5)
    write_headers(ws, 35, 1, ["Function", "Formula (Excel 2021 / 365)", "Example output", "What it does"])
    dynamic = [
        ("SEQUENCE", '=SEQUENCE(5,1,10,5)', "10, 15, 20, 25, 30", "Generates a numeric series; spills down"),
        ("UNIQUE", '=UNIQUE($D$27:$D$29)', "Gold, Silver, Bronze", "Removes duplicate values; spills down"),
        ("SORT", '=SORT($C$27:$C$29,1,-1)', "92, 68, 45", "Sorts a range; spills down"),
        ("FILTER", '=FILTER($B$27:$B$29,$C$27:$C$29>=50)', "Ava, Ben", "Returns matching rows only; spills down"),
        ("TRANSPOSE", '=TRANSPOSE($B$26:$D$26)', "Name | Score | Plan (vertical)", "Rotates rows to columns"),
        ("SUMPRODUCT", '=SUMPRODUCT($C$27:$C$29,$C$27:$C$29)', "15,113", "Sum of products across ranges"),
    ]
    for i, (func, formula, output, desc) in enumerate(dynamic, start=36):
        ws.write(i, 1, func, F["body_bold"])
        ws.write_string(i, 2, formula, F["cell_wrap"])
        ws.write(i, 3, output, F["cell_wrap"])
        ws.write(i, 4, desc, F["cell_wrap"])
        ws.set_row(i, 24)

    # ------------------------------------------------------------------
    section(ws, 43, "Text cleaning functions used in Task 1", 5)
    write_headers(ws, 44, 1, ["Function", "Formula used", "Result", "Where it is used"])
    cleaning = [
        ("TRIM", '=TRIM("  Hello   world  ")', "Hello world", "Remove extra spaces", True),
        ("CLEAN", '=CLEAN("Hello"&CHAR(7))', "Hello", "Remove non-printable characters", True),
        ("SUBSTITUTE", '=SUBSTITUTE("USA "," ","")', "USA", "Mass text replacement", True),
        ("PROPER", '=PROPER("setosa")', "Setosa", "Standardise capitalisation", True),
        ("VALUE", '=VALUE("15")', 15, "Convert text to a number", True),
        ("TEXT", '=TEXT(0.1449,"0%")', "14%", "Format a number as text", True),
        ("LEN", '=LEN(TRIM("  Clean me  "))', 8, "Measure text length", True),
        ("TEXTJOIN", '=_xlfn.TEXTJOIN(", ",TRUE,"Positive","Neutral","Negative")', "Positive, Neutral, Negative", "Join cleaned labels (Excel 2019+)", False),
    ]
    for i, (func, formula, result, use, live) in enumerate(cleaning, start=45):
        ws.write(i, 1, func, F["body_bold"])
        ws.write_string(i, 2, formula, F["cell_wrap"])
        if live:
            ws.write_formula(i, 3, formula, F["cell_wrap"] if isinstance(result, str) else F["cell_center"], result)
        else:
            ws.write(i, 3, result, F["cell_wrap"])
        ws.write(i, 4, use, F["cell_wrap"])
        ws.set_row(i, 24)

    ws.merge_range(55, 1, 60, 16,
        "Compatibility note: XLOOKUP, IFS, SWITCH, SEQUENCE, UNIQUE, SORT, FILTER and TEXTJOIN need Excel 2021 or "
        "Microsoft 365. Static example outputs are shown for the newest functions so the sheet stays readable in older "
        "versions. In Excel 2019 or earlier, use INDEX-MATCH, nested IF, and Ctrl+Shift+Enter array formulas; the classic "
        "versions are included above.", F["callout"])
    ws.set_landscape()
    ws.set_paper(9)
    return ws


# ---------------------------------------------------------------------------
# 20 ReadMe
# ---------------------------------------------------------------------------

def build_readme():
    ws = SHEETS["20_ReadMe"]
    ws.set_tab_color(NAVY)
    ws.hide_gridlines(2)
    ws.set_zoom(90)
    ws.set_column("A:A", 2)
    ws.set_column("B:B", 28)
    ws.set_column("C:C", 70)
    ws.set_column("D:N", 8)
    sheet_title(ws, "Read me first", "A guided tour of the workbook, how to refresh it, and how to submit it", 13)

    section(ws, 3, "Guided tour", 13)
    write_headers(ws, 4, 1, ["Sheet", "What it contains", "Open when..."])
    tour = [
        ("01_Dashboard", "Executive summary with KPI cards and four linked charts", "You want the 30-second story"),
        ("02_Project_Brief", "Task coverage matrix and deliverables", "You need to see how the brief was answered"),
        ("04_Cleaning_Log", "Every cleaning issue, action and Excel technique", "You want evidence for Task 1"),
        ("05–09 data sheets", "Cleaned sentiment, churn, house and iris data", "You want to audit a number"),
        ("10/12 dashboards", "Formula-driven churn and sentiment summaries", "You want the pivot-style analysis"),
        ("11/13 PivotTables", "Real Excel PivotTables and PivotCharts", "You want to filter and drill into segments"),
        ("14–17 statistics", "Descriptive stats, ANOVA, regression, t-tests and chi-square", "You want the statistical evidence"),
        ("18_WhatIf_House", "Live calculator, Goal Seek, scenarios, sensitivity grid and Monte Carlo", "You want the advanced bonus"),
        ("19_Excel_Skills", "Live formula examples for the functions in the brief", "You want to see the Excel techniques"),
    ]
    for i, (sheet, desc, when) in enumerate(tour, start=5):
        ws.write(i, 1, sheet, F["body_bold"])
        ws.write(i, 2, desc, F["cell_wrap"])
        ws.write(i, 3, when, F["cell_wrap"])
        ws.set_row(i, 28)

    section(ws, 15, "How to refresh the workbook", 13)
    steps = [
        "Open the workbook in Excel 2021 or Microsoft 365 (recommended).",
        "If Excel asks to enable editing or links, choose Enable Editing / Don't Update.",
        "Press Ctrl + Alt + F9 to force a full recalculation.",
        "Go to 11_Churn_PivotTables or 13_Sentiment_PivotTables, click inside a PivotTable, then Data → Refresh All.",
        "To replace the raw data, update the cleaned CSVs in data/cleaned and re-import them into the 05–09 sheets, then refresh.",
        "If you edit the data ranges, update the COUNTIFS/AVERAGEIFS references or convert the ranges to Excel Tables.",
    ]
    for i, text in enumerate(steps, start=16):
        ws.merge_range(i, 1, i, 13, f"{i-15}.  {text}", F["body"])
        ws.set_row(i, 20)

    section(ws, 23, "Colour legend", 13)
    legend = [
        ("Navy", "Structure, headers, cover", NAVY),
        ("Teal", "Main analysis and neutral highlights", TEAL),
        ("Gold", "Key metrics and attention points", GOLD),
        ("Green", "Positive / good / significant", GREEN),
        ("Red", "Negative / risk / high churn", RED),
        ("Blue", "Statistical models and data tables", BLUE),
    ]
    for i, (color, meaning, hexcode) in enumerate(legend, start=24):
        ws.write(i, 1, color, fmt(font_size=9, bold=True, font_color=WHITE, bg_color=hexcode, border=1, border_color=WHITE))
        ws.merge_range(i, 2, i, 13, meaning, F["cell_wrap"])

    section(ws, 31, "Data sources", 13)
    sources = [
        ("1) iris.csv", "150 raw rows, 5 columns → 147 clean rows"),
        ("4) house Prediction Data Set.csv", "506 rows, 14 columns → headers added, 17 fields"),
        ("3) Sentiment dataset.csv", "732 raw rows, 15 columns → 710 clean rows, 21 fields"),
        ("Churn Prdiction Data (80% + 20%)", "3,333 customers, 20 columns → 28 fields"),
    ]
    for i, (source, desc) in enumerate(sources, start=32):
        ws.write(i, 1, source, F["body_bold"])
        ws.merge_range(i, 2, i, 13, desc, F["cell_wrap"])

    section(ws, 37, "Google Sheets import", 13)
    ws.merge_range(38, 1, 41, 13,
        "Google Sheets cannot open a live Excel PivotTable object, but it can import the workbook and keep the data, "
        "formatting, formulas and most charts. Upload the .xlsx to Google Drive, right-click → Open with → Google Sheets, "
        "then choose File → Save as Google Sheets. The CSV bundle in deliverables/Google_Sheets_Import lets you rebuild "
        "each sheet individually if you prefer a clean Google Sheets version.", F["callout_teal"])

    section(ws, 43, "Submission checklist", 13)
    check = [
        "Complete at least two tasks — this workbook covers all Level 2 tasks plus a Level 3 bonus.",
        "Upload the .xlsx, report PDF and LinkedIn dashboard to a GitHub repository.",
        "Record a 3-minute video walking through the dashboard, cleaning log, pivot tables and what-if model.",
        "Post the video on LinkedIn and tag @Codveda with #CodvedaJourney and #CodvedaExperience.",
        "Submit the GitHub link and LinkedIn post through the Codveda submission form.",
    ]
    for i, text in enumerate(check, start=44):
        ws.merge_range(i, 1, i, 13, "☐  " + text, F["body"])
        ws.set_row(i, 20)

    ws.merge_range(51, 1, 51, 13, "Prepared by Imaan Abraham  ·  04 December 2026  ·  Codveda Technology Data Analysis Internship", F["note"])
    return ws


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    print("Building workbook ...")
    create_sheets()
    build_cover()
    build_dashboard()
    build_brief()
    build_dictionary()
    build_cleaning_log()
    build_sentiment_data()
    build_label_map()
    build_churn_data()
    build_house_data()
    build_iris_data()
    build_churn_dashboard()
    build_churn_pivots()
    build_sentiment_dashboard()
    build_sentiment_pivots()
    build_stats_iris()
    build_stats_house()
    build_stats_churn()
    build_stats_sentiment()
    build_whatif()
    build_skills()
    build_readme()
    wb.close()
    print("Saved", WORKBOOK_PATH)


if __name__ == "__main__":
    main()
