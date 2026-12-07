"""
Codveda Advanced Excel & Data Analysis Internship
Step 6 - Build the written report (PDF + Word) from metrics.json and the charts.

Run after scripts/01_clean_and_analyze.py and scripts/02_make_charts.py:
    python scripts/06_build_report.py
"""
from __future__ import annotations

import json
from pathlib import Path

from PIL import Image as PILImage
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    BaseDocTemplate, Frame, Image, KeepTogether, NextPageTemplate, PageBreak, PageTemplate,
    Paragraph, Spacer, Table, TableStyle,
)

PROJECT = Path(__file__).resolve().parents[1]
CHARTS = PROJECT / "charts"
DELIVERABLES = PROJECT / "deliverables"
METRICS = json.loads((PROJECT / "report_assets" / "metrics.json").read_text(encoding="utf-8"))

PDF_PATH = DELIVERABLES / "Codveda_Advanced_Excel_Data_Analysis_Report.pdf"
DOCX_PATH = DELIVERABLES / "Codveda_Advanced_Excel_Data_Analysis_Report.docx"

NAVY = colors.HexColor("#0B2545")
TEAL = colors.HexColor("#138A8A")
GOLD = colors.HexColor("#C9A227")
LIGHT = colors.HexColor("#EEF3F8")
MID = colors.HexColor("#5A6B7F")
GREEN = colors.HexColor("#1E7B4F")
RED = colors.HexColor("#B23A3A")

S = METRICS["sentiment"]
C = METRICS["churn"]
H = METRICS["house"]
I = METRICS["iris"]
REG = H["regression"]
MC = H["monte_carlo"]

CODE = [
    "python -m pip install -r requirements.txt",
    "python scripts/01_clean_and_analyze.py",
    "python scripts/02_make_charts.py",
    "python scripts/03_build_excel.py",
    "python scripts/04_add_pivots.py      # needs Microsoft Excel (COM)",
    "python scripts/05_verify_workbook.py",
    "python scripts/06_build_report.py",
    "python scripts/07_export_google_sheets.py",
]


def pct(x: float, dp: int = 1) -> str:
    return f"{x * 100:.{dp}f}%"


def num(x: float, dp: int = 2) -> str:
    return f"{x:,.{dp}f}"


def money(x: float) -> str:
    return f"${x:,.2f}k"


def chart(name: str, width: float = 165 * mm) -> Image:
    path = CHARTS / name
    with PILImage.open(path) as im:
        w, h = im.size
    return Image(str(path), width=width, height=width * h / w)


# ---------------------------------------------------------------------------
# PDF
# ---------------------------------------------------------------------------
styles = getSampleStyleSheet()
styles.add(ParagraphStyle(
    "CoverTitle", parent=styles["Title"], fontName="Helvetica-Bold",
    fontSize=30, leading=35, textColor=NAVY, alignment=TA_LEFT, spaceAfter=8,
))
styles.add(ParagraphStyle(
    "CoverSub", parent=styles["Normal"], fontName="Helvetica",
    fontSize=13, leading=19, textColor=MID, alignment=TA_LEFT, spaceAfter=4,
))
styles.add(ParagraphStyle(
    "H1x", parent=styles["Heading1"], fontName="Helvetica-Bold",
    fontSize=18, leading=22, textColor=NAVY, spaceBefore=6, spaceAfter=8,
))
styles.add(ParagraphStyle(
    "H2x", parent=styles["Heading2"], fontName="Helvetica-Bold",
    fontSize=12.5, leading=16, textColor=TEAL, spaceBefore=10, spaceAfter=5,
))
styles.add(ParagraphStyle(
    "Bodyx", parent=styles["BodyText"], fontName="Helvetica",
    fontSize=9.7, leading=14.2, textColor=colors.HexColor("#1B2733"), spaceAfter=6,
))
styles.add(ParagraphStyle(
    "Bulletx", parent=styles["BodyText"], fontName="Helvetica",
    fontSize=9.7, leading=14.2, leftIndent=12, bulletIndent=2, spaceAfter=3,
))
styles.add(ParagraphStyle(
    "Smallx", parent=styles["BodyText"], fontName="Helvetica",
    fontSize=8.4, leading=11.5, textColor=MID, spaceAfter=3,
))
styles.add(ParagraphStyle(
    "Calloutx", parent=styles["BodyText"], fontName="Helvetica-Oblique",
    fontSize=9.6, leading=14, textColor=NAVY, backColor=LIGHT,
    borderColor=TEAL, borderWidth=0.8, borderPadding=7, spaceBefore=4, spaceAfter=10,
))
styles.add(ParagraphStyle(
    "Quote", parent=styles["BodyText"], fontName="Helvetica-Oblique",
    fontSize=9.5, leading=14, textColor=NAVY, leftIndent=8, rightIndent=8,
    spaceBefore=2, spaceAfter=8,
))


def p(text: str, style: str = "Bodyx") -> Paragraph:
    return Paragraph(text, styles[style])


def bullets(items: list[str]) -> list[Paragraph]:
    return [Paragraph(t, styles["Bulletx"], bulletText="\u2022") for t in items]


def table(rows: list[list[str]], widths: list[float], header: bool = True,
          align_right_from: int | None = None) -> Table:
    data = [[Paragraph(str(c), ParagraphStyle(
        "th", parent=styles["Bodyx"], fontName="Helvetica-Bold", fontSize=8.6,
        leading=10.5, textColor=colors.white)) for c in rows[0]]]
    for r in rows[1:]:
        data.append([Paragraph(str(c), ParagraphStyle(
            "td", parent=styles["Bodyx"], fontSize=8.6, leading=10.5, spaceAfter=0))
            for c in r])
    t = Table(data, colWidths=widths, repeatRows=1 if header else 0, hAlign="LEFT")
    cmds = [
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#C7D2DE")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]
    if header:
        cmds += [("BACKGROUND", (0, 0), (-1, 0), NAVY)]
    for i in range(1, len(data)):
        if i % 2 == 0:
            cmds.append(("BACKGROUND", (0, i), (-1, i), LIGHT))
    if align_right_from is not None:
        cmds.append(("ALIGN", (align_right_from, 1), (-1, -1), "RIGHT"))
    t.setStyle(TableStyle(cmds))
    return t


def kpi_row(items: list[tuple[str, str]]) -> Table:
    cells = []
    for label, value in items:
        cells.append(Paragraph(
            f'<font size="16" color="#0B2545"><b>{value}</b></font><br/>'
            f'<font size="7.6" color="#5A6B7F">{label}</font>',
            ParagraphStyle("kpi", parent=styles["Bodyx"], alignment=TA_CENTER, leading=20)))
    t = Table([cells], colWidths=[165 * mm / len(items)] * len(items), hAlign="LEFT")
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT),
        ("BOX", (0, 0), (-1, -1), 0.8, colors.HexColor("#D5DEE8")),
        ("LINEAFTER", (0, 0), (-2, -1), 0.6, colors.HexColor("#D5DEE8")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    return t


def footer(canvas, doc):
    canvas.saveState()
    canvas.setStrokeColor(colors.HexColor("#D5DEE8"))
    canvas.setLineWidth(0.6)
    canvas.line(20 * mm, 15 * mm, 190 * mm, 15 * mm)
    canvas.setFont("Helvetica", 7.6)
    canvas.setFillColor(MID)
    canvas.drawString(20 * mm, 10 * mm, "Imaan Abrahams  |  Codveda Advanced Excel & Data Analysis")
    canvas.drawRightString(190 * mm, 10 * mm, f"Page {doc.page}")
    canvas.restoreState()


def cover_bg(canvas, doc):
    canvas.saveState()
    canvas.setFillColor(NAVY)
    canvas.rect(0, 247 * mm, 210 * mm, 50 * mm, stroke=0, fill=1)
    canvas.setFillColor(GOLD)
    canvas.rect(20 * mm, 251 * mm, 26 * mm, 1.6 * mm, stroke=0, fill=1)
    canvas.setFillColor(colors.HexColor("#8FB3D9"))
    canvas.setFont("Helvetica-Bold", 8.5)
    canvas.drawString(20 * mm, 258 * mm, "CODVEDA TECHNOLOGY  /  DATA ANALYSIS INTERNSHIP")
    canvas.setFillColor(colors.white)
    canvas.setFont("Helvetica-Bold", 7.5)
    canvas.drawString(20 * mm, 252 * mm, "ADVANCED EXCEL & DATA ANALYSIS  -  PORTFOLIO SUBMISSION")
    canvas.restoreState()


def build_pdf() -> None:
    doc = BaseDocTemplate(
        str(PDF_PATH), pagesize=A4,
        leftMargin=20 * mm, rightMargin=20 * mm,
        topMargin=20 * mm, bottomMargin=20 * mm,
        title="Codveda Advanced Excel & Data Analysis Report",
        author="Imaan Abrahams", subject="Internship portfolio report",
    )
    # Reserve space for the cover banner only on the cover page; body pages use the full frame.
    frame = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height, id="main")
    cover_frame = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height - 38 * mm, id="cover_main")
    doc.addPageTemplates([
        PageTemplate(id="cover", frames=cover_frame, onPage=cover_bg),
        PageTemplate(id="body", frames=frame, onPage=footer),
    ])

    story: list = []
    # --- Cover ---------------------------------------------------------
    story += [
        NextPageTemplate("body"),
        p("Advanced Excel &amp; Data Analysis", "CoverTitle"),
        p("Four real datasets, cleaned and analysed end to end in Excel", "CoverSub"),
        Spacer(1, 6 * mm),
        p("A portfolio submission covering data preparation, PivotTable dashboards, "
          "statistical testing, regression, and a live what-if model.", "Bodyx"),
        Spacer(1, 22 * mm),
        kpi_row([("Records analysed", "4,696"), ("Datasets", "4"),
                 ("PivotTables", "9"), ("Workbook sheets", "21")]),
        Spacer(1, 26 * mm),
        p("<b>Prepared by</b>  Imaan Abrahams", "Bodyx"),
        p("<b>Programme</b>  Codveda Technology - Advanced Excel &amp; Data Analysis Internship", "Bodyx"),
        p("<b>Date</b>  04 December 2026", "Bodyx"),
        p("<b>Workbook</b>  Codveda_Advanced_Excel_Data_Analysis.xlsx", "Bodyx"),
        Spacer(1, 18 * mm),
        p("This report summarises the analysis in the accompanying 21-sheet workbook. "
          "Every number below is calculated from the cleaned data and is reproducible with the "
          "scripts included in the repository.", "Smallx"),
    ]
    story.append(PageBreak())

    # --- Executive summary --------------------------------------------
    story += [
        p("1. Executive summary", "H1x"),
        p("The brief asked for two tasks from a menu of data-cleaning, PivotTable and statistical "
          "analysis exercises. This submission completes all three Level 2 tasks and adds the Level 3 "
          "what-if bonus, using four supplied datasets: Iris, Boston house prices, social-media "
          "sentiment and customer churn."),
        kpi_row([
            ("Churn rate", "14.49%"),
            ("House model R&sup2;", "0.679"),
            ("Iris ANOVA &eta;&sup2;", "0.940"),
            ("Positive sentiment", "61.1%"),
        ]),
        Spacer(1, 4 * mm),
    ]
    story += bullets([
        "<b>Data preparation (Level 2, Task 1).</b> 4,696 clean records across four datasets, with "
        "22 duplicate sentiment posts and 3 duplicate iris rows removed, headers repaired, types "
        "coerced, text standardised and 30+ engineered fields added. Every decision is logged on "
        "<i>04_Cleaning_Log</i>.",
        "<b>PivotTable analysis (Level 2, Task 2).</b> Nine native Excel PivotTables and nine "
        "PivotCharts summarise churn by plan, service calls, voice mail, state and customer value, "
        "and sentiment by polarity, platform, country and year. The pivot sheets are backed by "
        "formula-driven dashboards on <i>10_</i> and <i>12_</i>.",
        "<b>Statistical analysis (Level 2, Task 3).</b> Descriptive statistics, correlation matrices, "
        "one-way ANOVA with pairwise tests, chi-square tests, Kruskal-Wallis, Spearman correlation and "
        "a multiple regression with VIF diagnostics - all shown with live Excel formulas.",
        "<b>What-if modelling (Level 3, bonus).</b> A live prediction calculator, Goal Seek setup, "
        "five named scenarios, one- and two-way sensitivity tables, and a 5,000-run Monte Carlo "
        "simulation of house prices.",
        "<b>Business headlines.</b> International-plan customers churn at 42.4% versus 11.5% for "
        "everyone else (3.7x risk). Customers who call support four or more times churn at 51.7%. "
        "Sentiment is evenly spread across platforms (p = 0.88), but negative posts attract "
        "noticeably less engagement. Each additional room adds about $4,515 to predicted house value.",
    ])
    story += [
        Spacer(1, 2 * mm),
        p("The workbook is designed as the primary artefact: it contains the cleaned data, the live "
          "PivotTables, the formula dashboards and the statistical workings, so a reviewer can audit "
          "any figure without leaving Excel.", "Calloutx"),
    ]
    story.append(PageBreak())

    # --- Scope / task coverage ----------------------------------------
    story += [
        p("2. Scope and task coverage", "H1x"),
        p("The Codveda brief lists three Level 2 tasks and three Level 3 tasks. Completing any two "
          "would satisfy the requirement; this submission deliberately over-delivers."),
        table([
            ["Task", "Requirement", "Where it is delivered"],
            ["Level 2 - 1", "Data cleaning and preparation; handle missing values, duplicates and types",
             "04_Cleaning_Log, 05-09 data sheets, scripts/01_clean_and_analyze.py"],
            ["Level 2 - 2", "PivotTables and dashboard; summarise and visualise the data",
             "10-13 pivot dashboards and PivotTables, 01_Dashboard, charts/"],
            ["Level 2 - 3", "Statistical analysis; descriptive stats, hypothesis tests, regression",
             "14-17 statistics sheets, section 5-8 of this report"],
            ["Level 3 - 3 (bonus)", "What-if analysis and scenario modelling",
             "18_WhatIf_House: calculator, Goal Seek, scenarios, sensitivity, Monte Carlo"],
        ], [24 * mm, 68 * mm, 73 * mm]),
        Spacer(1, 5 * mm),
        p("2.1 Deliverables", "H2x"),
    ]
    story += bullets([
        "<b>Codveda_Advanced_Excel_Data_Analysis.xlsx</b> - 21-sheet workbook with real PivotTables, "
        "PivotCharts, native charts, formula dashboards and embedded dashboard images.",
        "<b>Codveda_Advanced_Excel_Data_Analysis_Report.pdf / .docx</b> - this written report.",
        "<b>Google_Sheets_Import</b> - a clean import workbook, per-sheet CSVs and step-by-step "
        "instructions for rebuilding the analysis in Google Sheets.",
        "<b>charts/</b> - 18 publication-quality PNGs used in the workbook, report and LinkedIn post.",
        "<b>scripts/</b> - the full reproducible pipeline, from raw CSV to verified workbook.",
    ])
    story += [
        Spacer(1, 2 * mm),
        p("2.2 Method", "H2x"),
        p("The pipeline is deliberately scripted rather than hand-edited. Python cleans the four "
          "source files and computes every statistic; the workbook is then generated with XlsxWriter "
          "and completed with Excel COM so that the PivotTables are genuine Excel objects, not "
          "pictures. A verification script reopens the finished file, forces a full recalculation, "
          "scans every sheet for error values and checks a set of key cells against the metrics file."),
    ]
    story.append(PageBreak())

    # --- Data cleaning -------------------------------------------------
    story += [
        p("3. Data preparation", "H1x"),
        p("All four files were profiled before any change was made. The table below records the raw "
          "size, the clean size and the main issues found."),
        table([
            ["Dataset", "Raw rows", "Clean rows", "Main issues and actions"],
            ["Iris", "150", "147", "3 exact duplicates removed; species names standardised; "
             "petal area engineered."],
            ["House prices", "506", "506", "Header row missing in the source file; 14 columns named; "
             "no duplicates; 16 median-value ceiling cases flagged."],
            ["Sentiment", "732", "710", "22 exact duplicates removed; 191 messy emotion labels mapped "
             "to Positive / Neutral / Negative; dates parsed; text trimmed."],
            ["Churn", "3,333", "3,333", "No duplicates; state and plan values standardised; service "
             "calls banded; high-value flag and 8 engineered fields added."],
        ], [24 * mm, 20 * mm, 20 * mm, 101 * mm]),
        Spacer(1, 5 * mm),
    ]
    cleans = METRICS["cleaning_log"]
    rows = [["#", "Dataset", "Issue", "Action taken"]]
    for idx, item in enumerate(cleans[:14], start=1):
        rows.append([str(idx), item.get("dataset", ""),
                     item.get("issue", ""), item.get("action", "")])
    story.append(table(rows, [8 * mm, 24 * mm, 58 * mm, 75 * mm]))
    story += [
        Spacer(1, 3 * mm),
        p("The full 30-step log, including the Excel technique used for each fix, is on "
          "<i>04_Cleaning_Log</i> in the workbook.", "Smallx"),
        p("3.1 Engineered fields", "H2x"),
        p("New columns make the analysis filterable and the dashboards self-updating: "
          "<i>polarity</i>, <i>polarity_score</i>, <i>engagement</i>, <i>post_year</i> and "
          "<i>post_month</i> for sentiment; <i>service_call_band</i>, <i>high_value_customer</i>, "
          "<i>charges_band</i> and <i>tenure_band</i> for churn; <i>price_band</i>, <i>room_band</i> "
          "and <i>predicted_medv</i> for house prices; <i>petal_area</i> and <i>sepal_area</i> for iris."),
    ]
    story.append(PageBreak())

    # --- Sentiment -----------------------------------------------------
    story += [
        p("4. Social-media sentiment", "H1x"),
        p(f"The cleaned sentiment file contains <b>{S['rows_clean']}</b> posts from "
          f"<b>33 countries</b> across Facebook, Instagram and Twitter "
          f"(2010-2023). The 191 raw emotion labels were mapped to three polarities, with the full "
          f"lookup table kept on <i>06_Sentiment_Label_Map</i>."),
    ]
    story.append(table([
        ["Polarity", "Posts", "Share", "Avg engagement", "Avg likes"],
        ["Positive", str(S["polarity_counts"]["Positive"]),
         pct(S["polarity_counts"]["Positive"] / S["rows_clean"]),
         num(S["avg_engagement"]["Positive"], 1), num(S["avg_likes"]["Positive"], 1)],
        ["Neutral", str(S["polarity_counts"]["Neutral"]),
         pct(S["polarity_counts"]["Neutral"] / S["rows_clean"]),
         num(S["avg_engagement"]["Neutral"], 1), num(S["avg_likes"]["Neutral"], 1)],
        ["Negative", str(S["polarity_counts"]["Negative"]),
         pct(S["polarity_counts"]["Negative"] / S["rows_clean"]),
         num(S["avg_engagement"]["Negative"], 1), num(S["avg_likes"]["Negative"], 1)],
    ], [30 * mm, 20 * mm, 20 * mm, 35 * mm, 35 * mm], align_right_from=1))
    story += [Spacer(1, 4 * mm)]
    story.append(KeepTogether([chart("sentiment_polarity_donut.png", 118 * mm)]))
    story += [
        Spacer(1, 3 * mm),
        p("4.1 Platform differences", "H2x"),
        p("A chi-square test of polarity against platform returns "
          f"&chi;&sup2; = {num(S['chi_platform']['chi2'], 2)} with p = "
          f"{S['chi_platform']['p']:.3f} (4 degrees of freedom). The mix of positive, neutral and "
          "negative posts is therefore statistically indistinguishable across the three platforms: "
          "no channel is inherently more negative than another."),
    ]
    rows = [["Platform", "Positive", "Neutral", "Negative", "Total"]]
    for platform, counts in S["by_platform"].items():
        pos = counts.get("Positive", 0)
        neu = counts.get("Neutral", 0)
        neg = counts.get("Negative", 0)
        rows.append([platform, str(pos), str(neu), str(neg), str(pos + neu + neg)])
    story.append(table(rows, [40 * mm, 25 * mm, 25 * mm, 25 * mm, 25 * mm], align_right_from=1))
    story += [
        Spacer(1, 3 * mm),
        p("4.2 Engagement", "H2x"),
        p(f"Engagement falls as sentiment becomes more negative: {num(S['avg_engagement']['Positive'], 1)} "
          f"for positive posts, {num(S['avg_engagement']['Neutral'], 1)} for neutral and "
          f"{num(S['avg_engagement']['Negative'], 1)} for negative. A Kruskal-Wallis test confirms the "
          f"difference (H = {num(S['kruskal_engagement']['h'], 2)}, p &lt; 0.001), and the Spearman "
          f"correlation between polarity score and engagement is "
          f"&rho; = {num(S['spearman_score_engagement']['rho'], 3)} (p &lt; 0.001)."),
    ]
    story.append(KeepTogether([
        chart("sentiment_by_platform.png", 128 * mm),
        p("The practical reading: negative posts are less likely to be shared or liked, so sentiment "
          "monitoring should track volume as well as tone - a small negative cluster can still carry "
          "outsized reputational risk even when engagement is low.", "Smallx"),
    ]))
    story.append(PageBreak())

    # --- Churn ---------------------------------------------------------
    story += [
        p("5. Customer churn", "H1x"),
        p(f"Of <b>{C['rows']:,}</b> customers, <b>{C['churned']}</b> churned and {C['retained']:,} "
          f"stayed. The overall churn rate is <b>{pct(C['churn_rate'], 2)}</b> "
          f"(95% CI {pct(C['churn_ci'][0], 2)} to {pct(C['churn_ci'][1], 2)})."),
    ]
    story.append(kpi_row([
        ("Customers", f"{C['rows']:,}"),
        ("Churned", f"{C['churned']}"),
        ("Churn rate", f"{pct(C['churn_rate'], 2)}"),
        ("Retained", f"{C['retained']:,}"),
    ]))
    story += [
        Spacer(1, 4 * mm),
        p("5.1 Churn drivers", "H2x"),
    ]
    plan_yes = C["by_international_plan"]["Yes"]
    plan_no = C["by_international_plan"]["No"]
    calls = C["by_service_call_band"]["4+"]
    calls_low = C["by_service_call_band"]["0-1"]
    vmail_yes = C["by_voice_mail_plan"]["Yes"]
    vmail_no = C["by_voice_mail_plan"]["No"]
    hv = C["high_value_churn"]["Yes"]
    hvn = C["high_value_churn"]["No"]
    story.append(table([
        ["Segment", "Customers", "Churned", "Churn rate", "Risk vs comparison"],
        ["International plan - Yes", str(plan_yes["n"]), str(plan_yes["churned"]),
         pct(plan_yes["churn_rate"]), f"{plan_yes['churn_rate'] / plan_no['churn_rate']:.2f}x vs No plan"],
        ["International plan - No", str(plan_no["n"]), str(plan_no["churned"]),
         pct(plan_no["churn_rate"]), "Baseline"],
        ["Service calls 4+", str(calls["n"]), str(calls["churned"]),
         pct(calls["churn_rate"]), f"{calls['churn_rate'] / calls_low['churn_rate']:.2f}x vs 0-1 calls"],
        ["Voice mail - Yes", str(vmail_yes["n"]), str(vmail_yes["churned"]),
         pct(vmail_yes["churn_rate"]), "Lower than no voice mail"],
        ["Voice mail - No", str(vmail_no["n"]), str(vmail_no["churned"]),
         pct(vmail_no["churn_rate"]), "16.7%"],
        ["High-value customer - Yes", str(hv["n"]), str(hv["churned"]),
         pct(hv["churn_rate"]), f"{hv['churn_rate'] / hvn['churn_rate']:.2f}x vs other customers"],
        ["High-value customer - No", str(hvn["n"]), str(hvn["churned"]),
         pct(hvn["churn_rate"]), "Baseline"],
    ], [44 * mm, 22 * mm, 20 * mm, 22 * mm, 57 * mm], align_right_from=1))
    story += [
        Spacer(1, 4 * mm),
        p("Three findings stand out. First, the <b>international plan</b> is the strongest single "
          "signal: 42.4% churn against 11.5%, a risk ratio of 3.69. Second, <b>service calls</b> are a "
          "leading indicator - customers who contact support four or more times churn at 51.7%, more "
          "than four times the rate of customers who call at most once. Third, the <b>voice-mail plan "
          "is protective</b>, not a risk: subscribers churn at 8.7% versus 16.7% for non-subscribers, "
          "which suggests the plan improves stickiness."),
    ]
    story.append(KeepTogether([chart("churn_drivers.png", 150 * mm)]))
    story += [
        Spacer(1, 2 * mm),
        p("5.2 Geography and value", "H2x"),
        p("State-level churn is noisy because many states have small samples, so the dashboard "
          "focuses on the largest states. New Jersey and California both sit at 26.5%, and Texas at "
          "25.0% - roughly 1.8 times the national rate. High-value customers churn at 29.3% versus "
          "9.5% for everyone else, so revenue at risk is disproportionately concentrated in the "
          "premium segment."),
        p("5.3 Recommended actions", "H2x"),
    ]
    story += bullets([
        "Treat the international plan as a retention campaign, not a pricing experiment: review "
        "minutes, roaming and support experience for this 323-customer group first.",
        "Create a service-call trigger: after the third contact, route the customer to a specialist "
        "and offer a proactive retention package. The 4+ call group is only 267 customers but "
        "accounts for 138 of the 483 losses.",
        "Protect high-value customers with a named account manager and a quarterly value review; "
        "they are the smallest group and the largest revenue exposure.",
        "Promote the voice-mail plan in onboarding, since subscribers show materially lower churn.",
    ])
    story.append(PageBreak())

    # --- House ---------------------------------------------------------
    story += [
        p("6. House-price regression", "H1x"),
        p(f"A multiple regression of median house value on rooms (RM), low-income share (LSTAT) and "
          f"pupil-teacher ratio (PTRATIO) explains <b>{pct(REG['r2'])}</b> of the variation in price "
          f"(adjusted R&sup2; {pct(REG['adj_r2'])}; RSE {num(REG['rse'], 2)}; F = "
          f"{num(REG['f'], 1)}, p &lt; 0.001)."),
        p("MEDV = 18.567 + 4.515 x RM - 0.572 x LSTAT - 0.931 x PTRATIO", "Quote"),
    ]
    rows = [["Term", "Coefficient", "Std error", "t", "p-value", "95% CI"]]
    for coef in REG["coefficients"]:
        rows.append([
            "Intercept" if coef["term"] == "intercept" else coef["term"].upper(),
            num(coef["coef"], 3), num(coef["se"], 3), num(coef["t"], 2),
            "< 0.001" if coef["p"] < 0.001 else f"{coef['p']:.3f}",
            f"{num(coef['ci_low'], 2)} to {num(coef['ci_high'], 2)}",
        ])
    story.append(table(rows, [28 * mm, 26 * mm, 24 * mm, 22 * mm, 24 * mm, 41 * mm],
                       align_right_from=1))
    story += [
        Spacer(1, 4 * mm),
        p("All three predictors are significant at the 1% level and carry the expected signs. "
          "Each extra room adds about <b>$4,515</b>; each additional percentage point of low-income "
          "share removes about <b>$572</b>; each extra pupil per teacher removes about <b>$931</b>. "
          "Variance inflation factors are low (RM 1.65, LSTAT 1.68, PTRATIO 1.20), so the "
          "coefficients are not distorted by multicollinearity. The Durbin-Watson statistic of 0.90 "
          "suggests some positive autocorrelation, which is expected for neighbourhood-level data."),
    ]
    story.append(KeepTogether([chart("house_actual_vs_predicted.png", 132 * mm)]))
    rows = [["Price band", "Homes", "Average price", "Average rooms", "Average LSTAT"]]
    for band, vals in H["price_band_summary"].items():
        rows.append([band, str(vals["n"]), money(vals["avg_price"]),
                     num(vals["avg_rm"], 2), num(vals["avg_lstat"], 1)])
    story.append(KeepTogether([
        p("6.1 Price bands", "H2x"),
        table(rows, [32 * mm, 20 * mm, 34 * mm, 34 * mm, 35 * mm], align_right_from=1),
        Spacer(1, 3 * mm),
        p("The gradient is consistent: homes under $15k average 5.9 rooms and an LSTAT of 22.5, "
          "while homes above $35k average 7.5 rooms and an LSTAT of 4.7."),
    ]))
    story.append(Spacer(1, 3 * mm))
    story.append(KeepTogether([
        p("6.2 Residual diagnostics", "H2x"),
        chart("house_residuals.png", 132 * mm),
    ]))
    story.append(PageBreak())

    # --- Iris ----------------------------------------------------------
    story += [
        p("7. Iris statistical analysis", "H1x"),
        p(f"The iris file has {I['rows']} measurements after removing 3 exact duplicates. A one-way "
          f"ANOVA on petal length finds a very large species effect: <b>F = {num(I['anova_petal_length']['f'], 1)}</b>, "
          f"p &lt; 0.001, with <b>&eta;&sup2; = {num(I['anova_petal_length']['eta_squared'], 3)}</b>. "
          f"Species explains {pct(I['anova_petal_length']['eta_squared'])} of the variance in petal "
          f"length."),
    ]
    rows = [["Species", "n", "Petal length", "Petal width", "Sepal length", "Sepal width"]]
    for species in ["Setosa", "Versicolor", "Virginica"]:
        d = I["descriptive_by_species"][species]
        rows.append([
            species, str(d["n"]),
            f"{num(d['petal_length']['mean'], 2)} (SD {num(d['petal_length']['sd'], 2)})",
            f"{num(d['petal_width']['mean'], 2)} (SD {num(d['petal_width']['sd'], 2)})",
            f"{num(d['sepal_length']['mean'], 2)} (SD {num(d['sepal_length']['sd'], 2)})",
            f"{num(d['sepal_width']['mean'], 2)} (SD {num(d['sepal_width']['sd'], 2)})",
        ])
    story.append(table(rows, [24 * mm, 10 * mm, 34 * mm, 32 * mm, 33 * mm, 32 * mm]))
    story += [
        Spacer(1, 4 * mm),
        p("All three pairwise t-tests remain significant after Bonferroni correction "
          "(Setosa vs Versicolor t = -39.29; Setosa vs Virginica t = -49.31; Versicolor vs "
          "Virginica t = -12.60; all p &lt; 0.001). Petal length and petal width are almost "
          "perfectly correlated (r = 0.962), which is why either measurement separates the species "
          "cleanly."),
    ]
    story.append(KeepTogether([chart("iris_boxplot.png", 132 * mm)]))
    story.append(PageBreak())

    # --- What-if -------------------------------------------------------
    story += [
        p("8. What-if and scenario modelling", "H1x"),
        p("The house-price model is turned into a live decision tool on <i>18_WhatIf_House</i>. "
          "Changing the three input cells (rooms, LSTAT, PTRATIO) recalculates the predicted price, "
          "a price band, a confidence-style range and an affordability flag. The sheet also contains "
          "a Goal Seek target, five saved scenarios, one- and two-way sensitivity tables and a "
          "5,000-run Monte Carlo simulation."),
        p("8.1 Scenarios", "H2x"),
    ]
    rows = [["Scenario", "Rooms", "LSTAT", "PTRATIO", "Predicted price"]]
    scen = H["scenarios"]
    rows += [
        ["Base case (averages)", "6.28", "12.65", "18.46", money(scen["Base case (averages)"])],
        ["Optimistic (7.0 rooms, low LSTAT)", "7.00", "5.00", "18.46", money(scen["Optimistic (7.0 rooms, low LSTAT)"])],
        ["Pessimistic (5.0 rooms, high LSTAT)", "5.00", "25.00", "18.46", money(scen["Pessimistic (5.0 rooms, high LSTAT)"])],
        ["Large home (7.5 rooms)", "7.50", "12.65", "18.46", money(scen["Large home (7.5 rooms)"])],
        ["High poverty area (LSTAT 30)", "6.28", "30.00", "18.46", money(scen["High poverty area (LSTAT 30)"])],
        ["High pupil-teacher ratio (22)", "6.28", "12.65", "22.00", money(scen["High pupil-teacher ratio (22)"])],
    ]
    story.append(table(rows, [58 * mm, 20 * mm, 20 * mm, 22 * mm, 45 * mm], align_right_from=1))
    story += [
        Spacer(1, 4 * mm),
        p("8.2 Monte Carlo simulation", "H2x"),
        p(f"To move beyond point estimates, the model simulates {MC['n']:,} homes by drawing rooms, "
          f"LSTAT and PTRATIO from their observed distributions. The simulated average price is "
          f"<b>{money(MC['mean'])}</b> (median {money(MC['median'])}; standard deviation "
          f"{num(MC['sd'], 2)}). The 5th to 95th percentile range is "
          f"{money(MC['p05'])} to {money(MC['p95'])}."),
    ]
    story.append(table([
        ["Metric", "Value", "Interpretation"],
        ["Probability price > $25k", pct(MC["prob_above_25"]), "Just over one home in three"],
        ["Probability price > $30k", pct(MC["prob_above_30"]), "Premium segment"],
        ["Probability price < $15k", pct(MC["prob_below_15"]), "Affordability risk"],
        ["Median simulated price", money(MC["median"]), "Typical outcome"],
        ["90% simulated range", f"{money(MC['p05'])} - {money(MC['p95'])}", "Uncertainty band"],
    ], [52 * mm, 38 * mm, 75 * mm], align_right_from=1))
    story += [
        Spacer(1, 4 * mm),
        p("The simulation confirms that the single-point prediction understates uncertainty: even "
          "around the average home, outcomes span roughly $8k to $38k. That range is the right frame "
          "for an affordability or investment conversation."),
    ]
    story.append(KeepTogether([
        chart("house_sensitivity.png", 118 * mm),
        p("One-way sensitivity of predicted price to rooms (left) and low-income share (right); "
          "PTRATIO held at its average.", "Smallx"),
    ]))
    story.append(PageBreak())

    # --- Excel techniques ---------------------------------------------
    story += [
        p("9. Excel techniques demonstrated", "H1x"),
        p("The workbook is not a set of static outputs. Every table is built with live formulas, "
          "and <i>19_Excel_Skills</i> isolates each function with a working example and a note on "
          "where it is used."),
    ]
    story.append(table([
        ["Area", "Functions and features", "Applied in"],
        ["Logical", "IF, nested IF, IFS, AND, OR, NOT, SWITCH, CHOOSE, IFERROR, ISERROR, ISBLANK, ISNUMBER",
         "Cleaning flags, pass/fail bands, dashboard logic"],
        ["Lookup", "VLOOKUP, HLOOKUP, XLOOKUP, INDEX + MATCH, INDIRECT, OFFSET",
         "Label mapping, segment lookups, dynamic references"],
        ["Aggregation", "SUM, SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT, AVERAGE, STDEV, CORREL",
         "Pivot-style dashboards and statistical sheets"],
        ["Text cleaning", "TRIM, CLEAN, SUBSTITUTE, PROPER, VALUE, TEXT, LEN",
         "Sentiment label mapping, state and plan standardisation"],
        ["Analysis", "PivotTables, PivotCharts, native charts, conditional formatting, data validation",
         "10-13 pivot sheets, 01_Dashboard"],
        ["Modelling", "Goal Seek, scenario table, one- and two-way sensitivity, Monte Carlo",
         "18_WhatIf_House"],
        ["Integrity", "Full recalculation, error scanning, key-cell checks, formula seeding",
         "scripts/05_verify_workbook.py"],
    ], [26 * mm, 92 * mm, 47 * mm]))
    story += [
        Spacer(1, 5 * mm),
        p("9.1 Workbook design", "H2x"),
    ]
    story += bullets([
        "A single colour system runs through all 21 sheets: navy for structure, teal for analysis, "
        "gold for key metrics, green/red for positive/negative findings.",
        "The cover and Read Me sheets explain the tour, refresh steps, colour legend, data sources "
        "and submission checklist, so the file can be reviewed without a separate manual.",
        "Every dashboard KPI is a formula pointing at the data sheets - no hard-coded numbers.",
        "The PivotTables use a shared cache, so Data > Refresh All updates all nine summaries at once.",
        "The workbook is set to automatic calculation and the verification script confirms there are "
        "no error cells after a full rebuild.",
    ])
    story.append(PageBreak())

    # --- Conclusion ----------------------------------------------------
    story += [
        p("10. Conclusion and recommendations", "H1x"),
        p("Across four very different datasets, the same discipline holds: clean the data first, "
          "make the analysis auditable, and translate the statistics into a decision. The headlines "
          "are clear."),
    ]
    story += bullets([
        "<b>Churn is concentrated, not random.</b> International-plan customers, frequent callers "
        "and high-value customers account for a disproportionate share of losses. A targeted "
        "retention programme aimed at these three groups would address most of the 483 churned "
        "customers.",
        "<b>Sentiment is balanced but engagement is not.</b> Positive posts dominate volume (61.1%) "
        "and attract the most engagement; negative posts are fewer but still represent 191 "
        "conversations worth monitoring.",
        "<b>House prices are explainable.</b> Rooms, low-income share and pupil-teacher ratio explain "
        "two-thirds of the variation, and the what-if model turns that into a usable planning tool.",
        "<b>Species differences are unambiguous.</b> Petal length alone explains 94% of the variance "
        "between iris species, and every pairwise comparison survives Bonferroni correction.",
        "<b>Reproducibility is part of the deliverable.</b> The scripts rebuild the cleaned data, "
        "charts, workbook and this report from the raw files, and the verification step checks the "
        "result automatically.",
    ])
    story += [
        Spacer(1, 4 * mm),
        p("10.1 Limitations", "H2x"),
        p("The churn data is observational, so the risk ratios are associations rather than causal "
          "effects. The house regression uses only three predictors and shows positive "
          "autocorrelation; a spatial model or a richer feature set would improve it. Sentiment "
          "labels come from a supplied emotion column rather than a trained NLP model, so they "
          "inherit the source's judgement. The Monte Carlo simulation assumes the three inputs are "
          "independent, which is a simplification."),
        p("10.2 Next steps", "H2x"),
        p("A natural extension is to add a logistic regression for churn and a time-based holdout "
          "for the house model, then connect the cleaned CSVs to Power Query so the workbook "
          "refreshes from source. The Google Sheets import pack provides a lightweight path for "
          "stakeholders who do not use Excel."),
        Spacer(1, 10 * mm),
        p("Prepared by Imaan Abrahams  |  Codveda Technology  |  04 December 2026", "Smallx"),
    ]
    story.append(PageBreak())

    # --- Appendix ------------------------------------------------------
    story += [
        p("Appendix A. Reproducibility", "H1x"),
        p("The repository contains the raw data, the cleaned data, every chart and the full script "
          "pipeline. From the project root:"),
    ]
    for line in CODE:
        story.append(Paragraph(
            f'<font face="Courier" size="8.6">{line}</font>',
            ParagraphStyle("code", parent=styles["Bodyx"], backColor=LIGHT,
                           borderPadding=3, leftIndent=4, spaceAfter=2)))
    story += [
        Spacer(1, 4 * mm),
        p("Appendix B. Workbook map", "H1x"),
    ]
    story.append(table([
        ["Sheets", "Contents"],
        ["00-01", "Cover and executive dashboard with KPI cards and four linked charts"],
        ["02-04", "Project brief and task coverage, data dictionary, cleaning log"],
        ["05-09", "Cleaned sentiment, label map, churn, house and iris data"],
        ["10-13", "Churn and sentiment formula dashboards plus native PivotTables and PivotCharts"],
        ["14-17", "Iris ANOVA, house regression, churn tests, sentiment tests"],
        ["18", "House price what-if calculator, Goal Seek, scenarios, sensitivity and Monte Carlo"],
        ["19-20", "Excel skills map and Read Me / submission guide"],
    ], [24 * mm, 141 * mm]))
    story += [
        Spacer(1, 4 * mm),
        p("Appendix C. Data sources", "H1x"),
        p("iris.csv (150 rows); house Prediction Data Set.csv (506 rows); Sentiment dataset.csv "
          "(732 rows); Churn Prediction Data (80% + 20%, 3,333 customers). All supplied as part of "
          "the Codveda assignment."),
    ]

    doc.build(story)
    print("Saved", PDF_PATH)


# ---------------------------------------------------------------------------
# DOCX
# ---------------------------------------------------------------------------
def build_docx() -> None:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt, RGBColor

    doc = Document()
    section = doc.sections[0]
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(6)
    for name, size, color in [("Heading 1", 17, NAVY), ("Heading 2", 13, TEAL),
                              ("Title", 30, NAVY)]:
        st = styles[name]
        st.font.name = "Calibri"
        st.font.size = Pt(size)
        st.font.color.rgb = RGBColor.from_string(color.hexval().replace("0x", "").upper())
        st.paragraph_format.space_before = Pt(10)
        st.paragraph_format.space_after = Pt(6)

    def add_para(text: str, bold_prefix: str | None = None, style: str | None = None):
        para = doc.add_paragraph(style=style)
        if bold_prefix:
            run = para.add_run(bold_prefix)
            run.bold = True
        para.add_run(text)
        return para

    def add_table(rows: list[list[str]], header: bool = True):
        table = doc.add_table(rows=len(rows), cols=len(rows[0]))
        table.style = "Light Grid Accent 1"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                cell = table.cell(r, c)
                cell.text = ""
                run = cell.paragraphs[0].add_run(str(value))
                run.font.size = Pt(8.6)
                if header and r == 0:
                    run.bold = True
        doc.add_paragraph()

    def add_image(name: str, width: float = 6.1):
        path = CHARTS / name
        with PILImage.open(path) as im:
            w, h = im.size
        doc.add_picture(str(path), width=Inches(width))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Cover
    title = doc.add_paragraph(style="Title")
    title.add_run("Advanced Excel & Data Analysis")
    doc.add_paragraph("Four real datasets, cleaned and analysed end to end in Excel")
    doc.add_paragraph("Codveda Technology - Advanced Excel & Data Analysis Internship")
    doc.add_paragraph("Prepared by Imaan Abrahams  |  04 December 2026")
    doc.add_paragraph()
    add_table([
        ["Records analysed", "Datasets", "PivotTables", "Workbook sheets"],
        ["4,696", "4", "9", "21"],
    ])
    doc.add_page_break()

    doc.add_heading("1. Executive summary", level=1)
    add_para("The brief asked for two tasks from a menu of data-cleaning, PivotTable and statistical "
             "analysis exercises. This submission completes all three Level 2 tasks and adds the "
             "Level 3 what-if bonus, using four supplied datasets: Iris, Boston house prices, "
             "social-media sentiment and customer churn.")
    add_table([
        ["Churn rate", "House model R2", "Iris ANOVA eta2", "Positive sentiment"],
        ["14.49%", "0.679", "0.940", "61.1%"],
    ])
    for text in [
        "Data preparation (Level 2, Task 1): 4,696 clean records across four datasets, with 22 "
        "duplicate sentiment posts and 3 duplicate iris rows removed, headers repaired, types "
        "coerced and 30+ engineered fields added.",
        "PivotTable analysis (Level 2, Task 2): nine native Excel PivotTables and nine PivotCharts "
        "summarise churn by plan, service calls, voice mail, state and customer value, and sentiment "
        "by polarity, platform, country and year.",
        "Statistical analysis (Level 2, Task 3): descriptive statistics, correlation matrices, "
        "one-way ANOVA, pairwise tests, chi-square, Kruskal-Wallis, Spearman correlation and "
        "multiple regression with VIF diagnostics.",
        "What-if modelling (Level 3, bonus): a live calculator, Goal Seek setup, five scenarios, "
        "one- and two-way sensitivity tables and a 5,000-run Monte Carlo simulation.",
        "Business headlines: international-plan customers churn at 42.4% versus 11.5% (3.7x risk); "
        "customers who call support four or more times churn at 51.7%; sentiment is evenly spread "
        "across platforms (p = 0.88); each extra room adds about $4,515 to predicted house value.",
    ]:
        doc.add_paragraph(text, style="List Bullet")

    doc.add_heading("2. Scope and task coverage", level=1)
    add_table([
        ["Task", "Requirement", "Where it is delivered"],
        ["Level 2 - 1", "Data cleaning and preparation", "04_Cleaning_Log, 05-09 data sheets"],
        ["Level 2 - 2", "PivotTables and dashboard", "10-13 pivot sheets, 01_Dashboard"],
        ["Level 2 - 3", "Statistical analysis", "14-17 statistics sheets, this report"],
        ["Level 3 - 3 (bonus)", "What-if analysis", "18_WhatIf_House"],
    ])
    doc.add_heading("2.1 Deliverables", level=2)
    for text in [
        "Codveda_Advanced_Excel_Data_Analysis.xlsx - 21-sheet workbook with real PivotTables, "
        "PivotCharts, native charts, formula dashboards and embedded images.",
        "Codveda_Advanced_Excel_Data_Analysis_Report.pdf / .docx - this written report.",
        "Google_Sheets_Import - clean import workbook, per-sheet CSVs and instructions.",
        "charts/ - 18 publication-quality PNGs used across the workbook and report.",
        "scripts/ - the full reproducible pipeline, from raw CSV to verified workbook.",
    ]:
        doc.add_paragraph(text, style="List Bullet")

    doc.add_heading("3. Data preparation", level=1)
    add_table([
        ["Dataset", "Raw rows", "Clean rows", "Main issues and actions"],
        ["Iris", "150", "147", "3 exact duplicates removed; species names standardised."],
        ["House prices", "506", "506", "Header row missing; 14 columns named; 16 ceiling cases flagged."],
        ["Sentiment", "732", "710", "22 duplicates removed; 191 labels mapped to 3 polarities."],
        ["Churn", "3,333", "3,333", "State and plan values standardised; 8 engineered fields added."],
    ])
    add_para("Engineered fields include polarity, engagement, post_year, service_call_band, "
             "high_value_customer, charges_band, price_band, room_band and petal_area.")

    doc.add_heading("4. Social-media sentiment", level=1)
    add_para(f"The cleaned file contains {S['rows_clean']} posts from 33 countries across Facebook, "
             f"Instagram and Twitter (2010-2023). The 191 raw emotion labels were mapped to three "
             f"polarities, with the lookup table kept on 06_Sentiment_Label_Map.")
    add_table([
        ["Polarity", "Posts", "Share", "Avg engagement", "Avg likes"],
        ["Positive", str(S["polarity_counts"]["Positive"]),
         pct(S["polarity_counts"]["Positive"] / S["rows_clean"]),
         num(S["avg_engagement"]["Positive"], 1), num(S["avg_likes"]["Positive"], 1)],
        ["Neutral", str(S["polarity_counts"]["Neutral"]),
         pct(S["polarity_counts"]["Neutral"] / S["rows_clean"]),
         num(S["avg_engagement"]["Neutral"], 1), num(S["avg_likes"]["Neutral"], 1)],
        ["Negative", str(S["polarity_counts"]["Negative"]),
         pct(S["polarity_counts"]["Negative"] / S["rows_clean"]),
         num(S["avg_engagement"]["Negative"], 1), num(S["avg_likes"]["Negative"], 1)],
    ])
    add_image("sentiment_polarity_donut.png", 4.6)
    add_para(f"A chi-square test of polarity against platform returns chi2 = "
             f"{num(S['chi_platform']['chi2'], 2)} with p = {S['chi_platform']['p']:.3f}, so the "
             f"sentiment mix does not differ by channel. Engagement falls from "
             f"{num(S['avg_engagement']['Positive'], 1)} for positive posts to "
             f"{num(S['avg_engagement']['Negative'], 1)} for negative posts (Kruskal-Wallis "
             f"H = {num(S['kruskal_engagement']['h'], 2)}, p < 0.001; Spearman rho = "
             f"{num(S['spearman_score_engagement']['rho'], 3)}).")

    doc.add_heading("5. Customer churn", level=1)
    plan_yes = C["by_international_plan"]["Yes"]
    plan_no = C["by_international_plan"]["No"]
    calls = C["by_service_call_band"]["4+"]
    calls_low = C["by_service_call_band"]["0-1"]
    vmail_yes = C["by_voice_mail_plan"]["Yes"]
    vmail_no = C["by_voice_mail_plan"]["No"]
    hv = C["high_value_churn"]["Yes"]
    hvn = C["high_value_churn"]["No"]
    add_para(f"Of {C['rows']:,} customers, {C['churned']} churned and {C['retained']:,} stayed. "
             f"Overall churn is {pct(C['churn_rate'], 2)} (95% CI {pct(C['churn_ci'][0], 2)} to "
             f"{pct(C['churn_ci'][1], 2)}).")
    add_table([
        ["Segment", "Customers", "Churned", "Churn rate", "Risk"],
        ["International plan - Yes", str(plan_yes["n"]), str(plan_yes["churned"]),
         pct(plan_yes["churn_rate"]), f"{plan_yes['churn_rate'] / plan_no['churn_rate']:.2f}x"],
        ["International plan - No", str(plan_no["n"]), str(plan_no["churned"]),
         pct(plan_no["churn_rate"]), "Baseline"],
        ["Service calls 4+", str(calls["n"]), str(calls["churned"]),
         pct(calls["churn_rate"]), f"{calls['churn_rate'] / calls_low['churn_rate']:.2f}x"],
        ["Voice mail - Yes", str(vmail_yes["n"]), str(vmail_yes["churned"]),
         pct(vmail_yes["churn_rate"]), "Protective"],
        ["Voice mail - No", str(vmail_no["n"]), str(vmail_no["churned"]),
         pct(vmail_no["churn_rate"]), "16.7%"],
        ["High-value - Yes", str(hv["n"]), str(hv["churned"]),
         pct(hv["churn_rate"]), f"{hv['churn_rate'] / hvn['churn_rate']:.2f}x"],
        ["High-value - No", str(hvn["n"]), str(hvn["churned"]),
         pct(hvn["churn_rate"]), "Baseline"],
    ])
    add_para("International-plan customers are the strongest single signal (3.7x risk), and "
             "frequent callers are a leading indicator (51.7% churn). The voice-mail plan is "
             "protective: subscribers churn at 8.7% versus 16.7% for non-subscribers. High-value "
             "customers churn at 29.3% versus 9.5%, concentrating revenue at risk in the premium "
             "segment.")
    add_image("churn_drivers.png", 6.1)
    doc.add_heading("5.1 Recommended actions", level=2)
    for text in [
        "Treat the international plan as a retention campaign: review minutes, roaming and support "
        "for this 323-customer group.",
        "Create a service-call trigger after the third contact; the 4+ group is 267 customers but "
        "accounts for 138 of 483 losses.",
        "Protect high-value customers with named account management and quarterly value reviews.",
        "Promote the voice-mail plan during onboarding, since subscribers churn materially less.",
    ]:
        doc.add_paragraph(text, style="List Bullet")

    doc.add_heading("6. House-price regression", level=1)
    add_para(f"The model explains {pct(REG['r2'])} of the variation in price (adjusted R2 "
             f"{pct(REG['adj_r2'])}; RSE {num(REG['rse'], 2)}; F = {num(REG['f'], 1)}, p < 0.001).")
    add_para("MEDV = 18.567 + 4.515 x RM - 0.572 x LSTAT - 0.931 x PTRATIO")
    add_table([["Term", "Coefficient", "Std error", "t", "p-value"]] + [
        ["Intercept" if coef["term"] == "intercept" else coef["term"].upper(),
         num(coef["coef"], 3), num(coef["se"], 3), num(coef["t"], 2),
         "< 0.001" if coef["p"] < 0.001 else f"{coef['p']:.3f}"]
        for coef in REG["coefficients"]
    ])
    add_para("Each extra room adds about $4,515; each extra point of low-income share removes "
             "about $572; each extra pupil per teacher removes about $931. VIFs are low (RM 1.65, "
             "LSTAT 1.68, PTRATIO 1.20), so multicollinearity is not a concern.")
    add_image("house_actual_vs_predicted.png", 5.6)
    add_image("house_residuals.png", 5.6)
    add_para(f"A 5,000-run Monte Carlo simulation gives a mean price of {money(MC['mean'])} and a "
             f"5th-95th percentile range of {money(MC['p05'])} to {money(MC['p95'])}. The "
             f"probability of a price above $25k is {pct(MC['prob_above_25'])}; below $15k, "
             f"{pct(MC['prob_below_15'])}.")

    doc.add_heading("7. Iris statistical analysis", level=1)
    add_para(f"A one-way ANOVA on petal length finds F = {num(I['anova_petal_length']['f'], 1)}, "
             f"p < 0.001, with eta2 = {num(I['anova_petal_length']['eta_squared'], 3)}: species "
             f"explains {pct(I['anova_petal_length']['eta_squared'])} of the variance. All three "
             f"pairwise t-tests survive Bonferroni correction.")
    add_table([
        ["Species", "n", "Petal length", "Petal width"],
        ["Setosa", str(I["descriptive_by_species"]["Setosa"]["n"]),
         num(I["descriptive_by_species"]["Setosa"]["petal_length"]["mean"], 2),
         num(I["descriptive_by_species"]["Setosa"]["petal_width"]["mean"], 2)],
        ["Versicolor", str(I["descriptive_by_species"]["Versicolor"]["n"]),
         num(I["descriptive_by_species"]["Versicolor"]["petal_length"]["mean"], 2),
         num(I["descriptive_by_species"]["Versicolor"]["petal_width"]["mean"], 2)],
        ["Virginica", str(I["descriptive_by_species"]["Virginica"]["n"]),
         num(I["descriptive_by_species"]["Virginica"]["petal_length"]["mean"], 2),
         num(I["descriptive_by_species"]["Virginica"]["petal_width"]["mean"], 2)],
    ])
    add_image("iris_boxplot.png", 5.6)

    doc.add_heading("8. What-if and scenario modelling", level=1)
    scen = H["scenarios"]
    add_para("The workbook turns the regression into a live calculator with Goal Seek, five saved "
             "scenarios, one- and two-way sensitivity tables and a 5,000-run Monte Carlo simulation.")
    add_table([["Scenario", "Predicted price"]] + [[k, money(v)] for k, v in scen.items()])
    add_image("house_sensitivity.png", 5.4)

    doc.add_heading("9. Excel techniques demonstrated", level=1)
    add_table([
        ["Area", "Functions and features"],
        ["Logical", "IF, nested IF, IFS, AND, OR, NOT, SWITCH, CHOOSE, IFERROR, ISERROR, ISBLANK, ISNUMBER"],
        ["Lookup", "VLOOKUP, HLOOKUP, XLOOKUP, INDEX + MATCH, INDIRECT, OFFSET"],
        ["Aggregation", "SUM, SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT, AVERAGE, STDEV, CORREL"],
        ["Text cleaning", "TRIM, CLEAN, SUBSTITUTE, PROPER, VALUE, TEXT, LEN"],
        ["Analysis", "PivotTables, PivotCharts, native charts, conditional formatting"],
        ["Modelling", "Goal Seek, scenario table, one- and two-way sensitivity, Monte Carlo"],
    ])

    doc.add_heading("10. Conclusion", level=1)
    for text in [
        "Churn is concentrated: international-plan customers, frequent callers and high-value "
        "customers account for a disproportionate share of losses.",
        "Sentiment is balanced but engagement is not: positive posts dominate volume and attract "
        "the most engagement, while 191 negative posts still warrant monitoring.",
        "House prices are explainable: rooms, low-income share and pupil-teacher ratio explain "
        "two-thirds of the variation, and the what-if model makes that usable.",
        "Species differences are unambiguous: petal length alone explains 94% of the variance.",
        "Reproducibility is part of the deliverable: the scripts rebuild every artefact and the "
        "verification step checks the result automatically.",
    ]:
        doc.add_paragraph(text, style="List Bullet")

    doc.add_heading("Appendix. Reproducibility", level=1)
    for line in CODE:
        para = doc.add_paragraph()
        run = para.add_run(line)
        run.font.name = "Consolas"
        run.font.size = Pt(9)

    doc.core_properties.title = "Codveda Advanced Excel & Data Analysis Report"
    doc.core_properties.author = "Imaan Abrahams"
    doc.save(str(DOCX_PATH))
    print("Saved", DOCX_PATH)


if __name__ == "__main__":
    DELIVERABLES.mkdir(parents=True, exist_ok=True)
    build_pdf()
    build_docx()
