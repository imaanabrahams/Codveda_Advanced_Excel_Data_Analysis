"""
Codveda Advanced Excel & Data Analysis Internship
Step 4 - Add real Excel PivotTables and PivotCharts with Excel COM.

Run after scripts/03_build_excel.py:
    python scripts/04_add_pivots.py

Requires Microsoft Excel installed (uses win32com).
"""

from pathlib import Path

import win32com.client as win32

PROJECT = Path(__file__).resolve().parents[1]
WORKBOOK = PROJECT / "deliverables" / "Codveda_Advanced_Excel_Data_Analysis.xlsx"

XL_ROW_FIELD = 1
XL_COLUMN_FIELD = 2
XL_COUNT = -4112
XL_AVERAGE = -4106
XL_SUM = -4157
XL_COLUMN_CLUSTERED = 51
XL_COLUMN_STACKED = 52
XL_BAR_CLUSTERED = 57


def clear_body(ws, first_row=4):
    last_row = ws.UsedRange.Rows.Count + ws.UsedRange.Row + 5
    ws.Range(f"A{first_row}:Z{max(last_row, 120)}").Clear()


def localize_format(xl, number_format):
    """Return a number format that Excel accepts in the current UI locale.

    PivotField.NumberFormat is locale-sensitive: on a comma-decimal machine a
    literal "0.0%" is parsed as a grouping pattern and shows 1.4% instead of
    14.5%. Swapping the separator characters keeps the on-screen result correct.
    """
    if xl.DecimalSeparator == ".":
        return number_format
    return number_format.translate(str.maketrans({",": ".", ".": ","}))


def add_pivot(xl, cache, ws, anchor, name, rows, values, columns=None, filters=None):
    """Create a PivotTable and return the PivotTable object.

    values: list of (field, caption, function, number_format)
    """
    cell = ws.Range(anchor)
    dest = f"'{ws.Name}'!R{cell.Row}C{cell.Column}"
    pt = cache.CreatePivotTable(TableDestination=dest, TableName=name)

    for field in rows:
        pt.PivotFields(field).Orientation = XL_ROW_FIELD
    if columns:
        for field in columns:
            pt.PivotFields(field).Orientation = XL_COLUMN_FIELD
    if filters:
        for field in filters:
            pt.PivotFields(field).Orientation = 3  # xlPageField

    for field, caption, function, number_format in values:
        data_field = pt.AddDataField(pt.PivotFields(field), caption, function)
        data_field.NumberFormat = localize_format(xl, number_format)

    pt.TableStyle2 = "Pivot Style Medium 9"
    # Tabular layout reads best for single-axis summaries; compact layout avoids
    # the extra "Values" header row on cross-tabs with a column field.
    pt.RowAxisLayout(0 if columns else 1)
    pt.RepeatAllLabels(2)
    return pt


def add_chart(ws, anchor, pt, title, chart_type=XL_COLUMN_CLUSTERED, width=430, height=240):
    cell = ws.Range(anchor)
    shape = ws.Shapes.AddChart2(251, chart_type, cell.Left, cell.Top, width, height)
    chart = shape.Chart
    chart.SetSourceData(pt.TableRange1)
    chart.HasTitle = True
    chart.ChartTitle.Text = title
    chart.ChartTitle.Font.Size = 11
    chart.ChartTitle.Font.Bold = True
    chart.ChartTitle.Font.Color = 0x3A1F0B  # navy (BGR)
    chart.HasLegend = False
    # Do not set chart.PlotBy here: on a chart sourced from a PivotTable range,
    # Excel reacts by transposing the PivotTable itself (rows <-> columns).
    return chart


def build_churn_pivots(wb, xl):
    ws = wb.Worksheets("11_Churn_PivotTables")
    if ws.PivotTables().Count:
        raise SystemExit("Churn pivot sheet already has PivotTables. Re-run scripts/03_build_excel.py first.")
    ws.Activate()
    clear_body(ws)
    cache = wb.PivotCaches().Create(
        SourceType=1,
        SourceData="'07_Churn_Data'!R1C1:R3334C28",
    )

    # 1. International plan
    pt1 = add_pivot(
        xl, cache, ws, "A5", "ptChurnPlan",
        rows=["international_plan"],
        values=[
            ("churn", "Customers", XL_COUNT, "# ##0"),
            ("churn", "Churn rate", XL_AVERAGE, "0.0%"),
        ],
    )
    add_chart(ws, "F5", pt1, "Churn rate by international plan")

    # 2. Service-call band
    pt2 = add_pivot(
        xl, cache, ws, "A21", "ptChurnService",
        rows=["service_call_band"],
        values=[
            ("churn", "Customers", XL_COUNT, "# ##0"),
            ("churn", "Churn rate", XL_AVERAGE, "0.0%"),
        ],
    )
    add_chart(ws, "F21", pt2, "Churn rate by customer service calls")

    # 3. Voice mail plan
    pt3 = add_pivot(
        xl, cache, ws, "A37", "ptChurnVmail",
        rows=["voice_mail_plan"],
        values=[
            ("churn", "Customers", XL_COUNT, "# ##0"),
            ("churn", "Churn rate", XL_AVERAGE, "0.0%"),
        ],
    )
    add_chart(ws, "F37", pt3, "Churn rate by voice mail plan")

    # 4. State table
    pt4 = add_pivot(
        xl, cache, ws, "A53", "ptChurnState",
        rows=["state"],
        values=[
            ("churn", "Customers", XL_COUNT, "# ##0"),
            ("churn", "Churn rate", XL_AVERAGE, "0.0%"),
        ],
    )
    # Sort states by churn rate, highest first
    try:
        pt4.PivotFields("state").AutoSort(2, "Churn rate")
    except Exception:
        pass
    add_chart(ws, "F53", pt4, "Churn rate by state", width=430, height=360)

    # 5. High-value customers (below the 51-row state table)
    pt5 = add_pivot(
        xl, cache, ws, "A110", "ptChurnValue",
        rows=["high_value_customer"],
        values=[
            ("churn", "Customers", XL_COUNT, "# ##0"),
            ("churn", "Churn rate", XL_AVERAGE, "0.0%"),
        ],
    )
    add_chart(ws, "F110", pt5, "Churn rate: high-value vs other customers")

    print("Churn PivotTables created:", ws.PivotTables().Count)
    return ws


def build_sentiment_pivots(wb, xl):
    ws = wb.Worksheets("13_Sentiment_PivotTables")
    if ws.PivotTables().Count:
        raise SystemExit("Sentiment pivot sheet already has PivotTables. Re-run scripts/03_build_excel.py first.")
    ws.Activate()
    clear_body(ws)
    cache = wb.PivotCaches().Create(
        SourceType=1,
        SourceData="'05_Sentiment_Data'!R1C1:R711C21",
    )

    # 1. Polarity
    pt1 = add_pivot(
        xl, cache, ws, "A5", "ptSentPolarity",
        rows=["polarity"],
        values=[
            ("text", "Posts", XL_COUNT, "# ##0"),
            ("engagement", "Avg engagement", XL_AVERAGE, "# ##0.0"),
        ],
    )
    add_chart(ws, "F5", pt1, "Posts and average engagement by polarity")

    # 2. Platform x polarity
    pt2 = add_pivot(
        xl, cache, ws, "A22", "ptSentPlatform",
        rows=["platform"],
        columns=["polarity"],
        values=[("text", "Posts", XL_COUNT, "# ##0")],
    )
    add_chart(ws, "F22", pt2, "Sentiment mix by platform", XL_COLUMN_STACKED)

    # 3. Country
    pt3 = add_pivot(
        xl, cache, ws, "A40", "ptSentCountry",
        rows=["country"],
        values=[
            ("text", "Posts", XL_COUNT, "# ##0"),
            ("engagement", "Avg engagement", XL_AVERAGE, "# ##0.0"),
        ],
    )
    try:
        pt3.PivotFields("country").AutoSort(2, "Posts")
    except Exception:
        pass
    add_chart(ws, "F40", pt3, "Posts by country", width=430, height=330)

    # 4. Year x polarity (below the 33-row country table)
    pt4 = add_pivot(
        xl, cache, ws, "A80", "ptSentYear",
        rows=["year"],
        columns=["polarity"],
        values=[("text", "Posts", XL_COUNT, "# ##0")],
    )
    add_chart(ws, "F80", pt4, "Sentiment mix over time", XL_COLUMN_STACKED)

    print("Sentiment PivotTables created:", ws.PivotTables().Count)
    return ws


def main():
    if not WORKBOOK.exists():
        raise SystemExit(f"Workbook not found: {WORKBOOK}\nRun scripts/03_build_excel.py first.")

    print("Opening", WORKBOOK)
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.AskToUpdateLinks = False
    xl.EnableEvents = False
    try:
        wb = xl.Workbooks.Open(str(WORKBOOK))
        build_churn_pivots(wb, xl)
        build_sentiment_pivots(wb, xl)
        wb.Worksheets("01_Dashboard").Activate()
        wb.Application.CalculateFullRebuild()
        wb.Save()
        print("Saved", WORKBOOK)
        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()


if __name__ == "__main__":
    main()

