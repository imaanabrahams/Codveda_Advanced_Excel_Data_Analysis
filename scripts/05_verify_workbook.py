"""Open the finished workbook, recalculate, and report any formula errors."""
from pathlib import Path
import win32com.client as win32

PROJECT = Path(__file__).resolve().parents[1]
WORKBOOK = PROJECT / "deliverables" / "Codveda_Advanced_Excel_Data_Analysis.xlsx"

xl = win32.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
xl.AskToUpdateLinks = False
try:
    wb = xl.Workbooks.Open(str(WORKBOOK))
    xl.CalculateFullRebuild()
    print("Sheets:", wb.Worksheets.Count)
    for idx in range(1, wb.Worksheets.Count + 1):
        ws = wb.Worksheets(idx)
        errors = 0
        samples = []
        ur = ws.UsedRange
        for row in range(1, min(ur.Rows.Count, 120) + 1):
            for col in range(1, min(ur.Columns.Count, 30) + 1):
                try:
                    v = ws.Cells(row, col).Value
                except Exception:
                    continue
                if isinstance(v, int) and v in (-2146826281, -2146826246, -2146826259, -2146826252,
                                                 -2146826288, -2146826254, -2146826273, -2146826253):
                    errors += 1
                    if len(samples) < 3:
                        samples.append(f"{ws.Cells(row, col).Address}: {ws.Cells(row, col).Formula}")
        status = "OK" if errors == 0 else f"{errors} ERRORS {samples}"
        print(f"  {ws.Name:30s} rows={ur.Rows.Count:5d} {status}")

    print("\nKey values")
    dash = wb.Worksheets("01_Dashboard")
    for addr in ["B6", "E6", "H6", "K6"]:
        print(" ", addr, dash.Range(addr).Value)
    print("  churn dashboard D7", wb.Worksheets("10_Churn_Pivot_Dashboard").Range("D7").Value)
    print("  iris F22", wb.Worksheets("14_Stats_Iris").Range("F22").Value)
    print("  house predict B11", wb.Worksheets("18_WhatIf_House").Range("B11").Value)
    print("  skills IFS D13", wb.Worksheets("19_Excel_Skills").Range("D13").Value)

    for name in ["11_Churn_PivotTables", "13_Sentiment_PivotTables"]:
        ws = wb.Worksheets(name)
        print(f"\n{name}: {ws.PivotTables().Count} pivot tables")
        for i in range(1, ws.PivotTables().Count + 1):
            pt = ws.PivotTables(i)
            print("  ", pt.Name, "|", pt.TableRange1.Address)
    wb.Close(SaveChanges=False)
finally:
    xl.Quit()
