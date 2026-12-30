"""Polish all delivered Excel workbooks for readability without altering data or PivotTables.

Rewrites only <cols>, header-row cell styles and header-row heights inside worksheet XML so
native PivotTables, PivotCharts, Excel Tables, formulas, images and styles remain untouched.
"""

import re
import shutil
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

ROOT = Path(__file__).resolve().parents[1]

WORKBOOKS = [
    ROOT / "deliverables" / "Codveda_Advanced_Excel_Data_Analysis.xlsx",
    ROOT / "deliverables" / "Submission_By_Level" / "Level_2_Advanced_Excel_Data_Analysis.xlsx",
    ROOT / "deliverables" / "Submission_By_Level" / "Level_3_Bonus_WhatIf_Analysis.xlsx",
    ROOT / "deliverables" / "Google_Sheets_Import" / "Google_Sheets_Import.xlsx",
]

HEADER_XF = "3"
HEADER_ROWS = {
    "05_Sentiment_Data": 1,
    "06_Sentiment_Label_Map": 4,
    "07_Churn_Data": 1,
    "08_House_Data": 1,
    "09_Iris_Data": 1,
    "Sentiment_Data": 1,
    "Sentiment_Label_Map": 1,
    "Churn_Data": 1,
    "House_Data": 1,
    "Iris_Data": 1,
    "Executive_Summary": 1,
    "Churn_Summary": 1,
    "Sentiment_Summary": 1,
    "House_Model": 1,
    "Iris_Stats": 1,
    "README": 1,
}


def cell_text(value, cap=60):
    if value is None:
        return ""
    if isinstance(value, float):
        text = f"{value:.4f}".rstrip("0").rstrip(".")
        if not text or text == "-0":
            text = "0"
    else:
        text = str(value).replace("\r", " ").replace("\n", " ")
    return text[:cap]


def existing_col_attrs(xml):
    attrs = {}
    match = re.search(r"<cols>(.*?)</cols>", xml, re.S)
    if not match:
        return attrs
    for col in re.findall(r"<col ([^>]+)/>", match.group(1)):
        style = re.search(r'\bstyle="(\d+)"', col)
        if not style:
            continue
        for idx in range(int(re.search(r'\bmin="(\d+)"', col).group(1)),
                         int(re.search(r'\bmax="(\d+)"', col).group(1)) + 1):
            attrs[idx] = style.group(1)
    return attrs


def compute_widths(ws, header_row):
    max_col = ws.max_column
    covered = set()
    for rng in ws.merged_cells.ranges:
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                if (r, c) != (rng.min_row, rng.min_col):
                    covered.add((r, c))

    widths = {}
    for c in range(1, max_col + 1):
        header_len = 0
        sample_len = 0
        has_value = False
        for r in range(1, min(ws.max_row, 400) + 1):
            if (r, c) in covered:
                continue
            value = ws.cell(r, c).value
            if value is None:
                continue
            has_value = True
            length = len(cell_text(value))
            if header_row and r == header_row:
                header_len = max(header_len, length)
            else:
                sample_len = max(sample_len, length)

        if not has_value:
            widths[c] = 2.7
            continue

        desired = max(header_len + 3, min(sample_len + 2, 46), 12)
        desired = min(desired, 52)
        existing = ws.column_dimensions[get_column_letter(c)].width
        if existing is not None and existing > desired:
            desired = existing
        widths[c] = round(desired, 2)

    for rng in ws.merged_cells.ranges:
        if rng.max_col <= rng.min_col:
            continue
        text = cell_text(ws.cell(rng.min_row, rng.min_col).value, cap=140)
        if not text or "\n" in text:
            continue
        cols = list(range(rng.min_col, rng.max_col + 1))
        usable = [c for c in cols if widths[c] > 4]
        if not usable:
            continue
        needed = min(len(text) + 3, 110)
        current = sum(widths[c] for c in usable)
        if needed > current:
            add = (needed - current) / len(usable)
            for c in usable:
                widths[c] = round(min(widths[c] + add, 55), 2)

    return widths


def build_cols_xml(widths, style_attrs):
    parts = []
    for c, w in sorted(widths.items()):
        style = f' style="{style_attrs[c]}"' if c in style_attrs else ""
        parts.append(f'<col min="{c}" max="{c}" width="{w:.2f}"{style} customWidth="1"/>')
    return "<cols>" + "".join(parts) + "</cols>"


def patch_header_row(xml, header_row, max_col):
    pattern = re.compile(r'(<row r="' + str(header_row) + r'"[^>]*)(>.*?</row>)', re.S)
    match = pattern.search(xml)
    if not match:
        return xml
    row_start, row_body = match.group(1), match.group(2)
    if 'ht="' not in row_start:
        row_start += ' ht="32" customHeight="1"'
    else:
        row_start = re.sub(r'ht="[\d.]+"', 'ht="32"', row_start)
        if "customHeight" not in row_start:
            row_start += ' customHeight="1"'

    def style_cell(cell_match):
        tag = cell_match.group(0)
        col = column_index_from_string(re.search(r'\br="([A-Z]+)', tag).group(1))
        if col > max_col:
            return tag
        if re.search(r'\bs="\d+"', tag):
            return re.sub(r'\bs="\d+"', f's="{HEADER_XF}"', tag, count=1)
        return tag.replace("<c ", f'<c s="{HEADER_XF}" ', 1)

    row_body = re.sub(r"<c\b[^>]*>", style_cell, row_body)
    return xml[:match.start()] + row_start + row_body + xml[match.end():]


def polish_workbook(path):
    wb = openpyxl.load_workbook(path)
    sheet_order = wb.sheetnames
    info = {}
    for sheet_name in sheet_order:
        info[sheet_name] = {
            "max_col": wb[sheet_name].max_column,
            "widths": compute_widths(wb[sheet_name], HEADER_ROWS.get(sheet_name)),
        }
    wb.close()

    target = path.with_suffix(".xlsx.tmp")
    with zipfile.ZipFile(path, "r") as src, zipfile.ZipFile(target, "w") as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                sheet_num = int(re.search(r"sheet(\d+)\.xml", item.filename).group(1))
                sheet_name = sheet_order[sheet_num - 1]
                details = info[sheet_name]
                xml = data.decode("utf-8")
                style_attrs = existing_col_attrs(xml)
                cols_xml = build_cols_xml(details["widths"], style_attrs)
                if re.search(r"<cols>.*?</cols>", xml, re.S):
                    xml = re.sub(r"<cols>.*?</cols>", lambda _: cols_xml, xml, count=1, flags=re.S)
                else:
                    xml = re.sub(r"(<sheetFormatPr[^>]*/>)", r"\1" + cols_xml, xml, count=1)
                header_row = HEADER_ROWS.get(sheet_name)
                if header_row:
                    xml = patch_header_row(xml, header_row, details["max_col"])
                data = xml.encode("utf-8")
            dst.writestr(item, data, compress_type=item.compress_type)
    shutil.move(str(target), str(path))
    return len(sheet_order)


def main():
    for path in WORKBOOKS:
        count = polish_workbook(path)
        try:
            label = str(path.relative_to(ROOT))
        except ValueError:
            label = str(path)
        print(f"Polished {label} ({count} sheets)")
    print("All Excel deliverables now have explicit column widths and styled headers.")


if __name__ == "__main__":
    main()
