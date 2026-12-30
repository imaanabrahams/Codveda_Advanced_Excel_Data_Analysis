"""Verify the showcase website, per-task documentation, charts and deliverables.

Uses only the Python standard library so it can run on any machine.
"""

import csv
import http.server
import json
import re
import socketserver
import subprocess
import sys
import threading
import urllib.parse
import urllib.request
import zipfile
from html.parser import HTMLParser
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
METRICS = ROOT / "report_assets" / "metrics.json"


class LinkParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.links = []
        self.ids = set()
        self.images = []

    def handle_starttag(self, tag, attrs):
        attr = dict(attrs)
        if "id" in attr:
            self.ids.add(attr["id"])
        if tag in ("a", "link", "script", "img"):
            value = attr.get("href") or attr.get("src") or ""
            if value.strip():
                self.links.append((tag, value.strip()))
        if tag == "img":
            self.images.append(attr.get("src", ""))


def check(condition, message, failures):
    if not condition:
        failures.append(message)


def resolve_relative(doc, target):
    target = target.split("#", 1)[0].split("?", 1)[0].strip()
    if not target or target.startswith(("http://", "https://", "mailto:", "//")):
        return None
    return (doc.parent / target).resolve()


def verify_html(doc, failures):
    parser = LinkParser()
    parser.feed(doc.read_text(encoding="utf-8"))
    for tag, value in parser.links:
        path = resolve_relative(doc, value)
        if path is None:
            continue
        check(path.exists(), f"{doc.relative_to(ROOT)}: missing {tag} target '{value}'", failures)
    return parser


def verify_markdown(doc, failures):
    text = doc.read_text(encoding="utf-8")
    for match in re.finditer(r"\[[^\]]+\]\(([^)]+)\)", text):
        target = match.group(1).strip().strip("<>")
        path = resolve_relative(doc, target)
        if path is None:
            continue
        check(path.exists(), f"{doc.relative_to(ROOT)}: missing link target '{target}'", failures)


def verify_http(targets, failures):
    class QuietHandler(http.server.SimpleHTTPRequestHandler):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, directory=str(ROOT), **kwargs)

        def log_message(self, *args):
            pass

    httpd = socketserver.TCPServer(("127.0.0.1", 0), QuietHandler)
    port = httpd.server_address[1]
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    try:
        base = f"http://127.0.0.1:{port}/"
        res = urllib.request.urlopen(base + "index.html", timeout=5)
        page = res.read()
        check(res.status == 200 and b"Advanced Excel" in page,
              "HTTP serve of index.html failed", failures)
        for target in targets:
            url = base + urllib.parse.quote(target.lstrip("/"))
            try:
                response = urllib.request.urlopen(url, timeout=5)
                response.read()
                check(response.status == 200, f"HTTP {response.status} for {target}", failures)
            except Exception as exc:
                failures.append(f"HTTP request failed for {target}: {exc}")
        return 1 + len(targets)
    finally:
        httpd.shutdown()
        httpd.server_close()


def verify_excel_readability(failures):
    paths = [
        ROOT / "deliverables" / "Codveda_Advanced_Excel_Data_Analysis.xlsx",
        ROOT / "deliverables" / "Submission_By_Level" / "Level_2_Advanced_Excel_Data_Analysis.xlsx",
        ROOT / "deliverables" / "Submission_By_Level" / "Level_3_Bonus_WhatIf_Analysis.xlsx",
        ROOT / "deliverables" / "Google_Sheets_Import" / "Google_Sheets_Import.xlsx",
    ]
    header_rows = {
        "05_Sentiment_Data": 1, "06_Sentiment_Label_Map": 4, "07_Churn_Data": 1,
        "08_House_Data": 1, "09_Iris_Data": 1, "Sentiment_Data": 1,
        "Sentiment_Label_Map": 1, "Churn_Data": 1, "House_Data": 1,
        "Iris_Data": 1, "Executive_Summary": 1, "Churn_Summary": 1,
        "Sentiment_Summary": 1, "House_Model": 1, "Iris_Stats": 1, "README": 1,
    }
    checks = 0
    for path in paths:
        if not path.exists():
            continue
        wb = openpyxl.load_workbook(path)
        with zipfile.ZipFile(path) as zf:
            pivots = [n for n in zf.namelist() if n.startswith("xl/pivotTables/pivotTable") and n.endswith(".xml")]
        if path.name != "Google_Sheets_Import.xlsx":
            check(len(pivots) == 9, f"{path.name}: expected 9 PivotTables, found {len(pivots)}", failures)
            checks += 1
        for ws in wb.worksheets:
            missing = [c for c in range(1, ws.max_column + 1)
                       if ws.column_dimensions[get_column_letter(c)].width is None]
            check(not missing, f"{path.name} / {ws.title}: missing explicit widths for columns {missing}", failures)
            checks += 1
            hr = header_rows.get(ws.title)
            if hr:
                height = ws.row_dimensions[hr].height or 0
                check(height >= 30, f"{path.name} / {ws.title}: header row {hr} height {height} < 30", failures)
                checks += 1
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(hr, c)
                    if cell.value is None:
                        continue
                    check(bool(cell.font.b) and cell.fill.fgColor.rgb not in (None, "00000000"),
                          f"{path.name} / {ws.title}!{cell.coordinate}: header not styled", failures)
                    checks += 1
        wb.close()
    return checks


def verify_csv_cleanliness(failures):
    csv_files = sorted(ROOT.rglob("*.csv"))
    check(len(csv_files) == 35, f"Expected 35 clean CSV files, found {len(csv_files)}", failures)
    checks = 1
    gs_csv = sorted((ROOT / "deliverables" / "Google_Sheets_Import" / "csv").glob("*.csv"))
    check(len(gs_csv) == 25, f"Expected 25 Google Sheets CSV tables, found {len(gs_csv)}", failures)
    checks += 1
    for path in csv_files:
        raw = path.read_bytes()
        check(raw.startswith(b"\xef\xbb\xbf"), f"{path.name}: missing UTF-8 BOM", failures)
        check(raw.count(b"\r\n") == raw.count(b"\n") and b"\r\n" in raw,
              f"{path.name}: line endings must be CRLF", failures)
        rows = list(csv.reader(raw.decode("utf-8-sig").splitlines()))
        check(bool(rows) and bool(rows[0]), f"{path.name}: missing header row", failures)
        checks += 2
        if not rows:
            continue
        header = rows[0]
        check(all(re.fullmatch(r"[a-z0-9_]+", h) for h in header),
              f"{path.name}: headers must be snake_case: {header}", failures)
        check(len(set(header)) == len(header), f"{path.name}: duplicate headers", failures)
        check(len(rows) > 1, f"{path.name}: no data rows", failures)
        checks += 3
        widths = {len(r) for r in rows}
        check(widths == {len(header)}, f"{path.name}: ragged rows {sorted(widths)} vs header {len(header)}", failures)
        check(all(any(c.strip() for c in r) for r in rows[1:]),
              f"{path.name}: blank row present", failures)
        checks += 2
    return checks


def main():
    failures = []
    checks = 0

    required = [
        "index.html", "package.json", "vite.config.js",
        "web/index.html", "web/src/main.jsx", "web/src/App.jsx",
        "web/src/data.jsx", "web/src/styles.css",
        "scripts/publish_build.mjs", "scripts/render_react.mjs", "scripts/10_polish_csv.py",
        "README.md", "How_To_Recreate_This_Project.md", "Submission_Checklist.md",
        "requirements.txt", "projects/README.md", "projects/DATASETS.md",
        "deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx",
        "deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.pdf",
        "deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.docx",
        "deliverables/Submission_By_Level/Level_2_Advanced_Excel_Data_Analysis.xlsx",
        "deliverables/Submission_By_Level/Level_3_Bonus_WhatIf_Analysis.xlsx",
        "deliverables/Google_Sheets_Import/Google_Sheets_Import.xlsx",
        "deliverables/Google_Sheets_Import/README.md",
        "report_assets/metrics.json",
    ]
    for rel in required:
        path = ROOT / rel
        check(path.exists() and path.stat().st_size > 0, f"Missing or empty: {rel}", failures)
    checks += len(required)

    built_page = (ROOT / "index.html").read_text(encoding="utf-8")
    check('<div id="root"></div>' in built_page, "Built index.html must mount the React root", failures)
    check(re.search(r'src="\./assets/[^"]+\.js"', built_page) is not None,
          "Built index.html must load a bundled React JS file", failures)
    check(re.search(r'href="\./assets/[^"]+\.css"', built_page) is not None,
          "Built index.html must load a bundled CSS file", failures)
    checks += 3

    render_target = ROOT / ".react_render_check.html"
    try:
        subprocess.run(
            ["node", "scripts/render_react.mjs", str(render_target)],
            cwd=str(ROOT), check=True, capture_output=True, text=True,
        )
        html = verify_html(render_target, failures)
        checks += len(html.links)
        rendered = render_target.read_text(encoding="utf-8")
    finally:
        render_target.unlink(missing_ok=True)

    md_docs = [ROOT / "README.md", ROOT / "How_To_Recreate_This_Project.md",
               ROOT / "Submission_Checklist.md"]
    md_docs += sorted((ROOT / "projects").rglob("*.md"))
    md_docs += sorted((ROOT / "deliverables").rglob("*.md"))
    md_links = 0
    for doc in md_docs:
        before = len(failures)
        verify_markdown(doc, failures)
        md_links += len(re.findall(r"\[[^\]]+\]\(([^)]+)\)", doc.read_text(encoding="utf-8")))
        if len(failures) == before:
            print(f"  OK  {doc.relative_to(ROOT)}")
    checks += md_links

    sections = ["objective", "datasets", "analysis steps", "formulas", "charts", "key findings"]
    for folder in sorted((ROOT / "projects").glob("task-*")):
        readme = folder / "README.md"
        check(readme.exists(), f"Missing project README: {folder.name}", failures)
        if readme.exists():
            low = readme.read_text(encoding="utf-8").lower()
            for section in sections:
                check(section in low, f"{folder.name}: missing section '{section}'", failures)
            checks += len(sections)

    charts = sorted((ROOT / "charts").glob("*.png"))
    check(len(charts) == 18, f"Expected 18 charts, found {len(charts)}", failures)
    for chart in charts:
        data = chart.read_bytes()
        check(data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) > 1000,
              f"Invalid chart PNG: {chart.name}", failures)
    checks += len(charts)

    gallery = rendered.split('id="gallery"', 1)[1].split("</div>", 1)[0]
    check(rendered.count('class="project-panel"') == 4, "Website should showcase 4 project panels", failures)
    check(gallery.count('class="chart-tile"') == 18, "Gallery should contain 18 chart tiles", failures)
    check(rendered.count('data-caption=') == 35, "Expected 35 captioned charts (1 hero + 16 project + 18 gallery)", failures)
    checks += 3

    for rel in [r for r in required if r.endswith((".xlsx", ".docx"))]:
        path = ROOT / rel
        if path.exists():
            check(zipfile.is_zipfile(path), f"Not a valid Office file: {rel}", failures)
            checks += 1
    pdf = ROOT / "deliverables" / "Codveda_Advanced_Excel_Data_Analysis_Report.pdf"
    if pdf.exists():
        check(pdf.read_bytes().startswith(b"%PDF"), "Report PDF missing %PDF header", failures)
        checks += 1

    metrics = json.loads(METRICS.read_text(encoding="utf-8"))
    expected = {
        "sentiment rows": (metrics["sentiment"]["rows_clean"], 710),
        "sentiment positive": (metrics["sentiment"]["polarity_counts"]["Positive"], 434),
        "churn rows": (metrics["churn"]["rows"], 3333),
        "churned": (metrics["churn"]["churned"], 483),
        "house rows": (metrics["house"]["rows"], 506),
        "house R2": (round(metrics["house"]["regression"]["r2"], 4), 0.6786),
        "iris rows": (metrics["iris"]["rows"], 147),
        "iris F": (round(metrics["iris"]["anova_petal_length"]["f"], 2), 1132.39),
        "P(price>25k)": (metrics["house"]["monte_carlo"]["prob_above_25"], 0.373),
    }
    for label, (actual, want) in expected.items():
        check(actual == want, f"Metric mismatch {label}: {actual} != {want}", failures)
    checks += len(expected)

    row_expectations = [
        ("data/raw/iris.csv", 150, True), ("data/cleaned/iris_cleaned.csv", 147, True),
        ("data/raw/house.csv", 506, True), ("data/cleaned/house_cleaned.csv", 506, True),
        ("data/raw/sentiment.csv", 732, True), ("data/cleaned/sentiment_cleaned.csv", 710, True),
        ("data/cleaned/sentiment_label_map.csv", 191, True),
        ("data/raw/churn-bigml-80.csv", 2666, True), ("data/raw/churn-bigml-20.csv", 667, True),
        ("data/cleaned/churn_cleaned.csv", 3333, True),
    ]
    for rel, want, has_header in row_expectations:
        path = ROOT / rel
        if path.exists():
            with path.open(encoding="utf-8-sig", newline="") as fh:
                count = sum(1 for _ in csv.reader(fh)) - (1 if has_header else 0)
            check(count == want, f"Row count mismatch {rel}: {count} != {want}", failures)
        checks += 1

    http_targets = sorted({
        value.split("#", 1)[0].split("?", 1)[0]
        for _, value in html.links
        if resolve_relative(ROOT / "index.html", value) is not None
    } | {
        "assets/" + f.name for f in (ROOT / "assets").iterdir() if f.is_file()
    })
    checks += verify_http(http_targets, failures)
    checks += verify_excel_readability(failures)
    checks += verify_csv_cleanliness(failures)

    print(f"\nChecks run: {checks}")
    if failures:
        print(f"FAILED ({len(failures)} issues):")
        for item in failures:
            print("  -", item)
        sys.exit(1)
    print("PASS: all website links, project docs, charts, data files and deliverables are accessible.")


if __name__ == "__main__":
    main()
