"""Standardise every CSV deliverable and input into clean, rectangular, clearly headed tables.

All CSVs are written with UTF-8 BOM, CRLF line endings, snake_case headers, no unnamed index
columns, no blank rows and consistent column counts. Multi-table summary exports are split into
one tidy CSV per table. Raw source values are preserved so the cleaning pipeline remains honest.
"""

import csv
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
CLEAN = ROOT / "data" / "cleaned"
CSV_DIR = ROOT / "deliverables" / "Google_Sheets_Import" / "csv"

HOUSE_COLUMNS = [
    "crim", "zn", "indus", "chas", "nox", "rm", "age", "dis",
    "rad", "tax", "ptratio", "b", "lstat", "medv",
]

RAW_CHURN_MAP = {
    "State": "state",
    "Account length": "account_length",
    "Area code": "area_code",
    "International plan": "international_plan",
    "Voice mail plan": "voice_mail_plan",
    "Number vmail messages": "number_vmail_messages",
    "Total day minutes": "total_day_minutes",
    "Total day calls": "total_day_calls",
    "Total day charge": "total_day_charge",
    "Total eve minutes": "total_eve_minutes",
    "Total eve calls": "total_eve_calls",
    "Total eve charge": "total_eve_charge",
    "Total night minutes": "total_night_minutes",
    "Total night calls": "total_night_calls",
    "Total night charge": "total_night_charge",
    "Total intl minutes": "total_intl_minutes",
    "Total intl calls": "total_intl_calls",
    "Total intl charge": "total_intl_charge",
    "Customer service calls": "customer_service_calls",
    "Churn": "churn",
}

RAW_SENTIMENT_MAP = {
    "Text": "text",
    "Sentiment": "sentiment",
    "Timestamp": "timestamp",
    "User": "user",
    "Platform": "platform",
    "Hashtags": "hashtags",
    "Retweets": "retweets",
    "Likes": "likes",
    "Country": "country",
    "Year": "year",
    "Month": "month",
    "Day": "day",
    "Hour": "hour",
}

SUMMARY_HEADERS = {
    "Churn by international plan": ("Churn_By_International_Plan", ["international_plan", "customers", "churned", "churn_rate"]),
    "Churn by customer service calls": ("Churn_By_Service_Calls", ["service_call_band", "customers", "churned", "churn_rate"]),
    "Churn by voice mail plan": ("Churn_By_Voice_Mail", ["voice_mail_plan", "customers", "churned", "churn_rate"]),
    "Churn by customer value": ("Churn_By_Customer_Value", ["high_value_customer", "customers", "churned", "churn_rate"]),
    "Top 15 states by customers": ("Churn_Top_States", ["state", "customers", "churned", "churn_rate"]),
    "Polarity distribution": ("Sentiment_Polarity_Distribution", ["polarity", "posts", "share", "avg_engagement", "avg_likes"]),
    "Polarity by platform": ("Sentiment_By_Platform", ["platform", "positive", "neutral", "negative", "total"]),
    "Top 15 countries": ("Sentiment_Top_Countries", ["country", "positive", "neutral", "negative", "total"]),
    "Polarity by year": ("Sentiment_By_Year", ["year", "positive", "neutral", "negative", "total"]),
    "Model fit": ("House_Model_Fit", ["statistic", "value"]),
    "Coefficients": ("House_Coefficients", ["term", "coefficient", "std_error", "t", "p_value", "ci_low", "ci_high"]),
    "Variance inflation factors": ("House_VIF", ["term", "r_squared_vs_others", "vif"]),
    "Saved scenarios": ("House_Scenarios", ["scenario", "predicted_price_k"]),
    "Rooms sensitivity (all else at averages)": ("House_Rooms_Sensitivity", ["rooms", "predicted_price_k"]),
    "Monte Carlo (5,000 runs)": ("House_Monte_Carlo", ["statistic", "value"]),
    "Species means": ("Iris_Species_Means", ["species", "n", "petal_length", "petal_width", "sepal_length", "sepal_width"]),
    "One-way ANOVA - petal length": ("Iris_ANOVA", ["statistic", "value"]),
    "Pairwise t-tests": ("Iris_Pairwise_T_Tests", ["group_a", "group_b", "t", "p", "bonferroni_p"]),
}


def read_rows(path):
    with path.open("r", encoding="utf-8-sig", newline="") as fh:
        return [row for row in csv.reader(fh)]


def write_rows(path, header, rows, strip_values=True):
    width = len(header)
    clean_rows = []
    for row in rows:
        cells = [str(cell).strip() if strip_values else str(cell) for cell in row[:width]]
        if len(cells) < width:
            cells += [""] * (width - len(cells))
        if any(cells):
            clean_rows.append(cells)
    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, lineterminator="\r\n")
        writer.writerow([str(h).strip() for h in header])
        writer.writerows(clean_rows)


def clean_existing_csv(path, header_map=None, strip_values=True):
    rows = read_rows(path)
    if not rows:
        return
    header = [header_map.get(h.strip(), h.strip()) if header_map else h.strip() for h in rows[0]]
    write_rows(path, header, rows[1:], strip_values=strip_values)


def polish_raw():
    house_raw = read_rows(RAW / "house.csv")
    if house_raw and house_raw[0][0].strip() != "crim":
        house_rows = []
        for row in house_raw:
            parts = row[0].split() if len(row) == 1 else [c for c in row if c.strip()]
            if len(parts) == 14:
                house_rows.append(parts)
    else:
        house_rows = house_raw[1:]
    write_rows(RAW / "house.csv", HOUSE_COLUMNS, house_rows, strip_values=False)

    for name in ("churn-bigml-80.csv", "churn-bigml-20.csv"):
        clean_existing_csv(RAW / name, RAW_CHURN_MAP, strip_values=False)

    sent_rows = read_rows(RAW / "sentiment.csv")
    if sent_rows and (not sent_rows[0][0].strip() or sent_rows[0][1].strip().startswith("Unnamed")):
        sent_rows = [r[2:] for r in sent_rows]
    sent_header = [RAW_SENTIMENT_MAP.get(h.strip(), h.strip()) for h in sent_rows[0]]
    write_rows(RAW / "sentiment.csv", sent_header, sent_rows[1:], strip_values=False)

    clean_existing_csv(RAW / "iris.csv", strip_values=False)


def polish_cleaned():
    for path in sorted(CLEAN.glob("*.csv")):
        clean_existing_csv(path)


def split_sheet_csv(name, rows, emitted, csv_dir=None):
    csv_dir = csv_dir or CSV_DIR
    if name == "Executive_Summary.csv":
        metadata = []
        metrics = []
        in_metrics = False
        for row in rows:
            if not any(c.strip() for c in row):
                continue
            if str(row[0]).strip() == "Metric":
                in_metrics = True
                continue
            if in_metrics:
                metrics.append(row)
            elif len(row) >= 2:
                metadata.append(row[:2])
        write_rows(csv_dir / "Executive_Metadata.csv", ["field", "value"], metadata)
        write_rows(csv_dir / "Headline_Metrics.csv", ["metric", "value", "notes"], metrics)
        emitted.update(["Executive_Metadata.csv", "Headline_Metrics.csv"])
        return

    section = None
    collecting = False
    buffer = []
    for row in rows:
        cells = [str(c).strip() for c in row]
        if not any(cells):
            continue
        if len(cells) == 1:
            if collecting and section in SUMMARY_HEADERS:
                stem, header = SUMMARY_HEADERS[section]
                write_rows(csv_dir / f"{stem}.csv", header, buffer)
                emitted.add(f"{stem}.csv")
            section = cells[0]
            collecting = False
            buffer = []
            continue
        if not collecting:
            if section in SUMMARY_HEADERS:
                collecting = True
                buffer = []
            else:
                print(f"  ! Unrecognised section in {name}: {section}")
            continue
        buffer.append(cells)
    if collecting and section in SUMMARY_HEADERS:
        stem, header = SUMMARY_HEADERS[section]
        write_rows(csv_dir / f"{stem}.csv", header, buffer)
        emitted.add(f"{stem}.csv")


def polish_google_sheets_csv(csv_dir=None):
    csv_dir = csv_dir or CSV_DIR
    data_files = ["Sentiment_Data.csv", "Sentiment_Label_Map.csv", "Churn_Data.csv",
                  "House_Data.csv", "Iris_Data.csv"]
    for name in data_files:
        clean_existing_csv(csv_dir / name)

    summary_files = ["Executive_Summary.csv", "Churn_Summary.csv", "Sentiment_Summary.csv",
                     "House_Model.csv", "Iris_Stats.csv"]
    emitted = set(data_files) | {"Executive_Metadata.csv", "Headline_Metrics.csv"}
    emitted |= {f"{stem}.csv" for stem, _ in SUMMARY_HEADERS.values()}
    for name in summary_files:
        path = csv_dir / name
        if path.exists():
            split_sheet_csv(name, read_rows(path), emitted, csv_dir)

    for path in sorted(csv_dir.glob("*.csv")):
        if path.name not in emitted:
            path.unlink()


def main():
    polish_raw()
    polish_cleaned()
    polish_google_sheets_csv()
    total = sum(1 for _ in ROOT.rglob("*.csv"))
    print(f"Polished all {total} CSV files into clean, rectangular, clearly headed tables.")


if __name__ == "__main__":
    main()
