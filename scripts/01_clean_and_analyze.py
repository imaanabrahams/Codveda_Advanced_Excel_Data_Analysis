"""
Codveda Advanced Excel & Data Analysis Internship
Step 1 - Data cleaning, feature engineering and statistical analysis.

This script:
  1. Loads the four raw datasets (Iris, House, Sentiment, Churn).
  2. Cleans and standardises them.
  3. Creates a transparent mapping for the 279 messy sentiment labels.
  4. Runs descriptive statistics, hypothesis tests and a house-price regression.
  5. Saves cleaned CSV files, a metrics JSON file and a cleaning log.

Run from the project root:
    python scripts/01_clean_and_analyze.py
"""

import csv
import json
import math
import os
import re
import statistics
from collections import Counter, OrderedDict
from pathlib import Path

import numpy as np
from scipy import stats

PROJECT = Path(__file__).resolve().parents[1]
RAW = PROJECT / "data" / "raw"
CLEAN = PROJECT / "data" / "cleaned"
OUT = PROJECT / "report_assets"
CLEAN.mkdir(parents=True, exist_ok=True)
OUT.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------


def read_csv(path):
    with open(path, "r", encoding="utf-8-sig", newline="", errors="replace") as f:
        return list(csv.DictReader(f))


def write_csv(path, rows, fieldnames):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def clean_text(value):
    """Trim, collapse internal whitespace and repair a few mojibake fragments."""
    if value is None:
        return ""
    text = str(value).replace("\xa0", " ")
    text = re.sub(r"dY['\u2019]?\ufffd?", "", text)  # corrupted emoji fragments
    text = re.sub(r"[\u2018\u2019]", "'", text)
    text = re.sub(r"[\u201c\u201d]", '"', text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def to_float(value, default=0.0):
    try:
        return float(str(value).replace(",", "").strip())
    except (TypeError, ValueError):
        return default


def to_int(value, default=0):
    try:
        return int(round(float(str(value).replace(",", "").strip())))
    except (TypeError, ValueError):
        return default


def py(value):
    """Convert numpy / scipy values to JSON-friendly Python objects."""
    if isinstance(value, (np.integer,)):
        return int(value)
    if isinstance(value, (np.floating,)):
        return round(float(value), 8)
    if isinstance(value, (np.bool_,)):
        return bool(value)
    if isinstance(value, np.ndarray):
        return [py(v) for v in value.tolist()]
    if isinstance(value, dict):
        return {str(k): py(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [py(v) for v in value]
    if isinstance(value, float):
        return round(value, 8)
    return value


def describe(values):
    arr = np.asarray([v for v in values if v is not None and not (isinstance(v, float) and math.isnan(v))], dtype=float)
    n = len(arr)
    if n == 0:
        return {}
    q1, q3 = np.percentile(arr, [25, 75])
    # mode only when it is meaningful (repeated value)
    counts = Counter(np.round(arr, 6))
    mode_value, mode_count = counts.most_common(1)[0]
    mode = float(mode_value) if mode_count > 1 else None
    return {
        "n": n,
        "mean": float(arr.mean()),
        "median": float(np.median(arr)),
        "mode": mode,
        "variance": float(arr.var(ddof=1)) if n > 1 else 0.0,
        "sd": float(arr.std(ddof=1)) if n > 1 else 0.0,
        "min": float(arr.min()),
        "q1": float(q1),
        "q3": float(q3),
        "iqr": float(q3 - q1),
        "max": float(arr.max()),
    }


def wilson_ci(successes, n, z=1.959963984540054):
    p = successes / n
    denom = 1 + z * z / n
    centre = (p + z * z / (2 * n)) / denom
    half = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n)) / denom
    return max(0.0, centre - half), min(1.0, centre + half)


def ols(y, X, names):
    """Ordinary least squares with classical standard errors and p-values."""
    y = np.asarray(y, dtype=float)
    X = np.asarray(X, dtype=float)
    beta, _, _, _ = np.linalg.lstsq(X, y, rcond=None)
    fitted = X @ beta
    resid = y - fitted
    n, p = X.shape
    rss = float(resid @ resid)
    tss = float(((y - y.mean()) ** 2).sum())
    r2 = 1 - rss / tss
    adj_r2 = 1 - (1 - r2) * (n - 1) / (n - p)
    sigma2 = rss / (n - p)
    cov = sigma2 * np.linalg.inv(X.T @ X)
    se = np.sqrt(np.diag(cov))
    tvals = beta / se
    pvals = 2 * stats.t.sf(np.abs(tvals), df=n - p)
    f_stat = ((tss - rss) / (p - 1)) / (rss / (n - p))
    f_p = stats.f.sf(f_stat, p - 1, n - p)
    # Durbin-Watson
    dw = float(np.sum(np.diff(resid) ** 2) / rss)
    results = []
    for i, name in enumerate(names):
        results.append(
            {
                "term": name,
                "coef": float(beta[i]),
                "se": float(se[i]),
                "t": float(tvals[i]),
                "p": float(pvals[i]),
                "ci_low": float(beta[i] - 1.96 * se[i]),
                "ci_high": float(beta[i] + 1.96 * se[i]),
            }
        )
    return {
        "n": n,
        "k": p,
        "r2": float(r2),
        "adj_r2": float(adj_r2),
        "rse": float(math.sqrt(sigma2)),
        "f": float(f_stat),
        "f_p": float(f_p),
        "durbin_watson": dw,
        "coefficients": results,
        "beta": beta.tolist(),
        "fitted": fitted.tolist(),
        "residuals": resid.tolist(),
    }


def vif_table(X, names):
    """Variance inflation factors for the predictor columns.

    Each predictor is regressed on the other predictors *plus an intercept*.
    Including the intercept is important: without it R-squared can be negative
    and the VIF becomes meaningless.
    """
    out = []
    for i, name in enumerate(names):
        y = X[:, i]
        others = np.delete(X, i, axis=1)
        design = np.column_stack([np.ones(len(y)), others])
        model = ols(y, design, ["intercept"] + [f"x{j}" for j in range(others.shape[1])])
        r2 = model["r2"]
        out.append({"term": name, "r2": r2, "vif": 1 / (1 - r2) if r2 < 1 else float("inf")})
    return out


# ---------------------------------------------------------------------------
# Sentiment label mapping
# ---------------------------------------------------------------------------

POSITIVE = {
    "positive", "joy", "happy", "happiness", "excitement", "excited", "exciting",
    "contentment", "content", "gratitude", "grateful", "thankful", "hopeful", "hope",
    "optimism", "optimistic", "elation", "elated", "playful", "acceptance", "accepting",
    "determination", "determined", "empowerment", "empowered", "enthusiasm", "enthusiastic",
    "inspired", "inspiration", "serenity", "serene", "calmness", "calm", "awe", "compassionate",
    "compassion", "euphoria", "proud", "pride", "tenderness", "tender", "accomplishment",
    "adventure", "confident", "confidence", "empathetic", "kind", "kindness", "free-spirited",
    "freedom", "surprise", "admiration", "adoration", "affection", "amusement", "anticipation",
    "appreciation", "blessed", "breakthrough", "celebration", "charm", "colorful", "connection",
    "creative inspiration", "creativity", "culinary adventure", "culinaryodyssey", "dazzle",
    "dreamchaser", "ecstasy", "elegance", "energy", "engagement", "envisioning history",
    "festivejoy", "friendship", "grandeur", "harmony", "heartwarming", "iconic", "imagination",
    "immersion", "innerjourney", "intrigue", "joy in baking", "joyfulreunion", "love", "marvel",
    "melodic", "mesmerizing", "mindfulness", "motivation", "nature's beauty", "ocean's freedom",
    "overjoyed", "playfuljoy", "positivity", "radiance", "relief", "renewed effort", "resilience",
    "romance", "runway creativity", "satisfaction", "solace", "spark", "success", "thrill",
    "thrilling journey", "touched", "triumph", "vibrancy", "winter magic", "wonder", "wonderment",
    "adrenaline", "amazement", "artisticburst", "captivation", "celestial wonder", "coziness",
    "enchantment", "enjoyment", "fulfillment", "hypnotic", "rejuvenation", "reverence", "zest",
    "delight", "bliss", "cheer", "glow", "grace", "lively", "radiant", "sweet", "warmth", "whimsy",
}

NEGATIVE = {
    "negative", "sad", "sadness", "bad", "hate", "bitter", "bitterness", "frustrated",
    "frustration", "despair", "loneliness", "lonely", "embarrassed", "grief", "regret",
    "resentment", "anger", "fearful", "fear", "jealous", "jealousy", "envious", "envy",
    "disappointed", "disappointment", "disgust", "shame", "anxiety", "boredom", "darkness",
    "desperation", "exhaustion", "heartache", "heartbreak", "helplessness", "intimidation",
    "isolation", "loss", "lostlove", "obstacle", "pressure", "ruins", "sorrow", "suffering",
    "overwhelmed", "devastated", "dismissive", "confusion", "melancholy", "numbness", "betrayal",
    "desolation", "apprehensive", "miscalculation", "emotionalstorm", "hurt", "pain", "cry",
}

NEUTRAL = {
    "neutral", "curiosity", "ambivalence", "indifference", "contemplation", "reflection",
    "nostalgia", "pensive", "solitude", "suspense", "arousal", "emotion", "bittersweet",
    "challenge", "whispers of the past", "yearning",
}

POSITIVE_STEMS = (
    "joy", "happy", "happiness", "excite", "content", "grat", "hope", "optimis", "elat",
    "playful", "accept", "determin", "empower", "enthus", "inspir", "seren", "calm", "awe",
    "compassion", "euphor", "proud", "pride", "tender", "accomplish", "adventure", "confiden",
    "empath", "kind", "free-spirited", "freedom", "surprise", "admir", "ador", "affection",
    "amuse", "anticipat", "appreciat", "bless", "breakthrough", "celebrat", "charm", "colorful",
    "connection", "creativ", "dazzle", "ecsta", "elegance", "energy", "engag", "envision",
    "festive", "friend", "grandeur", "harmon", "heartwarm", "iconic", "imagin", "immers",
    "intrigue", "love", "marvel", "melodic", "mesmer", "mindful", "motivat", "overjoy",
    "positiv", "radian", "relief", "renew", "resilien", "romance", "satisf", "solace",
    "spark", "success", "thrill", "triumph", "vibran", "wonder", "adrenalin", "amaz",
    "captivat", "cozy", "enchant", "enjoy", "fulfil", "hypnotic", "rejuven", "reveren",
    "zest", "delight", "bliss", "cheer", "warmth", "whimsy",
)

NEGATIVE_STEMS = (
    "sad", "bad", "hate", "bitter", "frustrat", "despair", "lonel", "embarrass", "grief",
    "regret", "resent", "anger", "fear", "jealous", "envi", "disappoint", "disgust", "shame",
    "anxiet", "anxious", "bore", "dark", "desperat", "exhaust", "heart", "helpless",
    "intimidat", "isolat", "loss", "lost", "obstacle", "pressure", "ruin", "sorrow",
    "suffer", "overwhelm", "devastat", "dismiss", "confus", "melanchol", "numb", "betray",
    "desolat", "apprehens", "miscalcul", "storm", "hurt", "pain",
)

NEUTRAL_STEMS = (
    "neutral", "curios", "ambival", "indiffer", "contemplat", "reflect", "nostalg",
    "pensive", "solitude", "suspense", "arousal", "emotion", "bittersweet", "challenge", "yearning",
)

EMOTION_CANON = {
    "Culinaryodyssey": "Culinary Odyssey",
    "Dreamchaser": "Dream Chaser",
    "Festivejoy": "Festive Joy",
    "Innerjourney": "Inner Journey",
    "Joyfulreunion": "Joyful Reunion",
    "Lostlove": "Lost Love",
    "Playfuljoy": "Playful Joy",
    "Artisticburst": "Artistic Burst",
    "Emotionalstorm": "Emotional Storm",
}


def polarity_for(label):
    s = label.lower().strip()
    if s in POSITIVE:
        return "Positive"
    if s in NEGATIVE:
        return "Negative"
    if s in NEUTRAL:
        return "Neutral"
    # keyword fallback (longest stems first to reduce accidental matches)
    if any(stem in s for stem in sorted(NEGATIVE_STEMS, key=len, reverse=True)):
        return "Negative"
    if any(stem in s for stem in sorted(POSITIVE_STEMS, key=len, reverse=True)):
        return "Positive"
    if any(stem in s for stem in sorted(NEUTRAL_STEMS, key=len, reverse=True)):
        return "Neutral"
    return "Neutral"


def canonical_emotion(label):
    title = label.title().replace("'S", "'s")
    return EMOTION_CANON.get(title, title)


# ---------------------------------------------------------------------------
# 1. Sentiment
# ---------------------------------------------------------------------------

def clean_sentiment():
    raw = read_csv(RAW / "sentiment.csv")
    # The file has two unnamed index columns at the front.
    field_map = {
        "Text": "text",
        "Sentiment": "sentiment_raw",
        "Timestamp": "timestamp",
        "User": "user",
        "Platform": "platform",
        "Hashtags": "hashtags",
        "Retweets": "retweets",
        "Likes": "likes",
        "Country": "country_raw",
        "Year": "year",
        "Month": "month",
        "Day": "day",
        "Hour": "hour",
    }

    cleaned = []
    label_counts = Counter()
    platform_fixes = Counter()
    country_fixes = Counter()

    for row in raw:
        text = clean_text(row.get("Text", ""))
        raw_sent = clean_text(row.get("Sentiment", ""))
        emotion = canonical_emotion(raw_sent)
        polarity = polarity_for(raw_sent)
        label_counts[(raw_sent, emotion, polarity)] += 1

        platform_raw = clean_text(row.get("Platform", ""))
        platform = platform_raw.title()
        if platform.lower() == "twitter":
            platform = "Twitter"
        if platform != platform_raw:
            platform_fixes[f"{platform_raw!r} -> {platform}"] += 1

        country_raw = clean_text(row.get("Country", ""))
        country = country_raw.title()
        country = {
            "Usa": "USA", "U.s.a.": "USA", "United States": "USA",
            "Uk": "UK", "U.k.": "UK", "United Kingdom": "UK",
        }.get(country, country)
        if country != country_raw:
            country_fixes[f"{country_raw!r} -> {country}"] += 1

        timestamp = clean_text(row.get("Timestamp", ""))
        hashtags = clean_text(row.get("Hashtags", ""))
        retweets = to_int(row.get("Retweets", 0))
        likes = to_int(row.get("Likes", 0))
        year = to_int(row.get("Year", 0))
        month = to_int(row.get("Month", 0))
        day = to_int(row.get("Day", 0))
        hour = to_int(row.get("Hour", 0))

        cleaned.append(
            {
                "text": text,
                "sentiment_raw": raw_sent,
                "emotion": emotion,
                "polarity": polarity,
                "sentiment_score": 1 if polarity == "Positive" else (-1 if polarity == "Negative" else 0),
                "timestamp": timestamp,
                "date": timestamp[:10],
                "year": year,
                "month": month,
                "day": day,
                "hour": hour,
                "user": clean_text(row.get("User", "")),
                "platform": platform,
                "country": country,
                "hashtags": hashtags,
                "hashtag_count": hashtags.count("#"),
                "retweets": retweets,
                "likes": likes,
                "engagement": retweets + likes,
                "text_length": len(text),
                "word_count": len(text.split()),
            }
        )

    # Duplicate text is possible in the raw file, but the full record is unique.
    # Remove exact full-record duplicates if any.
    seen = set()
    deduped = []
    for row in cleaned:
        key = tuple(row.values())
        if key not in seen:
            seen.add(key)
            deduped.append(row)

    fields = list(deduped[0].keys())
    write_csv(CLEAN / "sentiment_cleaned.csv", deduped, fields)

    mapping_rows = []
    for (raw_label, emotion, polarity), count in sorted(label_counts.items(), key=lambda x: (-x[1], x[0][0])):
        mapping_rows.append(
            {
                "sentiment_raw": raw_label,
                "emotion_clean": emotion,
                "polarity": polarity,
                "records": count,
            }
        )
    write_csv(CLEAN / "sentiment_label_map.csv", mapping_rows, ["sentiment_raw", "emotion_clean", "polarity", "records"])

    counts = Counter(r["polarity"] for r in deduped)
    by_platform = {}
    for r in deduped:
        by_platform.setdefault(r["platform"], Counter())[r["polarity"]] += 1
    by_country = {}
    for r in deduped:
        by_country.setdefault(r["country"], Counter())[r["polarity"]] += 1
    by_year = {}
    for r in deduped:
        by_year.setdefault(r["year"], Counter())[r["polarity"]] += 1

    # Chi-square: polarity vs platform
    platforms = sorted(by_platform)
    pol_order = ["Positive", "Neutral", "Negative"]
    table = [[by_platform[p][pol] for pol in pol_order] for p in platforms]
    chi2, p, dof, expected = stats.chi2_contingency(np.array(table))

    # Engagement by polarity
    engagement = {pol: [r["engagement"] for r in deduped if r["polarity"] == pol] for pol in pol_order}
    likes = {pol: [r["likes"] for r in deduped if r["polarity"] == pol] for pol in pol_order}
    kw = stats.kruskal(*[engagement[p] for p in pol_order])
    avg_engagement = {p: float(np.mean(engagement[p])) for p in pol_order}
    avg_likes = {p: float(np.mean(likes[p])) for p in pol_order}
    spearman = stats.spearmanr(
        [r["sentiment_score"] for r in deduped],
        [r["engagement"] for r in deduped],
    )

    return {
        "rows_raw": len(raw),
        "rows_clean": len(deduped),
        "duplicates_removed": len(cleaned) - len(deduped),
        "raw_label_count": len(label_counts),
        "polarity_counts": dict(counts),
        "by_platform": {k: dict(v) for k, v in sorted(by_platform.items())},
        "by_country_top": {
            k: dict(v) for k, v in sorted(by_country.items(), key=lambda x: -sum(x[1].values()))[:12]
        },
        "by_year": {str(k): dict(v) for k, v in sorted(by_year.items())},
        "chi_platform": {"chi2": float(chi2), "p": float(p), "dof": int(dof)},
        "avg_engagement": avg_engagement,
        "avg_likes": avg_likes,
        "kruskal_engagement": {"h": float(kw.statistic), "p": float(kw.pvalue)},
        "spearman_score_engagement": {"rho": float(spearman.statistic), "p": float(spearman.pvalue)},
        "platform_fixes": dict(platform_fixes.most_common(10)),
        "country_fixes": dict(country_fixes.most_common(10)),
        "mapping_rows": len(mapping_rows),
        "top_emotions": Counter(r["emotion"] for r in deduped).most_common(15),
    }


# ---------------------------------------------------------------------------
# 2. Churn
# ---------------------------------------------------------------------------

CHURN_COLUMNS = [
    "state", "account_length", "area_code", "international_plan", "voice_mail_plan",
    "number_vmail_messages", "total_day_minutes", "total_day_calls", "total_day_charge",
    "total_eve_minutes", "total_eve_calls", "total_eve_charge", "total_night_minutes",
    "total_night_calls", "total_night_charge", "total_intl_minutes", "total_intl_calls",
    "total_intl_charge", "customer_service_calls", "churn",
]


def clean_churn():
    rows = []
    for filename, split in [("churn-bigml-80.csv", "80% split"), ("churn-bigml-20.csv", "20% split")]:
        raw = read_csv(RAW / filename)
        for r in raw:
            row = {
                "state": clean_text(r["State"]).upper(),
                "account_length": to_int(r["Account length"]),
                "area_code": str(to_int(r["Area code"])),
                "international_plan": clean_text(r["International plan"]).title(),
                "voice_mail_plan": clean_text(r["Voice mail plan"]).title(),
                "number_vmail_messages": to_int(r["Number vmail messages"]),
                "total_day_minutes": to_float(r["Total day minutes"]),
                "total_day_calls": to_int(r["Total day calls"]),
                "total_day_charge": to_float(r["Total day charge"]),
                "total_eve_minutes": to_float(r["Total eve minutes"]),
                "total_eve_calls": to_int(r["Total eve calls"]),
                "total_eve_charge": to_float(r["Total eve charge"]),
                "total_night_minutes": to_float(r["Total night minutes"]),
                "total_night_calls": to_int(r["Total night calls"]),
                "total_night_charge": to_float(r["Total night charge"]),
                "total_intl_minutes": to_float(r["Total intl minutes"]),
                "total_intl_calls": to_int(r["Total intl calls"]),
                "total_intl_charge": to_float(r["Total intl charge"]),
                "customer_service_calls": to_int(r["Customer service calls"]),
                "churn": 1 if clean_text(r["Churn"]).lower() == "true" else 0,
                "data_split": split,
            }
            rows.append(row)

    # Feature engineering
    for r in rows:
        total_minutes = r["total_day_minutes"] + r["total_eve_minutes"] + r["total_night_minutes"] + r["total_intl_minutes"]
        total_calls = r["total_day_calls"] + r["total_eve_calls"] + r["total_night_calls"] + r["total_intl_calls"]
        total_charge = r["total_day_charge"] + r["total_eve_charge"] + r["total_night_charge"] + r["total_intl_charge"]
        r["total_minutes"] = round(total_minutes, 3)
        r["total_calls"] = total_calls
        r["total_charge"] = round(total_charge, 3)
        r["avg_charge_per_minute"] = round(total_charge / total_minutes, 5) if total_minutes else 0
        r["churn_label"] = "Churned" if r["churn"] == 1 else "Retained"
        calls = r["customer_service_calls"]
        r["service_call_band"] = "0-1" if calls <= 1 else ("2-3" if calls <= 3 else "4+")

    # High-value flag using the 75th percentile of total charge
    charges = np.array([r["total_charge"] for r in rows])
    threshold = float(np.percentile(charges, 75))
    for r in rows:
        r["high_value_customer"] = "Yes" if r["total_charge"] >= threshold else "No"

    # Exact duplicate check on the original 20 business columns
    seen = set()
    deduped = []
    for r in rows:
        key = tuple(r[c] for c in CHURN_COLUMNS)
        if key not in seen:
            seen.add(key)
            deduped.append(r)
    duplicates = len(rows) - len(deduped)

    fields = list(deduped[0].keys())
    write_csv(CLEAN / "churn_cleaned.csv", deduped, fields)

    n = len(deduped)
    churned = sum(r["churn"] for r in deduped)
    churn_rate = churned / n
    ci_low, ci_high = wilson_ci(churned, n)

    def group_stats(key):
        groups = {}
        for r in deduped:
            groups.setdefault(str(r[key]), []).append(r["churn"])
        out = {}
        for k, vals in groups.items():
            out[k] = {
                "n": len(vals),
                "churned": int(sum(vals)),
                "churn_rate": float(sum(vals) / len(vals)),
            }
        return dict(sorted(out.items(), key=lambda x: -x[1]["churn_rate"]))

    by_intl = group_stats("international_plan")
    by_vmail = group_stats("voice_mail_plan")
    by_service = group_stats("service_call_band")
    by_state = group_stats("state")

    # Chi-square tests
    def chi_from_groups(groups):
        table = [[g["churned"], g["n"] - g["churned"]] for g in groups.values()]
        chi2, p, dof, _ = stats.chi2_contingency(np.array(table))
        return {"chi2": float(chi2), "p": float(p), "dof": int(dof)}

    # t-tests churned vs retained
    def ttest_metric(key):
        a = [r[key] for r in deduped if r["churn"] == 1]
        b = [r[key] for r in deduped if r["churn"] == 0]
        test = stats.ttest_ind(a, b, equal_var=False)
        return {
            "churned_mean": float(np.mean(a)),
            "retained_mean": float(np.mean(b)),
            "difference": float(np.mean(a) - np.mean(b)),
            "t": float(test.statistic),
            "p": float(test.pvalue),
        }

    # Correlation of numeric features with churn
    numeric_keys = [
        "account_length", "number_vmail_messages", "total_day_minutes", "total_day_calls",
        "total_day_charge", "total_eve_minutes", "total_night_minutes", "total_intl_minutes",
        "total_intl_calls", "total_intl_charge", "customer_service_calls", "total_minutes",
        "total_charge", "avg_charge_per_minute",
    ]
    corr = {}
    for key in numeric_keys:
        vals = np.array([r[key] for r in deduped], dtype=float)
        ch = np.array([r["churn"] for r in deduped], dtype=float)
        corr[key] = float(np.corrcoef(vals, ch)[0, 1])

    # Simple relative risk for international plan
    yes = by_intl.get("Yes", {"churn_rate": 0})
    no = by_intl.get("No", {"churn_rate": 0})
    rr = yes["churn_rate"] / no["churn_rate"] if no["churn_rate"] else None

    return {
        "rows": n,
        "duplicates_removed": duplicates,
        "churned": churned,
        "retained": n - churned,
        "churn_rate": churn_rate,
        "churn_ci": [ci_low, ci_high],
        "by_international_plan": by_intl,
        "by_voice_mail_plan": by_vmail,
        "by_service_call_band": by_service,
        "by_state": by_state,
        "chi_intl": chi_from_groups(by_intl),
        "chi_vmail": chi_from_groups(by_vmail),
        "chi_service": chi_from_groups(by_service),
        "ttest_day_minutes": ttest_metric("total_day_minutes"),
        "ttest_service_calls": ttest_metric("customer_service_calls"),
        "ttest_intl_charge": ttest_metric("total_intl_charge"),
        "corr_with_churn": dict(sorted(corr.items(), key=lambda x: -abs(x[1]))),
        "relative_risk_intl": rr,
        "high_value_threshold": threshold,
        "high_value_churn": group_stats("high_value_customer"),
    }


# ---------------------------------------------------------------------------
# 3. House prices
# ---------------------------------------------------------------------------

HOUSE_COLUMNS = [
    "crim", "zn", "indus", "chas", "nox", "rm", "age", "dis", "rad", "tax",
    "ptratio", "b", "lstat", "medv",
]


def clean_house():
    rows = []
    with open(RAW / "house.csv", "r", encoding="utf-8-sig") as f:
        for line in f:
            if not line.strip():
                continue
            parts = line.split()
            if len(parts) != 14:
                continue
            row = {col: float(val) for col, val in zip(HOUSE_COLUMNS, parts)}
            rows.append(row)

    # Derived fields
    for r in rows:
        r["price_band"] = (
            "Under $15k" if r["medv"] < 15 else
            "15k-25k" if r["medv"] < 25 else
            "25k-35k" if r["medv"] < 35 else
            "35k+"
        )
        r["rooms_category"] = "5 or fewer" if r["rm"] <= 5 else ("6" if r["rm"] < 7 else "7+")
        r["log_medv"] = round(math.log(r["medv"]), 6) if r["medv"] > 0 else None

    fields = HOUSE_COLUMNS + ["price_band", "rooms_category", "log_medv"]
    write_csv(CLEAN / "house_cleaned.csv", rows, fields)

    medv = [r["medv"] for r in rows]
    desc = {c: describe([r[c] for r in rows]) for c in HOUSE_COLUMNS}

    # Correlation matrix
    matrix = np.array([[r[c] for c in HOUSE_COLUMNS] for r in rows], dtype=float)
    corr = np.corrcoef(matrix, rowvar=False)
    corr_table = {}
    for i, c1 in enumerate(HOUSE_COLUMNS):
        corr_table[c1] = {c2: float(corr[i, j]) for j, c2 in enumerate(HOUSE_COLUMNS)}

    # Multiple regression MEDV ~ RM + LSTAT + PTRATIO
    y = np.array(medv, dtype=float)
    X = np.column_stack([
        np.ones(len(rows)),
        [r["rm"] for r in rows],
        [r["lstat"] for r in rows],
        [r["ptratio"] for r in rows],
    ])
    model = ols(y, X, ["intercept", "rm", "lstat", "ptratio"])
    model["vif"] = vif_table(X[:, 1:], ["rm", "lstat", "ptratio"])

    # Simple correlation ranking with MEDV
    medv_corr = {c: corr_table["medv"][c] for c in HOUSE_COLUMNS if c != "medv"}

    # Price band summary
    bands = {}
    for r in rows:
        bands.setdefault(r["price_band"], []).append(r)
    band_summary = {}
    for band in ["Under $15k", "15k-25k", "25k-35k", "35k+"]:
        subset = bands.get(band, [])
        if subset:
            band_summary[band] = {
                "n": len(subset),
                "avg_price": float(np.mean([x["medv"] for x in subset])),
                "avg_rm": float(np.mean([x["rm"] for x in subset])),
                "avg_lstat": float(np.mean([x["lstat"] for x in subset])),
            }

    # Room category summary
    room_summary = {}
    for cat in ["5 or fewer", "6", "7+"]:
        subset = [r for r in rows if r["rooms_category"] == cat]
        if subset:
            room_summary[cat] = {
                "n": len(subset),
                "avg_price": float(np.mean([x["medv"] for x in subset])),
            }

    # What-if baseline and scenarios (using the regression equation)
    means = {c: float(np.mean([r[c] for r in rows])) for c in HOUSE_COLUMNS}
    beta = dict(zip(["intercept", "rm", "lstat", "ptratio"], model["beta"]))

    def predict(rm, lstat, ptratio):
        return beta["intercept"] + beta["rm"] * rm + beta["lstat"] * lstat + beta["ptratio"] * ptratio

    baseline = {
        "rm": means["rm"],
        "lstat": means["lstat"],
        "ptratio": means["ptratio"],
    }
    scenarios = {
        "Base case (averages)": predict(baseline["rm"], baseline["lstat"], baseline["ptratio"]),
        "Optimistic (7.0 rooms, low LSTAT)": predict(7.0, 5.0, baseline["ptratio"]),
        "Pessimistic (5.0 rooms, high LSTAT)": predict(5.0, 25.0, baseline["ptratio"]),
        "Large home (7.5 rooms)": predict(7.5, baseline["lstat"], baseline["ptratio"]),
        "High poverty area (LSTAT 30)": predict(baseline["rm"], 30.0, baseline["ptratio"]),
        "High pupil-teacher ratio (22)": predict(baseline["rm"], baseline["lstat"], 22.0),
    }

    # One-way sensitivity: RM 4.0 .. 8.0
    rm_grid = [4.0 + i * 0.5 for i in range(9)]
    rm_sensitivity = [{"rm": x, "predicted_price": predict(x, baseline["lstat"], baseline["ptratio"])} for x in rm_grid]
    lstat_grid = [2.0 + i * 2.0 for i in range(15)]
    lstat_sensitivity = [{"lstat": x, "predicted_price": predict(baseline["rm"], x, baseline["ptratio"])} for x in lstat_grid]

    # Two-way data table around the baseline
    rm_values = [5.0, 5.5, 6.0, 6.5, 7.0, 7.5, 8.0]
    lstat_values = [3.0, 5.0, 8.0, 12.0, 16.0, 20.0, 25.0, 30.0]
    two_way = []
    for lv in lstat_values:
        row = {"lstat": lv}
        for rv in rm_values:
            row[f"rm_{rv}"] = predict(rv, lv, baseline["ptratio"])
        two_way.append(row)

    # Monte Carlo: bootstrap rows + residual noise (5,000 simulations)
    rng = np.random.default_rng(42)
    sims = []
    residuals = np.array(model["residuals"])
    for _ in range(5000):
        idx = rng.integers(0, len(rows))
        r = rows[idx]
        price = predict(r["rm"], r["lstat"], r["ptratio"]) + rng.choice(residuals)
        sims.append(max(0.0, price))
    sims = np.array(sims)
    monte = {
        "n": len(sims),
        "mean": float(sims.mean()),
        "median": float(np.median(sims)),
        "sd": float(sims.std(ddof=1)),
        "p05": float(np.percentile(sims, 5)),
        "p25": float(np.percentile(sims, 25)),
        "p75": float(np.percentile(sims, 75)),
        "p95": float(np.percentile(sims, 95)),
        "prob_above_25": float((sims > 25).mean()),
        "prob_above_30": float((sims > 30).mean()),
        "prob_below_15": float((sims < 15).mean()),
    }

    return {
        "rows": len(rows),
        "duplicates": len(rows) - len(set(tuple(r[c] for c in HOUSE_COLUMNS) for r in rows)),
        "medv_at_ceiling": int(sum(1 for x in medv if x >= 50)),
        "descriptive": desc,
        "corr_table": corr_table,
        "medv_corr": dict(sorted(medv_corr.items(), key=lambda x: -abs(x[1]))),
        "regression": model,
        "price_band_summary": band_summary,
        "room_summary": room_summary,
        "means": means,
        "baseline": baseline,
        "scenarios": scenarios,
        "rm_sensitivity": rm_sensitivity,
        "lstat_sensitivity": lstat_sensitivity,
        "two_way": two_way,
        "two_way_rm_values": rm_values,
        "two_way_lstat_values": lstat_values,
        "monte_carlo": monte,
        "sims": sims.tolist(),
    }


# ---------------------------------------------------------------------------
# 4. Iris
# ---------------------------------------------------------------------------

def clean_iris():
    raw = read_csv(RAW / "iris.csv")
    rows = []
    seen = set()
    duplicates = 0
    for r in raw:
        row = {
            "sepal_length": to_float(r["sepal_length"]),
            "sepal_width": to_float(r["sepal_width"]),
            "petal_length": to_float(r["petal_length"]),
            "petal_width": to_float(r["petal_width"]),
            "species": clean_text(r["species"]).lower().capitalize(),
        }
        key = tuple(row.values())
        if key in seen:
            duplicates += 1
            continue
        seen.add(key)
        row["petal_area"] = round(row["petal_length"] * row["petal_width"], 3)
        row["sepal_area"] = round(row["sepal_length"] * row["sepal_width"], 3)
        row["petal_ratio"] = round(row["petal_length"] / row["petal_width"], 3) if row["petal_width"] else None
        rows.append(row)

    fields = list(rows[0].keys())
    write_csv(CLEAN / "iris_cleaned.csv", rows, fields)

    species = sorted(set(r["species"] for r in rows))
    desc = {}
    for s in species:
        subset = [r for r in rows if r["species"] == s]
        desc[s] = {
            "n": len(subset),
            "sepal_length": describe([x["sepal_length"] for x in subset]),
            "sepal_width": describe([x["sepal_width"] for x in subset]),
            "petal_length": describe([x["petal_length"] for x in subset]),
            "petal_width": describe([x["petal_width"] for x in subset]),
            "petal_area": describe([x["petal_area"] for x in subset]),
        }

    # ANOVA petal length by species
    groups = [[r["petal_length"] for r in rows if r["species"] == s] for s in species]
    f_stat, p_value = stats.f_oneway(*groups)
    # effect size eta squared
    grand_mean = np.mean([r["petal_length"] for r in rows])
    ss_between = sum(len(g) * (np.mean(g) - grand_mean) ** 2 for g in groups)
    ss_total = sum((x - grand_mean) ** 2 for x in [r["petal_length"] for r in rows])
    eta2 = float(ss_between / ss_total)

    # Pairwise t-tests with Bonferroni correction
    pairwise = []
    for i in range(len(species)):
        for j in range(i + 1, len(species)):
            t, p = stats.ttest_ind(groups[i], groups[j], equal_var=False)
            pairwise.append({
                "group_a": species[i],
                "group_b": species[j],
                "t": float(t),
                "p": float(p),
                "p_bonferroni": float(min(1.0, p * 3)),
            })

    # Correlation matrix
    num_cols = ["sepal_length", "sepal_width", "petal_length", "petal_width"]
    matrix = np.array([[r[c] for c in num_cols] for r in rows], dtype=float)
    corr = np.corrcoef(matrix, rowvar=False)
    corr_table = {c1: {c2: float(corr[i, j]) for j, c2 in enumerate(num_cols)} for i, c1 in enumerate(num_cols)}

    overall_desc = {c: describe([r[c] for r in rows]) for c in num_cols}

    return {
        "rows_raw": len(raw),
        "rows": len(rows),
        "duplicates_removed": duplicates,
        "species_counts": dict(Counter(r["species"] for r in rows)),
        "descriptive_by_species": desc,
        "overall_descriptive": overall_desc,
        "anova_petal_length": {
            "f": float(f_stat),
            "p": float(p_value),
            "eta_squared": eta2,
            "groups": species,
        },
        "pairwise_petal_length": pairwise,
        "corr_table": corr_table,
    }


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    print("Cleaning sentiment ...")
    sentiment = clean_sentiment()
    print("  rows:", sentiment["rows_clean"], "polarity:", sentiment["polarity_counts"])

    print("Cleaning churn ...")
    churn = clean_churn()
    print("  rows:", churn["rows"], "churn rate:", round(churn["churn_rate"] * 100, 2), "%")

    print("Cleaning house ...")
    house = clean_house()
    print("  rows:", house["rows"], "R2:", round(house["regression"]["r2"], 4))

    print("Cleaning iris ...")
    iris = clean_iris()
    print("  rows:", iris["rows"], "duplicates removed:", iris["duplicates_removed"])

    # Remove the large simulation array from the JSON; keep a compact summary.
    house_json = {k: v for k, v in house.items() if k != "sims"}
    house_json["sims_summary"] = {
        "p10": float(np.percentile(house["sims"], 10)),
        "p50": float(np.percentile(house["sims"], 50)),
        "p90": float(np.percentile(house["sims"], 90)),
    }

    metrics = {
        "project": "Codveda Advanced Excel & Data Analysis Internship",
        "generated": "2026-12-04",
        "sentiment": sentiment,
        "churn": churn,
        "house": house_json,
        "iris": iris,
        "cleaning_log": [
            {"dataset": "Sentiment", "issue": "Two unnamed index columns", "count": 2, "action": "Removed; kept meaningful fields", "excel_function": "Delete columns / Text to Columns"},
            {"dataset": "Sentiment", "issue": "Leading/trailing/inner whitespace in text, platform, country, labels", "count": sentiment["rows_raw"], "action": "Trimmed and collapsed whitespace", "excel_function": "TRIM, CLEAN, SUBSTITUTE"},
            {"dataset": "Sentiment", "issue": "Inconsistent sentiment labels", "count": sentiment["raw_label_count"], "action": f"Standardised to {len(set(r['polarity'] for r in read_csv(CLEAN / 'sentiment_label_map.csv')))} polarity classes and cleaned emotions", "excel_function": "XLOOKUP / INDEX-MATCH mapping table"},
            {"dataset": "Sentiment", "issue": "Platform/country variants (e.g. 'Twitter  ', ' USA ')", "count": len(sentiment["platform_fixes"]) + len(sentiment["country_fixes"]), "action": "Standardised category names", "excel_function": "TRIM, PROPER, Find & Replace"},
            {"dataset": "Sentiment", "issue": "Numeric fields stored as text with .0", "count": sentiment["rows_raw"], "action": "Converted to numbers; added engagement metric", "excel_function": "VALUE / Number Format"},
            {"dataset": "Sentiment", "issue": "Exact duplicate records", "count": sentiment["duplicates_removed"], "action": "Removed exact duplicates", "excel_function": "Remove Duplicates"},
            {"dataset": "Churn", "issue": "Data split across two files (80% / 20%)", "count": 2, "action": f"Combined into one {churn['rows']:,}-row table with a source flag", "excel_function": "Power Query Append / Copy-Paste"},
            {"dataset": "Churn", "issue": "Churn stored as TRUE/FALSE text", "count": churn["rows"], "action": "Converted to 1/0 and added a readable label", "excel_function": "IF, --, VALUE"},
            {"dataset": "Churn", "issue": "Duplicate customer records", "count": churn["duplicates_removed"], "action": "Checked and removed exact duplicates", "excel_function": "Remove Duplicates"},
            {"dataset": "Churn", "issue": "No total usage/charge measures", "count": churn["rows"], "action": "Added total minutes, calls, charge, average rate and high-value flag", "excel_function": "SUM, AVERAGE, IF"},
            {"dataset": "House", "issue": "No header row; whitespace-delimited values", "count": 506, "action": "Added the 14 standard Boston housing headers", "excel_function": "Text to Columns / Power Query"},
            {"dataset": "House", "issue": "Prices capped at $50k", "count": house["medv_at_ceiling"], "action": "Flagged as censored, not deleted; noted in report", "excel_function": "IF, COUNTIF"},
            {"dataset": "House", "issue": "No price/room bands for analysis", "count": house["rows"], "action": "Added price band, room category and log price", "excel_function": "IFS / VLOOKUP"},
            {"dataset": "Iris", "issue": "Exact duplicate rows", "count": iris["duplicates_removed"], "action": "Removed duplicates", "excel_function": "Remove Duplicates"},
            {"dataset": "Iris", "issue": "Species capitalisation inconsistent (potential)", "count": iris["rows"], "action": "Standardised to Setosa / Versicolor / Virginica", "excel_function": "PROPER, TRIM"},
        ],
    }

    with open(OUT / "metrics.json", "w", encoding="utf-8") as f:
        json.dump(py(metrics), f, indent=2, ensure_ascii=False)

    print("\nSaved:")
    print("  data/cleaned/*.csv")
    print("  report_assets/metrics.json")
    print("\nKey numbers:")
    print("  Sentiment rows:", sentiment["rows_clean"], sentiment["polarity_counts"])
    print("  Churn rate:", f"{churn['churn_rate']*100:.2f}%", "95% CI", [round(x*100, 2) for x in churn["churn_ci"]])
    print("  House regression R2:", round(house["regression"]["r2"], 4))
    print("  Iris ANOVA p:", iris["anova_petal_length"]["p"])


if __name__ == "__main__":
    main()
