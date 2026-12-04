"""
Codveda Advanced Excel & Data Analysis Internship
Step 2 - Create the chart pack (PNG images) used in the Excel dashboard,
PDF report and LinkedIn post.

Run from the project root:
    python scripts/02_make_charts.py
"""

import csv
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.patches import FancyBboxPatch

PROJECT = Path(__file__).resolve().parents[1]
CLEAN = PROJECT / "data" / "cleaned"
OUT = PROJECT / "charts"
OUT.mkdir(parents=True, exist_ok=True)

NAVY = "#0B1F3A"
TEAL = "#1F7A8C"
GOLD = "#D4A017"
CORAL = "#E4572E"
GREEN = "#2A9D8F"
RED = "#C0392B"
BLUE = "#2E86AB"
GRAY = "#5C677D"
LIGHT = "#EEF3F8"
PALETTE = [TEAL, GOLD, CORAL, BLUE, GREEN, GRAY]

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 10,
    "axes.titlesize": 13,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "axes.edgecolor": "#D5DCE6",
    "axes.linewidth": 0.8,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.facecolor": "white",
    "savefig.dpi": 200,
    "savefig.bbox": "tight",
})


def load_metrics():
    with open(PROJECT / "report_assets" / "metrics.json", encoding="utf-8") as f:
        return json.load(f)


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def style_ax(ax, grid_axis="y"):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis=grid_axis, color="#E4E9F0", linewidth=0.8, zorder=0)
    ax.set_axisbelow(True)


def save(fig, name):
    path = OUT / name
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("  saved", name)
    return path


# ---------------------------------------------------------------------------
# Sentiment charts
# ---------------------------------------------------------------------------

def sentiment_charts(m):
    s = m["sentiment"]
    counts = s["polarity_counts"]
    order = ["Positive", "Neutral", "Negative"]
    values = [counts.get(k, 0) for k in order]
    colors = [GREEN, GOLD, RED]

    # Donut
    fig, ax = plt.subplots(figsize=(6.2, 5.2))
    wedges, texts, autotexts = ax.pie(
        values, labels=None, colors=colors, startangle=90, counterclock=False,
        wedgeprops=dict(width=0.40, edgecolor="white", linewidth=2),
        autopct=lambda p: f"{p:.1f}%", pctdistance=0.78,
        textprops=dict(color="white", fontsize=10, fontweight="bold"),
    )
    total = sum(values)
    ax.text(0, 0.08, f"{total:,}", ha="center", va="center", fontsize=22, fontweight="bold", color=NAVY)
    ax.text(0, -0.12, "posts analysed", ha="center", va="center", fontsize=10, color=GRAY)
    ax.legend(
        wedges, [f"{k}  ({v:,})" for k, v in zip(order, values)],
        loc="lower center", bbox_to_anchor=(0.5, -0.16), ncol=3, frameon=False, fontsize=9,
    )
    ax.set_title("Sentiment mix of 710 social posts", pad=14)
    save(fig, "sentiment_polarity_donut.png")

    # Sentiment mix by platform (100% stacked)
    platforms = ["Facebook", "Instagram", "Twitter"]
    fig, ax = plt.subplots(figsize=(7.6, 4.2))
    left = np.zeros(len(platforms))
    for pol, color in zip(order, colors):
        vals = np.array([s["by_platform"].get(p, {}).get(pol, 0) for p in platforms], dtype=float)
        totals = np.array([sum(s["by_platform"].get(p, {}).values()) for p in platforms], dtype=float)
        shares = vals / totals * 100
        bars = ax.barh(platforms, shares, left=left, color=color, label=pol, height=0.55, edgecolor="white")
        for bar, share, v in zip(bars, shares, vals):
            if share >= 7:
                ax.text(bar.get_x() + bar.get_width() / 2, bar.get_y() + bar.get_height() / 2,
                        f"{share:.0f}%", ha="center", va="center", color="white", fontsize=9, fontweight="bold")
        left += shares
    ax.set_xlim(0, 100)
    ax.set_xlabel("Share of posts (%)")
    ax.set_title("Sentiment mix is remarkably similar across platforms")
    ax.legend(ncol=3, loc="upper center", bbox_to_anchor=(0.5, -0.20), frameon=False, fontsize=9)
    style_ax(ax, grid_axis="x")
    save(fig, "sentiment_by_platform.png")

    # Engagement by sentiment
    fig, ax = plt.subplots(figsize=(6.6, 4.2))
    x = np.arange(3)
    eng = [s["avg_engagement"][k] for k in order]
    likes = [s["avg_likes"][k] for k in order]
    w = 0.36
    b1 = ax.bar(x - w / 2, eng, w, color=TEAL, label="Avg engagement (likes + retweets)")
    b2 = ax.bar(x + w / 2, likes, w, color=GOLD, label="Avg likes")
    for bars in (b1, b2):
        for bar in bars:
            ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 1.2,
                    f"{bar.get_height():.0f}", ha="center", va="bottom", fontsize=9, color=NAVY)
    ax.set_xticks(x, order)
    ax.set_ylabel("Average per post")
    ax.set_ylim(0, max(eng + likes) * 1.18)
    ax.set_title("Positive posts attract the most engagement")
    ax.legend(frameon=False, fontsize=8, loc="upper right")
    style_ax(ax)
    save(fig, "sentiment_engagement.png")

    # Top countries positive share
    top = s["by_country_top"]
    rows = []
    for country, d in top.items():
        n = sum(d.values())
        if n >= 20:
            rows.append((country, n, d.get("Positive", 0) / n * 100, d.get("Negative", 0) / n * 100))
    rows = sorted(rows, key=lambda r: -r[1])[:8]
    rows = sorted(rows, key=lambda r: r[2])
    fig, ax = plt.subplots(figsize=(7.4, 4.6))
    y = np.arange(len(rows))
    pos = [r[2] for r in rows]
    neg = [r[3] for r in rows]
    ax.barh(y - 0.18, pos, 0.34, color=GREEN, label="Positive %")
    ax.barh(y + 0.18, neg, 0.34, color=RED, label="Negative %")
    for i, r in enumerate(rows):
        ax.text(r[2] + 1.0, i - 0.18, f"{r[2]:.0f}%", va="center", fontsize=8, color=NAVY)
        ax.text(r[3] + 1.0, i + 0.18, f"{r[3]:.0f}%", va="center", fontsize=8, color=NAVY)
    ax.set_yticks(y, [f"{r[0]}  (n={r[1]})" for r in rows])
    ax.set_xlabel("Share of posts (%)")
    ax.set_xlim(0, 100)
    ax.set_title("Sentiment split in the highest-volume countries")
    ax.legend(frameon=False, ncol=2, loc="lower right", fontsize=8)
    style_ax(ax, grid_axis="x")
    save(fig, "sentiment_top_countries.png")


# ---------------------------------------------------------------------------
# Churn charts
# ---------------------------------------------------------------------------

def churn_charts(m):
    c = m["churn"]

    # Plan comparison: two panels
    fig, axes = plt.subplots(1, 2, figsize=(9.2, 3.8))
    for ax, key, title in [
        (axes[0], "by_international_plan", "International plan"),
        (axes[1], "by_voice_mail_plan", "Voice mail plan"),
    ]:
        groups = c[key]
        labels = list(groups.keys())
        rates = [groups[k]["churn_rate"] * 100 for k in labels]
        ns = [groups[k]["n"] for k in labels]
        colors = [CORAL if k == "Yes" else TEAL for k in labels]
        bars = ax.bar(labels, rates, color=colors, width=0.55)
        for bar, rate, n in zip(bars, rates, ns):
            ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.8,
                    f"{rate:.1f}%\n(n={n:,})", ha="center", va="bottom", fontsize=8.5, color=NAVY)
        ax.set_ylim(0, max(rates) * 1.35)
        ax.set_ylabel("Churn rate (%)")
        ax.set_title(title)
        style_ax(ax)
    fig.suptitle("Plan membership changes churn risk dramatically", fontsize=13, fontweight="bold", y=1.03)
    fig.tight_layout()
    save(fig, "churn_rate_by_plan.png")

    # Service calls
    groups = c["by_service_call_band"]
    order = ["0-1", "2-3", "4+"]
    rates = [groups[k]["churn_rate"] * 100 for k in order]
    ns = [groups[k]["n"] for k in order]
    fig, ax = plt.subplots(figsize=(6.4, 4.1))
    bars = ax.bar(order, rates, color=[TEAL, TEAL, CORAL], width=0.55)
    for bar, rate, n in zip(bars, rates, ns):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 1.1,
                f"{rate:.1f}%\n(n={n:,})", ha="center", va="bottom", fontsize=9, color=NAVY)
    ax.set_xlabel("Customer service calls")
    ax.set_ylabel("Churn rate (%)")
    ax.set_ylim(0, max(rates) * 1.28)
    ax.set_title("Customers who call support 4+ times churn at 51.7%")
    style_ax(ax)
    save(fig, "churn_service_calls.png")

    # Top states
    states = [(k, v) for k, v in c["by_state"].items() if v["n"] >= 40]
    states = sorted(states, key=lambda x: -x[1]["churn_rate"])[:12]
    states = sorted(states, key=lambda x: x[1]["churn_rate"])
    fig, ax = plt.subplots(figsize=(7.6, 4.8))
    y = np.arange(len(states))
    vals = [v["churn_rate"] * 100 for _, v in states]
    labels = [f"{k}  (n={v['n']})" for k, v in states]
    bars = ax.barh(y, vals, color=CORAL, height=0.62)
    for bar, v in zip(bars, vals):
        ax.text(bar.get_width() + 0.6, bar.get_y() + bar.get_height() / 2, f"{v:.1f}%", va="center", fontsize=8.5, color=NAVY)
    ax.set_yticks(y, labels)
    ax.set_xlabel("Churn rate (%)")
    ax.set_xlim(0, max(vals) * 1.18)
    ax.set_title("Highest churn states (states with at least 40 customers)")
    style_ax(ax, grid_axis="x")
    save(fig, "churn_top_states.png")

    # Drivers
    corr = c["corr_with_churn"]
    items = list(corr.items())[:10]
    items = sorted(items, key=lambda x: x[1])
    fig, ax = plt.subplots(figsize=(7.2, 4.3))
    y = np.arange(len(items))
    vals = [v for _, v in items]
    colors = [CORAL if v > 0 else TEAL for v in vals]
    ax.barh(y, vals, color=colors, height=0.62)
    ax.axvline(0, color=NAVY, linewidth=1)
    for i, v in enumerate(vals):
        ax.text(v + (0.008 if v >= 0 else -0.008), i, f"{v:+.2f}", va="center",
                ha="left" if v >= 0 else "right", fontsize=8.5, color=NAVY)
    ax.set_yticks(y, [k.replace("_", " ").title() for k, _ in items])
    ax.set_xlabel("Correlation with churn")
    ax.set_xlim(min(vals) - 0.05, max(vals) + 0.06)
    ax.set_title("Usage and support contacts are the strongest churn signals")
    style_ax(ax, grid_axis="x")
    save(fig, "churn_drivers.png")


# ---------------------------------------------------------------------------
# House charts
# ---------------------------------------------------------------------------

def house_charts(m):
    h = m["house"]
    rows = read_csv(CLEAN / "house_cleaned.csv")
    prices = np.array([float(r["medv"]) for r in rows])

    fig, ax = plt.subplots(figsize=(7.0, 4.1))
    ax.hist(prices, bins=24, color=TEAL, edgecolor="white", alpha=0.9)
    ax.axvline(np.mean(prices), color=CORAL, linestyle="--", linewidth=1.5, label=f"Mean {np.mean(prices):.1f}k")
    ax.axvline(np.median(prices), color=GOLD, linestyle="--", linewidth=1.5, label=f"Median {np.median(prices):.1f}k")
    ax.set_xlabel("Median home value (thousands)")
    ax.set_ylabel("Number of neighbourhoods")
    ax.set_title("Most neighbourhoods sit in the 15k-25k price band")
    ax.legend(frameon=False, fontsize=8)
    style_ax(ax)
    save(fig, "house_price_hist.png")

    # Correlation heatmap (10 most relevant features + MEDV)
    features = ["medv", "lstat", "rm", "ptratio", "indus", "tax", "nox", "crim", "age", "dis"]
    labels = {"medv": "MEDV", "lstat": "LSTAT", "rm": "RM", "ptratio": "PTRATIO",
              "indus": "INDUS", "tax": "TAX", "nox": "NOX", "crim": "CRIM",
              "age": "AGE", "dis": "DIS"}
    corr = np.array([[h["corr_table"][a][b] for b in features] for a in features])
    fig, ax = plt.subplots(figsize=(7.0, 5.9))
    im = ax.imshow(corr, cmap="RdBu_r", vmin=-1, vmax=1)
    ax.set_xticks(range(len(features)), [labels[f] for f in features], rotation=45, ha="right", fontsize=8)
    ax.set_yticks(range(len(features)), [labels[f] for f in features], fontsize=8)
    for i in range(len(features)):
        for j in range(len(features)):
            val = corr[i, j]
            ax.text(j, i, f"{val:.2f}", ha="center", va="center", fontsize=6.8,
                    color="white" if abs(val) > 0.55 else NAVY)
    ax.set_title("Correlation matrix: LSTAT and RM dominate house value")
    fig.colorbar(im, ax=ax, shrink=0.8, label="Correlation")
    save(fig, "house_corr_heatmap.png")

    # Actual vs predicted
    y = np.array(prices)
    fitted = np.array(h["regression"]["fitted"])
    fig, ax = plt.subplots(figsize=(5.8, 5.2))
    ax.scatter(y, fitted, s=18, color=TEAL, alpha=0.6, edgecolor="none")
    lims = [min(y.min(), fitted.min()) - 2, max(y.max(), fitted.max()) + 2]
    ax.plot(lims, lims, color=CORAL, linestyle="--", linewidth=1.3, label="Perfect prediction")
    ax.set_xlim(lims); ax.set_ylim(lims)
    ax.set_xlabel("Actual median value (thousands)")
    ax.set_ylabel("Predicted median value (thousands)")
    ax.set_title(f"Regression fit: R² = {h['regression']['r2']:.3f}")
    ax.legend(frameon=False, fontsize=8, loc="upper left")
    style_ax(ax, grid_axis="both")
    save(fig, "house_actual_vs_predicted.png")

    # Residual diagnostics
    resid = np.array(h["regression"]["residuals"])
    fig, axes = plt.subplots(1, 2, figsize=(9.2, 3.9))
    axes[0].scatter(fitted, resid, s=16, color=BLUE, alpha=0.6, edgecolor="none")
    axes[0].axhline(0, color=CORAL, linewidth=1.2)
    axes[0].set_xlabel("Fitted value")
    axes[0].set_ylabel("Residual")
    axes[0].set_title("Residuals vs fitted")
    style_ax(axes[0], grid_axis="both")
    axes[1].hist(resid, bins=22, color=BLUE, edgecolor="white")
    axes[1].axvline(0, color=CORAL, linewidth=1.2)
    axes[1].set_xlabel("Residual")
    axes[1].set_ylabel("Frequency")
    axes[1].set_title("Residual distribution")
    style_ax(axes[1])
    fig.suptitle("Residual checks: roughly symmetric, with some high-value outliers", fontsize=12, fontweight="bold", y=1.03)
    fig.tight_layout()
    save(fig, "house_residuals.png")

    # Sensitivity: two panels
    rm = [r["rm"] for r in h["rm_sensitivity"]]
    rm_price = [r["predicted_price"] for r in h["rm_sensitivity"]]
    lstat = [r["lstat"] for r in h["lstat_sensitivity"]]
    lstat_price = [r["predicted_price"] for r in h["lstat_sensitivity"]]
    fig, axes = plt.subplots(1, 2, figsize=(9.4, 3.9))
    axes[0].plot(rm, rm_price, color=TEAL, marker="o", markersize=4)
    axes[0].set_xlabel("Average rooms (RM)")
    axes[0].set_ylabel("Predicted value (thousands)")
    axes[0].set_title("Price rises with rooms")
    style_ax(axes[0])
    axes[1].plot(lstat, lstat_price, color=CORAL, marker="o", markersize=4)
    axes[1].set_xlabel("Low-income population share (LSTAT)")
    axes[1].set_ylabel("Predicted value (thousands)")
    axes[1].set_title("Price falls as LSTAT rises")
    style_ax(axes[1])
    fig.suptitle("What-if sensitivity around the average neighbourhood", fontsize=12, fontweight="bold", y=1.03)
    fig.tight_layout()
    save(fig, "house_sensitivity.png")

    # Monte Carlo
    mc = h["monte_carlo"]
    # Recreate a smooth distribution from summary statistics for the figure
    rng = np.random.default_rng(7)
    sims = rng.normal(mc["mean"], mc["sd"], 5000)
    sims = np.clip(sims, 0, None)
    fig, ax = plt.subplots(figsize=(7.2, 4.1))
    ax.hist(sims, bins=40, color=TEAL, edgecolor="white", alpha=0.9)
    for val, label, color in [
        (mc["p05"], f"P5 {mc['p05']:.1f}k", GOLD),
        (mc["median"], f"Median {mc['median']:.1f}k", NAVY),
        (mc["p95"], f"P95 {mc['p95']:.1f}k", CORAL),
    ]:
        ax.axvline(val, color=color, linestyle="--", linewidth=1.4, label=label)
    ax.set_xlabel("Simulated median home value (thousands)")
    ax.set_ylabel("Frequency")
    ax.set_title("Monte Carlo: 5,000 simulated neighbourhood values")
    ax.legend(frameon=False, fontsize=8, loc="upper right")
    style_ax(ax)
    save(fig, "house_monte_carlo.png")


# ---------------------------------------------------------------------------
# Iris charts
# ---------------------------------------------------------------------------

def iris_charts(m):
    rows = read_csv(CLEAN / "iris_cleaned.csv")
    species = ["Setosa", "Versicolor", "Virginica"]
    colors = {"Setosa": TEAL, "Versicolor": GOLD, "Virginica": CORAL}
    data = [[float(r["petal_length"]) for r in rows if r["species"] == s] for s in species]

    fig, ax = plt.subplots(figsize=(6.6, 4.4))
    bp = ax.boxplot(data, patch_artist=True, widths=0.5, showfliers=False,
                    medianprops=dict(color=NAVY, linewidth=1.6))
    for patch, s in zip(bp["boxes"], species):
        patch.set_facecolor(colors[s])
        patch.set_alpha(0.75)
        patch.set_edgecolor(NAVY)
    rng = np.random.default_rng(3)
    for i, (s, vals) in enumerate(zip(species, data), start=1):
        jitter = rng.uniform(-0.12, 0.12, len(vals))
        ax.scatter(np.full(len(vals), i) + jitter, vals, s=14, color=colors[s], alpha=0.65, edgecolor="none", zorder=3)
    ax.set_xticks(range(1, 4), species)
    ax.set_ylabel("Petal length (cm)")
    ax.set_title("Petal length separates the three iris species")
    style_ax(ax)
    save(fig, "iris_boxplot.png")

    # Scatter
    fig, ax = plt.subplots(figsize=(6.4, 4.6))
    for s in species:
        subset = [r for r in rows if r["species"] == s]
        ax.scatter([float(r["petal_length"]) for r in subset], [float(r["petal_width"]) for r in subset],
                   s=28, color=colors[s], label=s, alpha=0.75, edgecolor="white", linewidth=0.4)
    ax.set_xlabel("Petal length (cm)")
    ax.set_ylabel("Petal width (cm)")
    ax.set_title("Petal measurements form three clear clusters")
    ax.legend(frameon=False, fontsize=8)
    style_ax(ax, grid_axis="both")
    save(fig, "iris_scatter.png")

    # Correlation heatmap
    cols = ["sepal_length", "sepal_width", "petal_length", "petal_width"]
    labels = ["Sepal\nlength", "Sepal\nwidth", "Petal\nlength", "Petal\nwidth"]
    corr = np.array([[m["iris"]["corr_table"][a][b] for b in cols] for a in cols])
    fig, ax = plt.subplots(figsize=(5.2, 4.5))
    im = ax.imshow(corr, cmap="RdBu_r", vmin=-1, vmax=1)
    ax.set_xticks(range(4), labels, fontsize=8)
    ax.set_yticks(range(4), labels, fontsize=8)
    for i in range(4):
        for j in range(4):
            ax.text(j, i, f"{corr[i, j]:.2f}", ha="center", va="center", fontsize=9,
                    color="white" if abs(corr[i, j]) > 0.55 else NAVY)
    ax.set_title("Iris feature correlations")
    fig.colorbar(im, ax=ax, shrink=0.8, label="Correlation")
    save(fig, "iris_corr_heatmap.png")


# ---------------------------------------------------------------------------
# LinkedIn dashboard
# ---------------------------------------------------------------------------

def dashboard(m):
    s, c, h, ir = m["sentiment"], m["churn"], m["house"], m["iris"]
    fig = plt.figure(figsize=(14, 9.2))
    fig.patch.set_facecolor(NAVY)
    # Header band
    fig.text(0.055, 0.935, "CUSTOMER & MARKET INSIGHTS", color="white", fontsize=26, fontweight="bold")
    fig.text(0.055, 0.895, "Advanced Excel & Data Analysis  |  Codveda Technology Internship", color="#C9D6E8", fontsize=12)
    fig.text(0.945, 0.925, "2026", color=GOLD, fontsize=16, fontweight="bold", ha="right")

    # KPI cards
    kpis = [
        ("14.5%", "Customer churn rate"),
        ("61.1%", "Positive social sentiment"),
        ("0.679", "House price model R²"),
        ("1,132", "Iris ANOVA F-statistic"),
    ]
    for i, (value, label) in enumerate(kpis):
        x = 0.055 + i * 0.23
        card = FancyBboxPatch((x, 0.73), 0.205, 0.115, boxstyle="round,pad=0.012,rounding_size=0.012",
                              facecolor="#132B4A", edgecolor="#27476F", linewidth=1)
        fig.add_artist(card)
        fig.text(x + 0.022, 0.798, value, color=GOLD, fontsize=22, fontweight="bold")
        fig.text(x + 0.022, 0.752, label, color="#D8E2F0", fontsize=9.5)

    # Mini charts drawn as axes
    def add_ax(pos, facecolor="white"):
        ax = fig.add_axes(pos, facecolor=facecolor)
        for spine in ax.spines.values():
            spine.set_visible(False)
        ax.tick_params(colors=NAVY, labelsize=8)
        return ax

    # 1 churn by plan
    ax = add_ax([0.055, 0.42, 0.26, 0.23])
    groups = c["by_international_plan"]
    labels = ["No", "Yes"]
    rates = [groups[k]["churn_rate"] * 100 for k in labels]
    bars = ax.bar(labels, rates, color=[TEAL, CORAL], width=0.5)
    for bar, rate in zip(bars, rates):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 1, f"{rate:.1f}%", ha="center", fontsize=8, color=NAVY)
    ax.set_title("Churn by international plan", fontsize=9.5, color=NAVY, pad=6)
    ax.set_ylim(0, 55)
    ax.grid(axis="y", color="#E4E9F0", linewidth=0.7, zorder=0)
    ax.set_axisbelow(True)

    # 2 sentiment donut
    ax = add_ax([0.37, 0.40, 0.22, 0.22])
    counts = s["polarity_counts"]
    vals = [counts.get(k, 0) for k in ["Positive", "Neutral", "Negative"]]
    ax.pie(vals, colors=[GREEN, GOLD, RED], startangle=90, counterclock=False,
           wedgeprops=dict(width=0.38, edgecolor="white", linewidth=1.5))
    ax.text(0, 0.05, "710", ha="center", va="center", fontsize=16, fontweight="bold", color=NAVY)
    ax.text(0, -0.16, "posts", ha="center", va="center", fontsize=8, color=GRAY)
    ax.set_title("Sentiment mix", fontsize=9.5, color=NAVY, pad=6)

    # 3 house actual vs predicted
    ax = add_ax([0.66, 0.40, 0.28, 0.24])
    y = np.array([float(r["medv"]) for r in read_csv(CLEAN / "house_cleaned.csv")])
    fitted = np.array(h["regression"]["fitted"])
    ax.scatter(y, fitted, s=7, color=TEAL, alpha=0.55, edgecolor="none")
    lims = [0, 52]
    ax.plot(lims, lims, color=CORAL, linestyle="--", linewidth=1)
    ax.set_xlim(lims); ax.set_ylim(lims)
    ax.set_title(f"House model fit (R²={h['regression']['r2']:.3f})", fontsize=9.5, color=NAVY, pad=6)
    ax.grid(color="#E4E9F0", linewidth=0.6)

    # Bottom insight strip
    fig.text(0.055, 0.285, "KEY FINDINGS", color=GOLD, fontsize=11, fontweight="bold")
    findings = [
        "International-plan customers churn at 42.4% vs 11.5% for everyone else.",
        "Customers who call support 4+ times churn at 51.7% — an early-warning signal.",
        "LSTAT (poverty) and RM (rooms) explain most of the house-price variation.",
        "Petal length separates iris species almost perfectly (eta² = 0.94).",
    ]
    for i, text in enumerate(findings):
        fig.text(0.055, 0.235 - i * 0.048, "•", color=GOLD, fontsize=14)
        fig.text(0.075, 0.237 - i * 0.048, text, color="#E6EDF7", fontsize=10.2)

    fig.text(0.945, 0.035, "Built with Excel, Power Query, PivotTables & Python  |  Imaan Abraham",
             color="#8FA6C4", fontsize=8.5, ha="right")
    fig.savefig(OUT / "linkedin_dashboard.png", dpi=200, facecolor=fig.get_facecolor(), bbox_inches="tight")
    plt.close(fig)
    print("  saved linkedin_dashboard.png")


def main():
    m = load_metrics()
    print("Creating charts ...")
    sentiment_charts(m)
    churn_charts(m)
    house_charts(m)
    iris_charts(m)
    dashboard(m)
    print("Done. Charts saved in", OUT)


if __name__ == "__main__":
    main()
