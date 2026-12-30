# Task 2 — Pivot Tables, Pivot Charts & Dashboards

**Level 2 · Task 2 (Core submission)** · [← Project website](../../index.html) · [All datasets](../DATASETS.md)

## Objective

Build interactive, decision-ready dashboards that turn the cleaned churn and sentiment tables into
segmented KPIs, native Excel PivotTables and PivotCharts — so a stakeholder can see *who* is
churning, *why*, and *where* sentiment is strongest without reading raw rows.

## Explanation & scope

Two complementary layers are implemented:

1. **Formula-driven dashboards** (`10_Churn_Pivot_Dashboard`, `12_Sentiment_Dashboard`): live
   `COUNTIFS` / `COUNTIF` / `AVERAGEIF` summaries with KPI cards, shares and relative risk.
2. **9 native Excel PivotTables with 9 PivotCharts** (`11_Churn_PivotTables`,
   `13_Sentiment_PivotTables`) created via Excel COM so they are real refreshable PivotTable
   objects, not pasted screenshots.
3. **Executive dashboard** (`01_Dashboard`) combining headline KPIs, linked charts and the
   shareable [`linkedin_dashboard.png`](../../charts/linkedin_dashboard.png) visual.

## Datasets used and sources

| Dataset | Clean input | Source provenance | Rows |
| --- | --- | --- | --- |
| Telecom churn | [`churn_cleaned.csv`](../../data/cleaned/churn_cleaned.csv) | BigML 80/20 files [`churn-bigml-80.csv`](../../data/raw/churn-bigml-80.csv) + [`churn-bigml-20.csv`](../../data/raw/churn-bigml-20.csv), supplied by Codveda | 3,333 |
| Social sentiment | [`sentiment_cleaned.csv`](../../data/cleaned/sentiment_cleaned.csv) | [`sentiment.csv`](../../data/raw/sentiment.csv), supplied by Codveda | 710 |

Full provenance: [Datasets & sources](../DATASETS.md).

## Analysis steps

1. Load the cleaned Excel Tables (`07_Churn_Data`, `05_Sentiment_Data`).
2. Define segments: churn by **international plan**, **voice-mail plan**, **service-call band**,
   **state** and **high-value flag**; sentiment by **polarity**, **platform**, **country** and **year**.
3. Write live aggregation formulas for counts, churned counts, churn rate, shares and average
   engagement; add KPI cards for the overall churn rate and positive-share.
4. Insert 5 native PivotTables on `11_Churn_PivotTables` and 4 on `13_Sentiment_PivotTables`, each
   paired with a PivotChart (bar, column or donut).
5. Add the executive dashboard with cross-linked KPIs and charts, then run
   [`05_verify_workbook.py`](../../scripts/05_verify_workbook.py) to confirm all 9 PivotTables and
   error-free recalculation.

## Relevant formulas

| Metric | Excel formula (as used in the workbook) | Meaning |
| --- | --- | --- |
| Segment size | `=COUNTIFS('07_Churn_Data'!$D$2:$D$3334,$A6)` | Customers in an international-plan segment |
| Churned in segment | `=COUNTIFS('07_Churn_Data'!$D$2:$D$3334,$A6,'07_Churn_Data'!$T$2:$T$3334,1)` | Churn flag = 1 within the segment |
| Churn rate | `=churned / total` | Segment churn percentage |
| Overall churn | `=COUNTIF('07_Churn_Data'!$T$2:$T$3334,1)/COUNTA('07_Churn_Data'!$T$2:$T$3334)` | 483 / 3,333 = 14.49% |
| Relative risk | `=churn_rate_Yes / churn_rate_No` | 42.41% / 11.50% = 3.69× |
| Sentiment count | `=COUNTIF('05_Sentiment_Data'!$D$2:$D$711,$A6)` | Posts per polarity |
| Avg. engagement | `=AVERAGEIF('05_Sentiment_Data'!$D$2:$D$711,$A6,'05_Sentiment_Data'!$S$2:$S$711)` | Mean likes + retweets per polarity |
| Cross-tab | `=COUNTIFS('05_Sentiment_Data'!$M$2:$M$711,$A6,'05_Sentiment_Data'!$D$2:$D$711,"Positive")` | Polarity by platform / country / year |
| Lookup (optional) | `=XLOOKUP(raw_label,'06_Sentiment_Label_Map'!$B$4:$B$194,'06_Sentiment_Label_Map'!$D$4:$D$194,"Not found")` | Polarity lookup |

## Charts & interpretation

### Churn dashboards

![Churn rate by international plan](../../charts/churn_rate_by_plan.png)

![Churn by service-call band](../../charts/churn_service_calls.png)

![Top states by churn rate](../../charts/churn_top_states.png)

![Churn driver ranking](../../charts/churn_drivers.png)

The international plan is the single strongest binary driver: **42.41% churn for Yes vs 11.50%
for No (relative risk 3.69×)**. Service calls show a sharp threshold: **51.69% churn at 4+ calls**
versus **11.40% at 0–1 calls** and **11.03% at 2–3 calls**. State-level rates range from 5.66%
(HI) to 26.47% (NJ, CA) with small per-state samples (~34–106 customers), so the geographic signal
is weaker than plan/call behaviour.

### Sentiment dashboards

![Sentiment by platform](../../charts/sentiment_by_platform.png)

![Sentiment polarity donut](../../charts/sentiment_polarity_donut.png)

![Top countries by sentiment](../../charts/sentiment_top_countries.png)

![Sentiment vs engagement](../../charts/sentiment_engagement.png)

Across 710 posts the polarity mix is **61.1% Positive, 26.9% Negative, 12.0% Neutral**, and it is
almost identical across Facebook, Instagram and Twitter (chi-square = 1.18, p = 0.881) — platform
choice does not change sentiment mix. Engagement, however, tracks polarity:
**69.6 mean engagements for Positive** vs **63.0 Neutral** and **53.7 Negative**
(Kruskal-Wallis H = 73.86, p < 0.001; Spearman ρ = 0.319, p < 0.001).

![Executive dashboard](../../charts/linkedin_dashboard.png)

## Key findings & insights

- **Overall churn is 14.49%** (483 of 3,333; 95% Wilson CI 13.34%–15.73%) — a precise baseline
  for retention targets.
- **International plan (3.69× risk)** and **4+ service calls (4.54× vs 0–1 calls)** are the two
  actionable operational levers; voice-mail plan is protective (8.68% vs 16.72%).
- **High-value customers churn more**: 29.34% above the $66.48 total-charge threshold vs 9.53%
  below — retention spend should be concentrated there.
- **Sentiment is broadly positive and platform-invariant**, so the actionable differentiation is
  *engagement*, not channel selection: positive posts earn ~30% more engagement than negative ones.
- The 9 native PivotTables can be refreshed with **Data → Refresh All**, so the dashboards stay live
  when cleaned data changes.

## Access the files

- [Main workbook](../../deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx) — sheets `01_Dashboard`, `10`–`13`
- [Level 2 submission file](../../deliverables/Submission_By_Level/Level_2_Advanced_Excel_Data_Analysis.xlsx)
- [Google Sheets import pack](../../deliverables/Google_Sheets_Import/README.md) — lightweight alternative to native PivotTables
- [Pivot build script](../../scripts/04_add_pivots.py) and [workbook verifier](../../scripts/05_verify_workbook.py)

## Next project

[Task 3 — Statistical & Data Analysis →](../task-3-statistical-analysis/README.md)
