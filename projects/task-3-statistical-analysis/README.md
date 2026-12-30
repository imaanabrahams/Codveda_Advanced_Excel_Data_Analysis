# Task 3 — Statistical & Data Analysis

**Level 2 · Task 3 (Core submission)** · [← Project website](../../index.html) · [All datasets](../DATASETS.md)

## Objective

Go beyond descriptive dashboards: test hypotheses, quantify relationships and fit an interpretable
predictive model across all four datasets, then translate every statistic into plain-language insight.

## Explanation & scope

The statistical workbench spans four sheets of the workbook (`14_Stats_Iris`,
`15_Stats_House`, `16_Stats_Churn`, `17_Stats_Sentiment`) and is driven entirely by
[`report_assets/metrics.json`](../../report_assets/metrics.json). Methods include descriptive
statistics (mean, median, mode, variance, SD, quartiles, IQR), Pearson/Spearman correlation,
one-way ANOVA with effect size, Bonferroni pairwise t-tests, chi-square independence tests,
Welch t-tests, ordinary least squares regression with VIF and residual diagnostics.

## Datasets used and sources

| Dataset | Clean file | Source provenance | Rows |
| --- | --- | --- | --- |
| Iris | [`iris_cleaned.csv`](../../data/cleaned/iris_cleaned.csv) | [`iris.csv`](../../data/raw/iris.csv) — Fisher/UCI Iris, supplied by Codveda | 147 |
| Boston house prices | [`house_cleaned.csv`](../../data/cleaned/house_cleaned.csv) | [`house.csv`](../../data/raw/house.csv) — UCI Boston Housing, supplied by Codveda | 506 |
| Telecom churn | [`churn_cleaned.csv`](../../data/cleaned/churn_cleaned.csv) | [`churn-bigml-80.csv`](../../data/raw/churn-bigml-80.csv) + [`churn-bigml-20.csv`](../../data/raw/churn-bigml-20.csv) — BigML, supplied by Codveda | 3,333 |
| Social sentiment | [`sentiment_cleaned.csv`](../../data/cleaned/sentiment_cleaned.csv) | [`sentiment.csv`](../../data/raw/sentiment.csv) — supplied by Codveda | 710 |

Full provenance: [Datasets & sources](../DATASETS.md).

## Analysis steps

1. Compute descriptive statistics and correlation matrices for every numeric field.
2. **Iris:** one-way ANOVA on `petal_length` across the three species; follow up with three
   pairwise Welch t-tests using Bonferroni correction; inspect species boxplots and correlations.
3. **House:** screen 13 predictors against `MEDV`; fit a 4-predictor OLS model
   (`RM`, `LSTAT`, `PTRATIO`), check coefficients, t-statistics, F-test, R², VIF, residual plot
   and Durbin-Watson statistic.
4. **Churn:** chi-square tests for international plan, voice-mail plan and service-call band;
   Welch t-tests for day minutes, service calls and international charge; Wilson 95% CI for the
   churn rate; correlation of engineered fields with churn.
5. **Sentiment:** chi-square for polarity × platform; Kruskal-Wallis and Spearman correlation for
   polarity × engagement; compare mean likes and engagement by polarity.
6. Interpret every result in business / domain language and record the limitations (censored
   `MEDV`, small state samples, residual autocorrelation).

## Relevant formulas

| Test / measure | Formula | Workbook result |
| --- | --- | --- |
| One-way ANOVA F | `F = MS_between / MS_within`, `η² = SS_between / SS_total` | Iris petal length: **F = 1,132.39, p ≈ 8.18e-89, η² = 0.940** |
| Correlation | `r = Σ(x−x̄)(y−ȳ) / √[Σ(x−x̄)² Σ(y−ȳ)²]` (`=CORREL(...)`) | Iris petal length vs width **0.962**; `LSTAT` vs `MEDV` **−0.738**; `RM` vs `MEDV` **+0.695** |
| Wilson 95% CI | `p̂ ± z·√[p̂(1−p̂)/n]` with continuity correction | Churn **14.49% (13.34%–15.73%)** |
| Chi-square | `χ² = Σ (O−E)² / E` | Intl plan **222.57** (p<0.001); service calls **324.12** (p<0.001); vmail **34.13** (p=1e-8); sentiment × platform **1.18** (p=0.881) |
| Welch t-test | `t = (x̄₁−x̄₂) / √(s₁²/n₁ + s₂²/n₂)` | Day minutes **t = 9.68** (206.9 vs 175.2); service calls **t = 8.96** (2.23 vs 1.45) |
| Kruskal-Wallis | Rank-based H across 3 polarity groups | Engagement **H = 73.86, p < 0.001** |
| Spearman ρ | Rank correlation of sentiment score vs engagement | **ρ = 0.319, p < 0.001** |
| OLS regression | `MEDV̂ = 18.567 + 4.515·RM − 0.572·LSTAT − 0.931·PTRATIO` | **R² = 0.6786**, adj R² = 0.6767, F = 353.34, RSE = $5.23k |
| VIF | `VIF_j = 1 / (1 − R²_j)` | Checks multicollinearity among `RM`, `LSTAT`, `PTRATIO` |
| Durbin-Watson | `DW = Σ(e_t−e_{t−1})² / Σe_t²` | **0.901** — flags positive residual autocorrelation |

## Charts & interpretation

### Iris — species separation

![Iris boxplot](../../charts/iris_boxplot.png)

![Iris correlation heatmap](../../charts/iris_corr_heatmap.png)

![Iris petal scatter](../../charts/iris_scatter.png)

Petal length separates the three species almost completely (Setosa 1.46 cm, Versicolor 4.26 cm,
Virginica 5.56 cm; η² = 0.940, all Bonferroni pairwise p < 0.001). Petal length and width are
highly correlated (r = 0.962), confirming that petal dimensions carry the discriminative signal,
while sepal width is negatively correlated with petal length (−0.421).

### House prices — drivers & model diagnostics

![House correlation heatmap](../../charts/house_corr_heatmap.png)

![Actual vs predicted house price](../../charts/house_actual_vs_predicted.png)

![House residuals](../../charts/house_residuals.png)

![House price histogram](../../charts/house_price_hist.png)

`LSTAT` (−0.738) and `RM` (+0.695) dominate the bivariate correlations. In the 4-term OLS model,
one extra room is worth **+$4,515**, one percentage point more lower-status population costs
**−$572**, and one pupil per teacher costs **−$931**. The model explains **67.9%** of variance
with a $5.23k residual standard error; residuals fan out at high prices and the $50k ceiling
(16 censored rows), and DW = 0.901 signals spatial autocorrelation, so predictions at the extremes
should be treated cautiously.

### Churn & sentiment — hypothesis tests

![Churn drivers](../../charts/churn_drivers.png)

![Sentiment engagement](../../charts/sentiment_engagement.png)

![Sentiment by platform](../../charts/sentiment_by_platform.png)

Churn tests confirm the operational drivers are not sampling noise: international plan
(χ² = 222.57), service-call band (χ² = 324.12), voice-mail plan (χ² = 34.13) and day minutes
(t = 9.68, +31.7 minutes for churners) are all highly significant. For sentiment, platform does
*not* affect polarity mix (χ² = 1.18, p = 0.881), but engagement rises monotonically with
positive polarity (69.6 vs 63.0 vs 53.7; H = 73.86, ρ = 0.319).

## Key findings & insights

- **Iris:** species are separated overwhelmingly by petal geometry (η² = 0.940); sepal features
  add little separation on their own.
- **House prices:** size (`RM`) raises value, neighbourhood disadvantage (`LSTAT`) and school
  crowding (`PTRATIO`) lower it; a compact 3-predictor model captures two-thirds of variation.
- **Churn:** usage intensity and service friction — not account age — drive attrition; high-value
  customers are disproportionately at risk (29.34% vs 9.53%).
- **Sentiment:** the audience is predominantly positive; positivity is associated with materially
  higher engagement, whereas channel choice is not.
- **Cross-cutting insight:** significance alone is not enough — effect sizes, confidence intervals,
  censoring and residual diagnostics are reported alongside p-values so decisions are calibrated.

## Access the files

- [Main workbook](../../deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx) — sheets `14`–`17`
- [Written report (PDF)](../../deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.pdf), [editable DOCX](../../deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.docx)
- [Authoritative metrics JSON](../../report_assets/metrics.json)
- [Statistics computation script](../../scripts/01_clean_and_analyze.py) and [chart script](../../scripts/02_make_charts.py)

## Next project

[Task 4 — Scenario & What-If Analysis →](../task-4-what-if-analysis/README.md)
