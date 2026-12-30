# Task 4 — Scenario & What-If Analysis (Bonus)

**Level 3 · Task 3 (Bonus submission)** · [← Project website](../../index.html) · [All datasets](../DATASETS.md)

## Objective

Turn the house-price regression into a live decision tool: let a user change room count, lower-status
population percentage and pupil-teacher ratio, and immediately see the predicted median value,
goal-seek targets, scenario outcomes, sensitivity curves and a probabilistic price range.

## Explanation & scope

Sheet `18_WhatIf_House` combines five techniques in one interactive worksheet:

1. **Live calculator** — editable inputs seeded with dataset means and a formula linked to the
   OLS coefficients from Task 3.
2. **Goal Seek** — solve for the `RM` (or `LSTAT`) needed to hit a target price such as $30k.
3. **Scenario comparison** — six named scenarios from pessimistic to optimistic.
4. **1-way and 2-way sensitivity tables** (Excel Data Tables) — how price responds to each driver
   and to `RM` × `LSTAT` jointly.
5. **Monte Carlo simulation** — 5,000 draws around the input averages to express the answer as a
   probability distribution rather than a single point estimate.

## Datasets used and sources

| Dataset | Clean file | Source provenance | Rows |
| --- | --- | --- | --- |
| Boston house prices | [`house_cleaned.csv`](../../data/cleaned/house_cleaned.csv) | [`house.csv`](../../data/raw/house.csv) — UCI Boston Housing `MEDV`, supplied by Codveda; coefficients carried over from [Task 3](../task-3-statistical-analysis/README.md) | 506 |

Full provenance: [Datasets & sources](../DATASETS.md).

## Analysis steps

1. Take the fitted equation from the OLS model (`15_Stats_House`):
   `MEDV̂ = 18.56711151 + 4.51542094·RM − 0.57180569·LSTAT − 0.93072256·PTRATIO`.
2. Seed the calculator with the sample means: `RM = 6.2846`, `LSTAT = 12.6531`,
   `PTRATIO = 18.4555` → base prediction **$22.53k** (matching the observed mean $22.53k).
3. Build six scenarios with explicit input assumptions and compute predicted values.
4. Generate 1-way sensitivity over `RM` and `LSTAT`, plus a 2-way `RM × LSTAT` grid.
5. Run 5,000 Monte Carlo iterations (normally distributed inputs around the means, clipped to
   plausible ranges) and summarise mean, median, SD, 5th/25th/75th/95th percentiles and tail
   probabilities.
6. Validate key cells against `metrics.json` using the workbook verifier.

## Relevant formulas

| Technique | Formula / Excel feature | Result |
| --- | --- | --- |
| Prediction equation | `=18.56711151 + 4.51542094*B7 - 0.57180569*B8 - 0.93072256*B9` | Base case **$22.53k** |
| Marginal effect of rooms | `∂MEDV/∂RM = +4.5154` | +$4,515 per additional room |
| Marginal effect of LSTAT | `∂MEDV/∂LSTAT = −0.5718` | −$572 per percentage point |
| Marginal effect of PTRATIO | `∂MEDV/∂PTRATIO = −0.9307` | −$931 per extra pupil/teacher |
| Goal Seek | Data → What-If Analysis → Goal Seek (`Set cell` = prediction, `To value` = target, `By changing cell` = `RM`) | Solves input needed for a target price |
| 1-way Data Table | Data → What-If Analysis → Data Table (row/column input cell) | Price curve across `RM` or `LSTAT` |
| 2-way Data Table | Two input cells referenced simultaneously | `RM × LSTAT` price surface |
| Scenario Manager | Data → What-If Analysis → Scenario Manager | 6 saved input sets |
| Monte Carlo | `=NORM.INV(RAND(),mean,sd)` for each input, then re-evaluate the equation 5,000× | Mean **$22.50k**, SD **$9.19k**, P5 **$7.76k**, P95 **$38.19k** |
| Tail probabilities | `=COUNTIF(sim_range,">25")/COUNT(sim_range)` | **P(price > $25k) = 37.3%**, **P(price < $15k) = 20.3%**, **P(price > $30k) = 19.8%** |

### Scenario table

| Scenario | Key assumption | Predicted MEDV |
| --- | --- | --- |
| Base case (averages) | RM 6.28, LSTAT 12.65, PTRATIO 18.46 | **$22.53k** |
| Optimistic (7.0 rooms, low LSTAT) | Larger homes, affluent neighbourhood | **$30.14k** |
| Pessimistic (5.0 rooms, high LSTAT) | Smaller homes, high disadvantage | **$9.67k** |
| Large home (7.5 rooms) | Average neighbourhood, +1.2 rooms | **$28.02k** |
| High poverty area (LSTAT 30) | Average size, LSTAT +17.3 pts | **$12.61k** |
| High pupil-teacher ratio (22) | Average size/poverty, PTRATIO +3.5 | **$19.23k** |

## Charts & interpretation

![House price sensitivity](../../charts/house_sensitivity.png)

The sensitivity curves show price rising steeply with `RM` and falling almost linearly with
`LSTAT`; the 2-way grid makes the trade-off explicit — extra rooms only partly offset a
high-poverty neighbourhood.

![House Monte Carlo simulation](../../charts/house_monte_carlo.png)

![Actual vs predicted house price](../../charts/house_actual_vs_predicted.png)

The 5,000-run distribution is centred near the base case ($22.50k mean, $22.15k median) with a
wide 90% interval ($7.76k–$38.19k). That spread reflects both input uncertainty and the model's
$5.23k residual error; point estimates should therefore be quoted with a range.

## Key findings & insights

- **Room count is the strongest positive lever** (+$4.5k/room), while **LSTAT is the strongest
  negative lever** (−$0.57k per point) and `PTRATIO` adds a meaningful school-quality penalty.
- Scenario spread is wide: **$9.67k pessimistic vs $30.14k optimistic** around a **$22.53k base** —
  nearly a 3× swing from plausible input assumptions alone.
- **Only 37.3% of simulated prices exceed $25k** and **20.3% fall below $15k**, so a $25k valuation
  is an upside case rather than the expected outcome.
- Goal Seek and Data Tables turn the regression from a static statistical result into an
  auditable "what if" calculator for valuation and planning.
- **Caveat:** Monte Carlo assumes independent normal inputs and inherits the regression's
  limitations (16 censored $50k values, DW = 0.901 residual autocorrelation).

## Access the files

- [Level 3 bonus workbook](../../deliverables/Submission_By_Level/Level_3_Bonus_WhatIf_Analysis.xlsx)
- [Full workbook, sheet `18_WhatIf_House`](../../deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx)
- [Scenario & simulation metrics](../../report_assets/metrics.json)
- [Workbook construction script](../../scripts/03_build_excel.py), [verification script](../../scripts/05_verify_workbook.py)

## Back to overview

[← Project website](../../index.html) · [Task 3 — Statistical & Data Analysis](../task-3-statistical-analysis/README.md)
