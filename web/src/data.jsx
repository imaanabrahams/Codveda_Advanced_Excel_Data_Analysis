export const navLinks = [
  { href: "#overview", label: "Overview" },
  { href: "#projects", label: "Projects" },
  { href: "#datasets", label: "Datasets" },
  { href: "#charts", label: "Charts" },
  { href: "#deliverables", label: "Download files", action: true },
  { href: "projects/README.md", label: "Docs" },
];

export const kpis = [
  { value: "4,696", label: "Clean records across 4 datasets" },
  { value: "9 + 9", label: "Native PivotTables & PivotCharts" },
  { value: "14.49%", label: "Churn · Intl plan 3.69× risk" },
  { value: "0.679", label: "House model R² · RM +$4,515/room" },
];

export const taskNav = [
  { tag: "Level 2 · Task 1", href: "#task-1", title: "Data Cleaning & Preprocessing", text: "Repair 4 raw datasets, map 191 labels, engineer 30+ fields." },
  { tag: "Level 2 · Task 2", href: "#task-2", title: "Pivot Tables & Dashboards", text: "9 native PivotTables, PivotCharts and live formula dashboards." },
  { tag: "Level 2 · Task 3", href: "#task-3", title: "Statistical & Data Analysis", text: "ANOVA, OLS regression, chi-square, t-tests and diagnostics." },
  { tag: "Level 3 · Task 3 · Bonus", href: "#task-4", title: "Scenario & What-If Analysis", text: "Goal Seek, scenarios, sensitivity tables and Monte Carlo.", bonus: true },
];

export const projects = [
  {
    id: "task-1",
    tag: "Level 2 · Task 1 · Core",
    title: "Data Cleaning & Preprocessing",
    objective: <><strong>Objective:</strong> Convert four messy, differently structured raw datasets into an auditable, analysis-ready data layer with every repair documented.</>,
    links: [
      { href: "projects/task-1-data-cleaning/README.md", label: "Full project README" },
      { href: "data/cleaned/sentiment_label_map.csv", label: "191-label map" },
      { href: "scripts/01_clean_and_analyze.py", label: "Cleaning script" },
    ],
    boxes: [
      {
        title: "Datasets & sources",
        body: <>
          <ul>
            <li><a href="data/raw/sentiment.csv">sentiment.csv</a> (732 rows) — supplied by Codveda as <code>3) Sentiment dataset.csv</code> → <a href="data/cleaned/sentiment_cleaned.csv">710 clean rows</a></li>
            <li><a href="data/raw/churn-bigml-80.csv">churn-bigml-80.csv</a> + <a href="data/raw/churn-bigml-20.csv">churn-bigml-20.csv</a> (3,333 rows) — BigML 80/20 split supplied by Codveda → <a href="data/cleaned/churn_cleaned.csv">churn_cleaned.csv</a></li>
            <li><a href="data/raw/house.csv">house.csv</a> (506 rows) — UCI Boston Housing, supplied headerless as <code>4) house Prediction Data Set.csv</code> → <a href="data/cleaned/house_cleaned.csv">house_cleaned.csv</a></li>
            <li><a href="data/raw/iris.csv">iris.csv</a> (150 rows) — Fisher/UCI Iris, supplied by Codveda → <a href="data/cleaned/iris_cleaned.csv">147 clean rows</a></li>
          </ul>
          <p><a href="projects/DATASETS.md">Full provenance &amp; field dictionary →</a></p>
        </>,
      },
      {
        title: "Analysis steps",
        body: <>
          <ol>
            <li>Inspect headers, delimiters, dtypes, missing values and duplicates.</li>
            <li>Drop 2 unnamed index columns; append churn 80/20 with a source flag; insert 14 Boston headers.</li>
            <li>Trim whitespace, standardise casing, coerce text numbers and <code>TRUE/FALSE</code> to <code>1/0</code>.</li>
            <li>Map 191 raw sentiment/emotion labels to 3 polarities; remove 22 sentiment + 3 iris duplicates.</li>
            <li>Engineer 30+ fields (<code>engagement</code>, <code>total_charge</code>, <code>price_band</code>, <code>petal_area</code>, etc.) and publish Excel Tables + cleaning log.</li>
          </ol>
        </>,
      },
      {
        title: "Relevant formulas & techniques",
        formula: true,
        body: <>
          <ul className="formula-list">
            <li><strong>Clean text &amp; fix casing</strong><code>=TRIM(CLEAN(SUBSTITUTE(A2,CHAR(160)," ")))</code>, <code>=PROPER(TRIM(B2))</code></li>
            <li><strong>Map 191 labels to 3 polarities</strong><code>=XLOOKUP(raw_label,'06_Sentiment_Label_Map'!$B$4:$B$194,'06_Sentiment_Label_Map'!$D$4:$D$194,"Not found")</code></li>
            <li><strong>Binary target &amp; numeric coercion</strong><code>=IF(UPPER(TRIM(T2))="TRUE",1,0)</code>, <code>=VALUE(...)</code></li>
            <li><strong>Engineered bands &amp; flags</strong><code>=IFS(...)</code>, <code>=SUM(...)</code>, <code>=IF(medv&gt;=50,1,0)</code></li>
            <li><strong>Structural tools</strong>Power Query Append, Text to Columns, Remove Duplicates</li>
          </ul>
        </>,
      },
      {
        title: "Interpretation of outputs",
        body: <>
          <p>After label mapping, sentiment resolves into 434 Positive (61.1%), 191 Negative (26.9%)
            and 85 Neutral (12.0%). The Boston price histogram is right-skewed around $22.53k with
            a visible spike of <strong>16 censored $50k values</strong> — flagged, not deleted, so
            downstream statistics are interpreted honestly.</p>
          <p><a href="deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx?v=2">Workbook sheets 03_Data_Dictionary, 04_Cleaning_Log, 05–09 →</a></p>
        </>,
      },
    ],
    charts: [
      { src: "charts/sentiment_polarity_donut.png", alt: "Sentiment polarity donut chart", caption: "Sentiment polarity after cleaning — 61.1% Positive, 26.9% Negative, 12.0% Neutral", title: "Polarity after label mapping" },
      { src: "charts/house_price_hist.png", alt: "Boston house price histogram", caption: "House price distribution after header repair — 16 records at the $50k ceiling", title: "Price distribution & $50k censoring" },
    ],
    findings: [
      <><strong>4,696 clean records</strong> delivered; 25 exact duplicates removed (22 sentiment, 3 iris), zero in churn or house.</>,
      <>Sentiment's core issue was <strong>label cardinality</strong> (191 inconsistent strings), solved with a transparent lookup table rather than silent recoding.</>,
      <>Appending the BigML 80/20 churn files produces a complete 3,333-customer table with provenance preserved.</>,
      <>16 capped $50k house prices and high-crime outliers are documented source properties that shape model interpretation.</>,
    ],
  },
  {
    id: "task-2",
    tag: "Level 2 · Task 2 · Core",
    title: "Pivot Tables, Pivot Charts & Dashboards",
    objective: <><strong>Objective:</strong> Build interactive, decision-ready dashboards that expose churn drivers and sentiment patterns through live formulas and native Excel PivotTables.</>,
    links: [
      { href: "projects/task-2-pivot-dashboards/README.md", label: "Full project README" },
      { href: "deliverables/Submission_By_Level/Level_2_Advanced_Excel_Data_Analysis.xlsx?v=2", label: "Level 2 file" },
      { href: "scripts/04_add_pivots.py", label: "Pivot script" },
    ],
    boxes: [
      {
        title: "Datasets & sources",
        body: <>
          <ul>
            <li><a href="data/cleaned/churn_cleaned.csv">churn_cleaned.csv</a> — 3,333 customers from BigML <a href="data/raw/churn-bigml-80.csv">80%</a> + <a href="data/raw/churn-bigml-20.csv">20%</a> files supplied by Codveda.</li>
            <li><a href="data/cleaned/sentiment_cleaned.csv">sentiment_cleaned.csv</a> — 710 posts from <a href="data/raw/sentiment.csv">sentiment.csv</a> supplied by Codveda.</li>
          </ul>
          <p>Two dashboard layers: <code>COUNTIFS</code>/<code>AVERAGEIF</code> formula summaries plus <strong>9 real PivotTables and 9 PivotCharts</strong> (5 churn, 4 sentiment).</p>
        </>,
      },
      {
        title: "Analysis steps",
        body: <>
          <ol>
            <li>Segment churn by international plan, voice mail, service-call band, state and high-value flag.</li>
            <li>Segment sentiment by polarity, platform, country and year.</li>
            <li>Build formula-driven KPI cards and summary tables that update with cleaned data.</li>
            <li>Insert 9 native PivotTables with paired PivotCharts via Excel COM and compose the executive dashboard.</li>
            <li>Recalculate with <code>Ctrl+Alt+F9</code>, refresh pivots and verify all key cells.</li>
          </ol>
        </>,
      },
      {
        title: "Relevant formulas",
        formula: true,
        body: <>
          <ul className="formula-list">
            <li><strong>Segment count &amp; churned</strong><code>=COUNTIFS('07_Churn_Data'!$D$2:$D$3334,$A6)</code> and <code>=COUNTIFS(...,'07_Churn_Data'!$T$2:$T$3334,1)</code></li>
            <li><strong>Overall churn rate</strong><code>=COUNTIF('07_Churn_Data'!$T$2:$T$3334,1)/COUNTA('07_Churn_Data'!$T$2:$T$3334)</code> → 14.49%</li>
            <li><strong>Relative risk</strong><code>=churn_Yes/churn_No</code> → 42.41% / 11.50% = 3.69×</li>
            <li><strong>Sentiment average engagement</strong><code>=AVERAGEIF('05_Sentiment_Data'!$D$2:$D$711,$A6,'05_Sentiment_Data'!$S$2:$S$711)</code></li>
            <li><strong>Cross-tab counts</strong><code>=COUNTIFS('05_Sentiment_Data'!$M$2:$M$711,$A6,'05_Sentiment_Data'!$D$2:$D$711,"Positive")</code></li>
          </ul>
        </>,
      },
      {
        title: "Interpretation of outputs",
        body: <>
          <p>International plan and 4+ service calls stand out sharply from every other segment;
            state differences are noisier because each state has only ~34–106 customers. On the
            sentiment side, polarity shares barely move across Facebook, Instagram and Twitter,
            while engagement rises with positive sentiment — so channel is not the lever, tone is.</p>
          <p><a href="deliverables/Google_Sheets_Import/README.md">Google Sheets import pack →</a></p>
        </>,
      },
    ],
    charts: [
      { src: "charts/churn_rate_by_plan.png", alt: "Churn rate by international plan", caption: "International plan: 42.41% churn vs 11.50% — 3.69x relative risk", title: "Churn by international plan" },
      { src: "charts/churn_service_calls.png", alt: "Churn by service call band", caption: "Service calls: 51.69% churn at 4+ calls vs 11.40% at 0-1 calls", title: "Churn by service-call band" },
      { src: "charts/churn_top_states.png", alt: "Top states by churn rate", caption: "State-level churn rates: NJ and CA highest at 26.47%, HI lowest at 5.66%", title: "Top states by churn" },
      { src: "charts/sentiment_by_platform.png", alt: "Sentiment polarity by platform", caption: "Polarity mix is nearly identical across Facebook, Instagram and Twitter", title: "Sentiment by platform" },
      { src: "charts/sentiment_top_countries.png", alt: "Sentiment by top country", caption: "Top countries by sentiment polarity", title: "Sentiment by country" },
      { src: "charts/sentiment_engagement.png", alt: "Average engagement by sentiment polarity", caption: "Average engagement: Positive 69.6, Neutral 63.0, Negative 53.7", title: "Engagement by polarity" },
    ],
    findings: [
      <><strong>14.49% overall churn</strong> (483 of 3,333; 95% CI 13.34%–15.73%) gives a precise retention baseline.</>,
      <><strong>International plan = 3.69× risk</strong> (42.41% vs 11.50%); <strong>4+ service calls = 51.69%</strong> churn vs 11.40% for 0–1 calls; voice mail is protective (8.68% vs 16.72%).</>,
      <><strong>High-value customers churn at 29.34%</strong> vs 9.53% below the $66.48 charge threshold — prioritize retention there.</>,
      <><strong>61.1% of posts are Positive</strong>, invariant across platforms (chi-square p = 0.881), but positive posts earn ~30% more engagement than negative ones.</>,
    ],
  },
  {
    id: "task-3",
    tag: "Level 2 · Task 3 · Core",
    title: "Statistical & Data Analysis",
    objective: <><strong>Objective:</strong> Test hypotheses, quantify relationships and fit an interpretable predictive model across all four datasets, translating each statistic into insight.</>,
    links: [
      { href: "projects/task-3-statistical-analysis/README.md", label: "Full project README" },
      { href: "report_assets/metrics.json", label: "metrics.json" },
      { href: "deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.pdf", label: "Written report" },
    ],
    boxes: [
      {
        title: "Datasets & sources",
        body: <>
          <ul>
            <li>Iris — <a href="data/raw/iris.csv">iris.csv</a> → <a href="data/cleaned/iris_cleaned.csv">147 rows</a> (Fisher/UCI, supplied by Codveda)</li>
            <li>House — <a href="data/raw/house.csv">house.csv</a> → <a href="data/cleaned/house_cleaned.csv">506 rows</a> (UCI Boston Housing)</li>
            <li>Churn — <a href="data/raw/churn-bigml-80.csv">80%</a> + <a href="data/raw/churn-bigml-20.csv">20%</a> → <a href="data/cleaned/churn_cleaned.csv">3,333 rows</a> (BigML)</li>
            <li>Sentiment — <a href="data/raw/sentiment.csv">sentiment.csv</a> → <a href="data/cleaned/sentiment_cleaned.csv">710 rows</a> (supplied by Codveda)</li>
          </ul>
        </>,
      },
      {
        title: "Analysis steps",
        body: <>
          <ol>
            <li>Descriptive statistics and correlation matrices for all numeric fields.</li>
            <li>Iris: one-way ANOVA on petal length + Bonferroni pairwise Welch t-tests.</li>
            <li>House: 4-predictor OLS (<code>RM</code>, <code>LSTAT</code>, <code>PTRATIO</code>) with t-stats, VIF, residual and Durbin-Watson diagnostics.</li>
            <li>Churn: chi-square tests, Welch t-tests, Wilson CI and correlations with churn.</li>
            <li>Sentiment: chi-square polarity × platform; Kruskal-Wallis and Spearman engagement tests.</li>
          </ol>
        </>,
      },
      {
        title: "Relevant formulas",
        formula: true,
        body: <>
          <ul className="formula-list">
            <li><strong>ANOVA &amp; effect size</strong><code>F = MS_between/MS_within</code>, <code>η² = SS_between/SS_total</code> → F = 1,132.39, p &lt; 0.001, η² = 0.940</li>
            <li><strong>Chi-square</strong><code>χ² = Σ(O−E)²/E</code> → intl plan 222.57, service calls 324.12, platform 1.18 (p = 0.881)</li>
            <li><strong>Welch t / Wilson CI</strong><code>t = (x̄₁−x̄₂)/√(s₁²/n₁+s₂²/n₂)</code>; churn CI 13.34%–15.73%</li>
            <li><strong>OLS model</strong><code>MEDV̂ = 18.567 + 4.515·RM − 0.572·LSTAT − 0.931·PTRATIO</code> (R² = 0.6786, F = 353.34)</li>
            <li><strong>Diagnostics</strong><code>VIF = 1/(1−R²_j)</code>, <code>{"DW = Σ(e_t−e_{t−1})²/Σe_t² = 0.901"}</code></li>
          </ul>
        </>,
      },
      {
        title: "Interpretation of outputs",
        body: <>
          <p>Petal geometry separates iris species almost perfectly (η² = 0.940). In Boston, extra
            rooms add value while lower-status population and pupil-teacher ratios reduce it; the
            model explains 67.9% of variance but shows heteroscedasticity at high prices and
            positive residual autocorrelation (DW = 0.901), plus 16 censored $50k values. Churn
            and sentiment tests confirm that the dashboard signals are statistically robust.</p>
        </>,
      },
    ],
    charts: [
      { src: "charts/iris_boxplot.png", alt: "Iris petal length boxplot by species", caption: "Iris petal length by species — Setosa 1.46 cm, Versicolor 4.26 cm, Virginica 5.56 cm", title: "Iris species separation" },
      { src: "charts/iris_corr_heatmap.png", alt: "Iris correlation heatmap", caption: "Iris correlations: petal length and width r = 0.962", title: "Iris correlations" },
      { src: "charts/house_corr_heatmap.png", alt: "House price correlation heatmap", caption: "MEDV correlates -0.738 with LSTAT and +0.695 with RM", title: "House correlations" },
      { src: "charts/house_actual_vs_predicted.png", alt: "Actual vs predicted house price", caption: "Actual vs predicted MEDV — R2 = 0.679", title: "Actual vs predicted" },
      { src: "charts/house_residuals.png", alt: "House model residuals", caption: "Residuals fan out at high prices and at the $50k ceiling", title: "Residual diagnostics" },
      { src: "charts/churn_drivers.png", alt: "Churn driver comparison", caption: "Churn rate comparison across plan, service-call, voice-mail and value segments", title: "Churn driver comparison" },
    ],
    findings: [
      <><strong>Iris:</strong> species are separated overwhelmingly by petal dimensions (F = 1,132.39, η² = 0.940; all pairwise p &lt; 0.001).</>,
      <><strong>House:</strong> +$4,515/room, −$572 per LSTAT point, −$931 per PTRATIO point; R² = 0.679 with $5.23k residual error and documented censoring/autocorrelation.</>,
      <><strong>Churn:</strong> usage intensity and service friction are highly significant (day minutes t = 9.68; service calls t = 8.96) and high-value customers are 3.08× more likely to churn.</>,
      <><strong>Sentiment:</strong> platform does not change polarity mix, but engagement increases with positivity (H = 73.86, Spearman ρ = 0.319, p &lt; 0.001).</>,
    ],
  },
  {
    id: "task-4",
    tag: "Level 3 · Task 3 · Bonus",
    bonus: true,
    title: "Scenario & What-If Analysis",
    objective: <><strong>Objective:</strong> Turn the house-price regression into a live valuation calculator with Goal Seek, scenarios, sensitivity tables and probabilistic outcomes.</>,
    links: [
      { href: "projects/task-4-what-if-analysis/README.md", label: "Full project README" },
      { href: "deliverables/Submission_By_Level/Level_3_Bonus_WhatIf_Analysis.xlsx?v=2", label: "Level 3 file" },
      { href: "scripts/03_build_excel.py", label: "Model script" },
    ],
    boxes: [
      {
        title: "Dataset & source",
        body: <>
          <p><a href="data/cleaned/house_cleaned.csv">house_cleaned.csv</a> — 506 Boston housing records
            from <a href="data/raw/house.csv">house.csv</a> (UCI Boston Housing <code>MEDV</code>,
            supplied by Codveda). Input averages: <code>RM = 6.2846</code>,
            <code>LSTAT = 12.6531</code>, <code>PTRATIO = 18.4555</code>.</p>
          <p><a href="projects/DATASETS.md">Dataset provenance →</a></p>
        </>,
      },
      {
        title: "Analysis steps",
        body: <>
          <ol>
            <li>Link editable input cells to the OLS coefficients from Task 3.</li>
            <li>Use Goal Seek to solve for the input needed to reach a target price.</li>
            <li>Compare 6 named scenarios (base, optimistic, pessimistic, large home, high poverty, high pupil-teacher ratio).</li>
            <li>Build 1-way and 2-way Excel Data Tables for <code>RM</code>, <code>LSTAT</code> and <code>RM × LSTAT</code>.</li>
            <li>Run a 5,000-iteration Monte Carlo simulation and summarise percentiles and tail probabilities.</li>
          </ol>
        </>,
      },
      {
        title: "Relevant formulas",
        formula: true,
        body: <>
          <ul className="formula-list">
            <li><strong>Live prediction</strong><code>=18.56711151 + 4.51542094*B7 - 0.57180569*B8 - 0.93072256*B9</code> → base $22.53k</li>
            <li><strong>Goal Seek / Data Tables</strong>Data → What-If Analysis → Goal Seek / Data Table / Scenario Manager</li>
            <li><strong>Monte Carlo inputs</strong><code>=NORM.INV(RAND(),mean,sd)</code> re-evaluated 5,000×</li>
            <li><strong>Tail probability</strong><code>=COUNTIF(sim_range,"&gt;25")/COUNT(sim_range)</code> → 37.3%</li>
          </ul>
        </>,
      },
      {
        title: "Interpretation of outputs",
        body: <>
          <p>Scenarios span <strong>$9.67k (pessimistic) to $30.14k (optimistic)</strong> around a
            $22.53k base, showing nearly a 3× swing from plausible assumptions. The
            5,000-run distribution (mean $22.50k, P5 $7.76k, P95 $38.19k) shows $25k is an
            upside valuation, not the expected value. Results inherit the model's censoring and
            residual-autocorrelation caveats.</p>
        </>,
      },
    ],
    charts: [
      { src: "charts/house_sensitivity.png", alt: "House price sensitivity curves", caption: "Sensitivity: price rises steeply with RM and declines with LSTAT", title: "1-way & 2-way sensitivity" },
      { src: "charts/house_monte_carlo.png", alt: "Monte Carlo house price distribution", caption: "Monte Carlo (5,000 runs): mean $22.50k, P(price > $25k) = 37.3%", title: "Monte Carlo distribution" },
    ],
    findings: [
      <><strong>RM is the strongest positive lever</strong> (+$4,515/room); <strong>LSTAT</strong> (−$572/point) and <strong>PTRATIO</strong> (−$931) are the main penalties.</>,
      <><strong>Base $22.53k · Optimistic $30.14k · Pessimistic $9.67k</strong> — extra rooms only partly offset an affluent vs high-poverty location.</>,
      <><strong>P(price &gt; $25k) = 37.3%</strong>, <strong>P(price &gt; $30k) = 19.8%</strong>, <strong>P(price &lt; $15k) = 20.3%</strong>.</>,
      <>Goal Seek and Data Tables convert a static regression into an auditable interactive planning tool.</>,
    ],
  },
];

export const datasets = [
  {
    title: "Iris flowers",
    source: <>Fisher's Iris data (UCI Machine Learning Repository), supplied by Codveda as <code>1) iris.csv</code>.</>,
    pills: ["150 raw → 147 clean", "3 duplicates removed", "3 species"],
    links: [
      { href: "data/raw/iris.csv", label: "Raw CSV" },
      { href: "data/cleaned/iris_cleaned.csv", label: "Cleaned CSV" },
      { href: "projects/task-3-statistical-analysis/README.md#charts--interpretation", label: "Charts" },
    ],
  },
  {
    title: "Boston house prices",
    source: <>Boston Housing <code>MEDV</code> dataset (UCI Machine Learning Repository), supplied by Codveda as <code>4) house Prediction Data Set.csv</code> with the header row stripped.</>,
    pills: ["506 rows", "14 headers restored", "16 censored at $50k"],
    links: [
      { href: "data/raw/house.csv", label: "Raw CSV" },
      { href: "data/cleaned/house_cleaned.csv", label: "Cleaned CSV" },
      { href: "projects/task-4-what-if-analysis/README.md", label: "What-if model" },
    ],
  },
  {
    title: "Social-media sentiment",
    source: <>Posts with free-text emotion labels supplied by Codveda as <code>3) Sentiment dataset.csv</code>.</>,
    pills: ["732 raw → 710 clean", "22 duplicates removed", "191 labels → 3 polarities"],
    links: [
      { href: "data/raw/sentiment.csv", label: "Raw CSV" },
      { href: "data/cleaned/sentiment_cleaned.csv", label: "Cleaned CSV" },
      { href: "data/cleaned/sentiment_label_map.csv", label: "Label map" },
    ],
  },
  {
    title: "Telecom customer churn",
    source: <>BigML "Churn in Telecoms" 80% / 20% split supplied by Codveda as <code>Churn Prdiction Data (80% + 20%)</code>.</>,
    pills: ["3,333 customers", "2 source files appended", "483 churned (14.49%)"],
    links: [
      { href: "data/raw/churn-bigml-80.csv", label: "80% CSV" },
      { href: "data/raw/churn-bigml-20.csv", label: "20% CSV" },
      { href: "data/cleaned/churn_cleaned.csv", label: "Cleaned CSV" },
    ],
  },
];

export const galleryFilters = [
  { key: "all", label: "All (18)" },
  { key: "churn", label: "Churn (4)" },
  { key: "sentiment", label: "Sentiment (5)" },
  { key: "house", label: "House (6)" },
  { key: "iris", label: "Iris (3)" },
];

export const galleryCharts = [
  { topic: "churn", src: "charts/churn_rate_by_plan.png", alt: "Churn rate by international plan", caption: "Churn by international plan — 42.41% vs 11.50%", title: "Churn rate by plan" },
  { topic: "churn", src: "charts/churn_service_calls.png", alt: "Churn by service-call band", caption: "Churn by service-call band — 51.69% at 4+ calls", title: "Churn by service calls" },
  { topic: "churn", src: "charts/churn_top_states.png", alt: "Top states by churn", caption: "Top states by churn rate", title: "Churn by top states" },
  { topic: "churn", src: "charts/churn_drivers.png", alt: "Churn drivers", caption: "Churn drivers compared", title: "Churn drivers" },
  { topic: "sentiment", src: "charts/sentiment_polarity_donut.png", alt: "Sentiment polarity donut", caption: "Sentiment polarity — 61.1% Positive", title: "Sentiment polarity" },
  { topic: "sentiment", src: "charts/sentiment_by_platform.png", alt: "Sentiment by platform", caption: "Sentiment by platform", title: "Sentiment by platform" },
  { topic: "sentiment", src: "charts/sentiment_top_countries.png", alt: "Sentiment by top countries", caption: "Sentiment by top countries", title: "Sentiment by country" },
  { topic: "sentiment", src: "charts/sentiment_engagement.png", alt: "Sentiment vs engagement", caption: "Average engagement by polarity", title: "Sentiment vs engagement" },
  { topic: "sentiment", src: "charts/linkedin_dashboard.png", alt: "Executive dashboard", caption: "Executive dashboard — all four datasets", title: "Executive dashboard" },
  { topic: "house", src: "charts/house_price_hist.png", alt: "House price histogram", caption: "House price distribution and $50k censoring", title: "House price histogram" },
  { topic: "house", src: "charts/house_corr_heatmap.png", alt: "House correlation heatmap", caption: "House predictor correlation heatmap", title: "House correlations" },
  { topic: "house", src: "charts/house_actual_vs_predicted.png", alt: "Actual vs predicted house prices", caption: "Actual vs predicted MEDV — R2 = 0.679", title: "Actual vs predicted" },
  { topic: "house", src: "charts/house_residuals.png", alt: "House residuals", caption: "House model residuals", title: "Residuals" },
  { topic: "house", src: "charts/house_sensitivity.png", alt: "House sensitivity", caption: "House price sensitivity to RM and LSTAT", title: "Sensitivity" },
  { topic: "house", src: "charts/house_monte_carlo.png", alt: "House Monte Carlo", caption: "Monte Carlo distribution — 5,000 simulations", title: "Monte Carlo" },
  { topic: "iris", src: "charts/iris_boxplot.png", alt: "Iris boxplot", caption: "Iris petal length by species", title: "Iris boxplot" },
  { topic: "iris", src: "charts/iris_corr_heatmap.png", alt: "Iris correlation heatmap", caption: "Iris correlation heatmap", title: "Iris correlations" },
  { topic: "iris", src: "charts/iris_scatter.png", alt: "Iris scatter plot", caption: "Iris petal length vs width scatter", title: "Iris scatter" },
];

export const deliverables = [
  { href: "deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx?v=2", type: "Excel · Formatted · Main artefact", title: "21-sheet analysis workbook", text: "Cleaning, dashboards, 9 native PivotTables, statistics, what-if model" },
  { href: "deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.pdf", type: "PDF · Report", title: "Written analysis report", text: "Methodology, results, charts, interpretations and recommendations" },
  { href: "deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.docx", type: "DOCX · Editable", title: "Editable Word report", text: "Same content in an editable format" },
  { href: "deliverables/Submission_By_Level/Level_2_Advanced_Excel_Data_Analysis.xlsx?v=2", type: "Excel · Formatted · Level 2", title: "Level 2 submission file", text: "Tasks 1–3: cleaning, pivots/dashboards, statistics" },
  { href: "deliverables/Submission_By_Level/Level_3_Bonus_WhatIf_Analysis.xlsx?v=2", type: "Excel · Formatted · Level 3", title: "Level 3 bonus what-if file", text: "Scenario and Monte Carlo model" },
  { href: "deliverables/Google_Sheets_Import/Google_Sheets_Import.xlsx?v=2", type: "Excel · Formatted · Google Sheets", title: "Google Sheets import pack", text: "11 tabs of clean data and summary tables" },
  { href: "deliverables/Google_Sheets_Import/README.md", type: "Guide", title: "Google Sheets setup guide", text: "Import steps and pivot-rebuild instructions" },
  { href: "report_assets/metrics.json", type: "JSON · Results", title: "Authoritative metrics", text: "Single source of truth for every number in the project" },
  { href: "How_To_Recreate_This_Project.md", type: "Guide", title: "Recreate from scratch", text: "Full 7-step pipeline and troubleshooting" },
  { href: "Submission_Checklist.md", type: "Checklist", title: "Submission checklist", text: "Assignment coverage, verification evidence and quality gate" },
  { href: "projects/README.md", type: "Index", title: "Per-task project folders", text: "Objectives, sources, formulas, steps, charts and findings" },
  { href: "README.md", type: "Markdown", title: "Repository README", text: "Quick start, workbook tour and rebuild commands" },
];
