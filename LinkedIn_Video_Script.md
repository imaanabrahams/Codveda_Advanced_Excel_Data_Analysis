# LinkedIn video script (3 minutes)

**Goal:** show the workbook, the analysis and the outcome clearly enough that a reviewer can judge
the work without opening the file. Record at 1080p with the Excel window maximised. Use a cursor
highlighter and zoom to 110–125% so text is readable on a phone.

**Before recording:** open the workbook, enable editing, press `Ctrl + Alt + F9`, refresh all
pivots, close other windows and turn off notifications.

---

## 0:00 – 0:20 | Hook

**Screen:** `00_Cover` then `01_Dashboard`.

**Say:**

> "I analysed four datasets — social sentiment, customer churn, Boston house prices and Iris — and
> built the whole thing in Excel: nine real PivotTables, a statistical workbench and a live
> what-if model. Here's the three-minute tour."

**Action:** click the dashboard so the four KPI cards and charts are visible.

---

## 0:20 – 0:45 | The one-page story

**Screen:** `01_Dashboard`.

**Say:**

> "The dashboard is the summary. Churn is 14.5% across 3,333 customers. The house model explains
> 68% of price variation. Sentiment is 61% positive. And the iris ANOVA shows species explains 94%
> of petal-length variance. Every one of these cards is a live formula pointing at the data sheets —
> none of it is typed in."

**Action:** hover over one KPI card so the formula shows in the formula bar.

---

## 0:45 – 1:10 | Data cleaning

**Screen:** `04_Cleaning_Log`, then `05_Sentiment_Data`.

**Say:**

> "Task one was preparation. The sentiment file had 22 exact duplicates, the house file was missing
> its header row, and the sentiment labels were a mess — 191 different spellings and emotions. I
> mapped them to Positive, Neutral and Negative with a lookup table, and logged every decision with
> the Excel function used. That's 4,696 clean records across the four datasets."

**Action:** filter the cleaning log by dataset, then show the polarity column in the data sheet.

---

## 1:10 – 1:40 | PivotTables and churn drivers

**Screen:** `11_Churn_PivotTables`, then right-click a PivotTable → Show Field List.

**Say:**

> "Task two was PivotTables. These are native Excel PivotTables, not screenshots. Click any one and
> the field list is live. The story is concentrated: international-plan customers churn at 42.4%
> versus 11.5% — that's 3.7 times the risk. Customers who call support four or more times churn at
> 51.7%. And high-value customers churn at 29%, so the revenue at risk sits in the premium segment."

**Action:** click the international-plan pivot, then the service-call pivot.

---

## 1:40 – 2:00 | Sentiment

**Screen:** `13_Sentiment_PivotTables`, then `17_Stats_Sentiment`.

**Say:**

> "On sentiment, polarity is evenly spread across Facebook, Instagram and Twitter — the chi-square
> p-value is 0.88, so no platform is inherently more negative. But engagement falls as posts get
> more negative: 69.6 for positive posts down to 53.7 for negative. Negative posts are fewer, but
> they still matter."

**Action:** show the platform pivot and the engagement averages.

---

## 2:00 – 2:30 | The what-if model

**Screen:** `18_WhatIf_House`.

**Say:**

> "The bonus task is the part I'd point a hiring manager to. The regression says each extra room
> adds about $4,515 and each point of low-income share removes $572. I turned that into a live
> calculator: change the inputs and the price, band and affordability flag update. Then I added
> Goal Seek, five scenarios, a two-way sensitivity grid and a 5,000-run Monte Carlo. The base case
> is $22.5k, but the 90% range is $7.8k to $38.2k — that range is the honest answer."

**Action:** change rooms from 6.28 to 7.0, pause to show the prediction move, then show the Monte
Carlo summary.

---

## 2:30 – 3:00 | Close

**Screen:** `20_ReadMe` or the repository page.

**Say:**

> "Everything is reproducible: the raw data, the Python cleaning and analysis scripts, the workbook,
> a 15-page report and a Google Sheets import pack are in the GitHub repo. The workbook has a full
> read-me, a colour legend and a refresh guide, so it can be reviewed without me. I'm Imaan Abrahams,
> and this is my Codveda advanced Excel and data analysis submission. Thanks for watching."

**Action:** end on the GitHub repository or the workbook cover.

---

## Caption

> Four datasets, one Excel workbook, and a lot of cleaning. 📊
>
> For my Codveda Advanced Excel & Data Analysis internship I analysed social sentiment, customer
> churn, Boston house prices and Iris — from raw CSV to a 21-sheet workbook with 9 native
> PivotTables, a statistical workbench and a live what-if model.
>
> A few findings I didn't expect:
> • International-plan customers churn at 42.4% vs 11.5% — a 3.7× risk
> • Customers who call support 4+ times churn at 51.7%
> • Each extra room adds ~$4,515 to predicted house value
> • Iris species explain 94% of petal-length variance
>
> The repo includes the raw data, cleaned data, Python pipeline, a 15-page report and a Google
> Sheets import pack. Link in the comments.
>
> @Codveda #CodvedaJourney #CodvedaExperience #DataAnalysis #Excel #DataAnalytics

---

## 60-second version

Use this if the full video feels long.

| Time | Screen | Line |
| --- | --- | --- |
| 0:00 | Dashboard | "Four datasets, one Excel workbook: sentiment, churn, house prices and Iris." |
| 0:08 | Cleaning log | "I cleaned 4,696 records, removed 25 duplicates and mapped 191 messy sentiment labels." |
| 0:18 | Churn pivots | "Nine real PivotTables. International-plan customers churn at 42.4% versus 11.5%." |
| 0:30 | What-if | "The house model becomes a live calculator: rooms, income and class size in, price out." |
| 0:42 | Monte Carlo | "A 5,000-run simulation puts the 90% range at $7.8k to $38.2k." |
| 0:50 | Repo | "Raw data, scripts, report and Google Sheets pack are all in the repo. Thanks for watching." |

---

## Recording tips

- Record in one take if possible; small pauses are fine.
- Keep the mouse still while talking, then move deliberately to the next click.
- Do not read the script word for word — the timestamps are a guide, not a teleprompter.
- Check the audio level on the first 10 seconds before recording the full take.
- Upload the video natively to LinkedIn (don't link to YouTube) and put the repository link in the
  first comment.
- Pin the comment so reviewers find the repo immediately.
