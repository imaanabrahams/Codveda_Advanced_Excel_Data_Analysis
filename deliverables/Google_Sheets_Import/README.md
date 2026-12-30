# Google Sheets import pack

Prepared by **Imaan Abrahams** - Codveda Advanced Excel & Data Analysis internship - 04 December 2026.

This folder makes the Excel analysis usable in Google Sheets without losing the cleaned data.

## Files

- `Google_Sheets_Import.xlsx` - 11 tabs: README, Executive_Summary, the four cleaned datasets, the
  sentiment label map and four summary tabs.
- `csv/` - one clean, rectangular CSV per table (snake_case headers, UTF-8 BOM, CRLF), ready for a single-table import.

## Import the whole workbook

1. Upload `Google_Sheets_Import.xlsx` to Google Drive.
2. Right-click it and choose **Open with > Google Sheets**.
3. Choose **File > Save as Google Sheets** to keep an editable copy.

## Add it to the shared Google Sheet

Open the target sheet:
https://docs.google.com/spreadsheets/d/13E5sOcX2nLVwAl5bTQG-5wqK5AjLvtFkSmUtcjt5T_s/edit

Then choose **File > Import > Upload**, select the xlsx and pick **Insert new sheets**.
Use the clean per-table files in `csv/` if you prefer to import one table at a time.

## Rebuild the pivot analysis in Google Sheets

Google Sheets does not keep native Excel PivotTable objects. The data and summary tables transfer;
the pivots are quick to recreate:

1. **Churn by plan:** select the `Churn_Data` tab -> Insert > Pivot table. Rows: `international_plan`;
   Values: COUNTA of `churn` and AVERAGE of `churn`.
2. **Churn by service calls / state:** same data, rows `service_call_band` or `state`.
3. **Churn by value:** rows `high_value_customer`, same two values.
4. **Sentiment by polarity:** select `Sentiment_Data` -> Insert > Pivot table. Rows: `polarity`;
   Values: COUNTA of `text`. Add `platform` or `year` as a column.
5. **Charts:** select the pivot output -> Insert > Chart. Column, bar and donut charts match the workbook.

## What transfers

- Cleaned data, formulas, number formats, merged cells and conditional formatting.
- The static summary tables on `Churn_Summary`, `Sentiment_Summary`, `House_Model` and `Iris_Stats`.

## What does not transfer

- Native Excel PivotTables, PivotCharts and slicers. Recreate them with the steps above.
- Embedded PNG images (the dashboard images) - add them from the `charts/` folder if needed.

## Tab guide

| Tab | Contents |
| --- | --- |
| Executive_Summary | Headline metrics from the report |
| Sentiment_Data | 710 cleaned posts, 21 columns |
| Sentiment_Label_Map | 191 raw labels mapped to three polarities |
| Churn_Data | 3,333 cleaned customers, 28 columns |
| House_Data | 506 cleaned homes, 17 columns |
| Iris_Data | 147 cleaned flowers, 8 columns |
| Churn_Summary | Static churn tables ready to chart |
| Sentiment_Summary | Polarity, platform, country and year tables |
| House_Model | Regression, scenarios, sensitivity and Monte Carlo |
| Iris_Stats | Species means, ANOVA and pairwise tests |

## CSV table files

Every summary tab is also exported as separate clean per-table CSVs in `csv/` so each file has
one header row, consistent columns, no blank rows and snake_case names:

- `Executive_Metadata.csv`, `Headline_Metrics.csv`
- `Churn_By_International_Plan.csv`, `Churn_By_Service_Calls.csv`, `Churn_By_Voice_Mail.csv`, `Churn_By_Customer_Value.csv`, `Churn_Top_States.csv`
- `Sentiment_Polarity_Distribution.csv`, `Sentiment_By_Platform.csv`, `Sentiment_Top_Countries.csv`, `Sentiment_By_Year.csv`
- `House_Model_Fit.csv`, `House_Coefficients.csv`, `House_VIF.csv`, `House_Scenarios.csv`, `House_Rooms_Sensitivity.csv`, `House_Monte_Carlo.csv`
- `Iris_Species_Means.csv`, `Iris_ANOVA.csv`, `Iris_Pairwise_T_Tests.csv`
- `Churn_Data.csv`, `Sentiment_Data.csv`, `House_Data.csv`, `Iris_Data.csv`, `Sentiment_Label_Map.csv`