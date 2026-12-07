# Google Sheets import pack

Prepared by **Imaan Abrahams** - Codveda Advanced Excel & Data Analysis internship - 04 December 2026.

This folder makes the Excel analysis usable in Google Sheets without losing the cleaned data.

## Files

- `Google_Sheets_Import.xlsx` - 11 tabs: README, Executive_Summary, the four cleaned datasets, the
  sentiment label map and four summary tabs.
- `csv/` - one CSV per tab, for importing a single table at a time.

## Import the whole workbook

1. Upload `Google_Sheets_Import.xlsx` to Google Drive.
2. Right-click it and choose **Open with > Google Sheets**.
3. Choose **File > Save as Google Sheets** to keep an editable copy.

## Add it to the shared Google Sheet

Open the target sheet:
https://docs.google.com/spreadsheets/d/13E5sOcX2nLVwAl5bTQG-5wqK5AjLvtFkSmUtcjt5T_s/edit

Then choose **File > Import > Upload**, select the xlsx and pick **Insert new sheets**.
Use the files in `csv/` if you prefer one tab per table.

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