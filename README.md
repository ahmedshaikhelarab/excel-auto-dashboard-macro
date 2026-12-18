# One-click dashboard macro for Excel (VBA)

Paste raw sales data into the Data sheet, press one button, and get a cleaned table, a KPI summary, a monthly trend and branch and product charts on one dashboard sheet.

## What it does
1. Reads the table on the Data sheet.
2. Cleans it: trims stray spaces, removes blank rows and duplicate headers, and parses the date formats it finds.
3. Builds the summary tables: totals and KPIs, sales by month, sales by branch, sales by product.
4. Draws the charts and places them on the dashboard sheet.

## What it expects
A tabular, sales-style table: one row per line, with a date, a branch, a product and the sales figures. Columns are matched by header name; when a header is not recognised the macro falls back to the column's position, so check the summary against your own totals the first time you run it on a new dataset.

## How to use it
1. Open AutoDashboard-AR-EN.xlsm and click Enable Content when Excel asks, or the macro will not run.
2. Go to the Data sheet and paste your table in place of the sample.
3. Press the button on the Data sheet.
4. Read the dashboard sheet. If a number looks wrong, check the header row first.

The workbook ships with a sample dataset, so it can be run once before any real data goes in.

## The code
The macro is one standard module inside the workbook.
