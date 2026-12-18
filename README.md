# One-click dashboard macro for Excel (VBA)

Paste raw sales data into the Data sheet, press one button, and get a cleaned table, a KPI summary, a monthly trend and branch and product charts on one dashboard sheet.

## What it does
1. Reads the table on the Data sheet, in one pass.
2. Cleans it: finds the header row, drops blank rows, repeated headers and report trailers, parses dates in several formats, trims names, and keeps only real sales lines.
3. Builds the summary tables: totals and KPIs, sales by month, sales by branch, top 10 products.
4. Draws the charts on the Dashboard sheet and leaves the Data sheet untouched.

## What it expects
A tabular, sales-style table: one row per line, with a date, a branch, a product, a quantity and a price. Category is optional. Columns are matched by header name, with common alternatives accepted (Store for Branch, Item for Product, Units for Qty, Unit Price for Price). When a header is not recognised the macro falls back to the column's position, in the order above, so check the summary against your own totals the first time you run it on a new dataset.

## How to use it
1. Open AutoDashboard-Sample-Data.xlsx and save it as an .xlsm (File > Save As > Excel Macro-Enabled Workbook), or use your own workbook with a Data sheet.
2. Click Enable Content when Excel asks, or the macro will not run.
3. Press Alt+F11, then File > Import File... and choose AutoDashboard-Builder.bas.
4. Back in Excel, press Alt+F8, pick BuildDashboard and press Options... to assign it to a button.
5. Press the button. Clean, Summary and Dashboard are written; Data is never changed.

The sample workbook ships with deliberately messy data: dates as text in three formats and as Excel serial numbers, branch names in capitals or with a leading space, product names with stray spaces, blank rows, a repeated header and a Total trailer.

## The code, routine by routine
- BuildDashboard is the entry point. It switches off screen updating and automatic calculation, calls the three stages in order, and switches them back on. One error handler covers the whole run and names the two usual causes in plain words: no header row it recognises, or a date it cannot read.
- CleanData reads the whole Data sheet into memory once. Reading a range cell by cell is what makes macro workbooks feel slow; one read into a variant array avoids that. It then looks for the header row, maps the columns, and walks the rows: skip a repeated header, parse the date, parse quantity and price, trim branch and product. A row is kept only if it has a date, a branch, a product and a non-zero quantity. The kept rows are written to Clean in one block, then formatted and filtered.
- ParseDate accepts a real date, dd/mm/yyyy, yyyy-mm-dd, dd.mm.yyyy, and an Excel serial number stored as text. If it cannot read the value it returns False and the row is skipped rather than guessed at.
- ParseNumber strips spaces, thousands separators and currency text before converting, so " 1,250 " and "1,250 EGP" both read as 1250.
- HeaderKey and ColIndex reduce header names to a key, so Unit Price, unit_price and Price all match the same column.
- IsHeaderRepeat counts recognised header words in a row; three or more means the export repeated its header and the row is skipped.
- BuildSummary walks the clean table once, aggregating into Scripting.Dictionary objects: total, units, line count, by month, by branch, by product. Nothing is hard-coded to a fixed number of branches or products.
- SortedKeys sorts dictionary keys as text, which is why months read in calendar order. TopKeys returns the n largest values, which is how the top 10 products are chosen.
- BuildCharts deletes only the charts it owns, finds the three summary tables by their header text rather than fixed cell addresses, and adds the charts.

## Changing it
- The KPI list is the WriteKpi block in BuildSummary: add or remove a line and it appears in the summary.
- Top 10 is the 10 in TopKeys(pr, 10).
- Branch order in the summary is alphabetical by design. If you need a fixed reporting order instead, replace SortedKeys(br) with an explicit array of branch names.

## Files
- AutoDashboard-Builder.bas: the module. Import it into any workbook with a Data sheet.
- AutoDashboard-Sample-Data.xlsx: the messy sample table plus an Instructions sheet.

## Honest status
The module has not been run in a real Excel installation. It is published as source so it can be read and edited; run it on a copy of your own file first, and if it stops, the message box gives the error number and description to send back.
