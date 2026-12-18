# AutoDashboard: a one-click dashboard builder for Excel

A VBA module that takes a raw sales table, cleans it, builds the summary blocks and draws the dashboard. One button, three sheets out.

The point of this repo is not the macro on its own. It is that the same module, unchanged, produces the same three sheets from two completely different files: a supermarket chain with 7 branches and 90 products over 365 days, and a stationery chain with 5 stores and 28 products over 90 days.

All the data here is synthetic. There is no real company, branch or brand in it.

## What it does

| Routine | What it does |
| --- | --- |
| `BuildDashboard` | The entry point. Checks the Data sheet has a header row, then calls the three routines below in order. |
| `CleanData` | Reads Data into memory, keeps only real sales lines, writes a typed table to Clean. Dates arrive as text, ISO text or Excel serials; branch and product names arrive with stray spaces, odd capitals and a " Super" suffix; quantities arrive as text. All of it is normalised, and blank rows, repeated header rows and report trailers are dropped. |
| `BuildSummary` | Writes four blocks on Summary: KPIs, by month, by branch, by product, all computed from Clean so every figure can be traced. |
| `BuildCharts` | Draws the monthly trend and the branch and product bars on Dashboard: alphabetical order, strongest green, weakest red. |

It does not touch the Data sheet, and it does not delete anything outside the three sheets it owns.

## The five pages

The preview PDF is five pages. The workbook has one sheet behind each of them, so the numbers can be traced.

| Page | What it shows | Sheet behind it |
| --- | --- | --- |
| 1. Summary | The same table out of two different businesses, and what the module does | Summary |
| 2. The same dashboard on two datasets | Three charts on the left from the supermarket run, three on the right from the stationery run | Dataset_Aswak, Dataset_Qalam |
| 3. Products and categories | Top eight of each run, and a Pareto of each catalogue | Products |
| 4. Time | Both monthly trends on zero-based axes, and what changes between the runs | Time |
| 5. Method | The four routines, the calculation rules, and the honest status | Method |

The workbook also keeps `Clean_Aswak` and `Clean_Qalam`, the two cleaned tables the outputs were built from.

## Two runs, one module

| Measure | Aswak Al-Waha | Qalam Stores |
| --- | --- | --- |
| Sales lines after cleaning | 109,402 | 3,603 |
| Entities found | 7 branches | 5 stores |
| Products | 90 | 28 |
| Months covered | 12 | 3 |
| Net sales | 98,000,058 | 1,209,054 |
| Top 20% of items carry | 42.6% | 44.8% |
| Strongest entity | Dahlia | Qasr |
| Weakest entity | Gardenia | Roda |
| Last month vs prior | +1.5% | -8.5% |

Nothing in the module changed between the two runs. It reads the Date column and builds as many month columns as the data has, which is why one run has twelve and the other three.

## Honest status

**The module has not been run in a real Excel installation.** Both outputs in the workbook reproduce its documented steps exactly, but they were produced by a Python rebuild of those steps, not by pressing the button in Excel. So the logic is shown and the output shape is shown; the claim that it runs cleanly in Excel is not made.

If you want to test it: save a copy of the workbook as .xlsm, import `AutoDashboard-Builder.bas` with Alt+F11, and run `BuildDashboard` from Alt+F8. If it works for you, that result would replace this paragraph.

## Files
- `AutoDashboard-Builder.bas`: the module, with the install steps and the header names it expects at the top.
- `AutoDashboard-Preview.pdf`: the five pages.
- `AutoDashboard-Output-Two-Datasets.xlsx`: the output on both datasets, one sheet per page plus the two clean tables.
- `AutoDashboard-Sample-Data.xlsx`: the small sample input the module expects on its Data sheet.

## What it does not do
- It does not guess a missing header: an unrecognised column name falls back to position, and the first run should be checked against your own totals.
- It does not compute margin: the input has no cost column, so none is invented.
- It does not forecast, and it does not merge branches: what is in the file is what comes out.
