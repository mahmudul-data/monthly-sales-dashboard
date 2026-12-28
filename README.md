# Monthly sales dashboard

**Sample project - fictional data**

![Cover](images/cover.png)

A sales report for a small trading company. Choose a month in one cell and every number, chart and table follows it.

**[Open the live Google Sheet (view only)](https://docs.google.com/spreadsheets/d/16iQvU4reF0kKb7cfBnGF0-07-U4IGPOfDWo_j78sB40/edit?usp=sharing)** or download [Monthly_Sales_Dashboard.xlsx](Monthly_Sales_Dashboard.xlsx).

## What it answers
- How much did we sell this month, and is it above target?
- Which products, categories and regions bring in the money?
- Is the margin moving?

## What is inside
| Sheet | Purpose |
|---|---|
| Dashboard | Key numbers, one-line summary, charts, top products, sales team |
| Monthly | Twelve months with targets, margin and change |
| Breakdown | The chosen month by category, region, person and product |
| Data | 1,691 fictional orders |
| Guide | Short instructions |

## Google Apps Script
[`apps_script/Code.gs`](apps_script/Code.gs) adds a **Report** menu to the sheet:
- **Refresh** fills the formulas for new orders and selects the newest month
- **Email PDF** sends the dashboard as a PDF
- **Send every month** does this on the 1st of each month

To install it, copy the sheet, open Extensions > Apps Script, paste the file and reload. Google asks for permission on the first run.

## Screenshots
![Dashboard](images/1_dashboard.png)

![Monthly](images/2_monthly.png)

![Breakdown](images/3_breakdown.png)

## Run it yourself
Requires Python 3.10 or newer.

```
pip install -r requirements.txt
python generate_data.py
python build_workbook.py
```

Open the new workbook once in Excel and save it, so the formulas are calculated. Then run `python verify.py`: it recomputes the results from the CSV files without using the workbook formulas and compares them.

`sheet_kit.py` holds the shared layout, `generate_data.py` makes the fictional data, `build_workbook.py` writes the workbook, `verify.py` checks it.

---
Made by Mahmudul Alam, Data, Excel & Automation Specialist. More samples: [portfolio](https://github.com/Chand-01/portfolio)
