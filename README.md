# Automated Monthly Sales Report: Excel + Power Query + SQL Server

A one-page monthly sales report that **refreshes from SQL Server in one click**.
It replaces the usual monthly routine of exporting data, pasting it into Excel, rebuilding
pivots and re-checking formulas.

This is the kind of recurring reporting I automated as a Data Analyst in FMCG. The data here is
public (UCI Online Retail II) and comes from the database built in
[retail-sales-kpi-analysis](https://github.com/Mustafa105/retail-sales-kpi-analysis).

![Report](images/report.png)

**[Download the workbook](Monthly_Sales_Report.xlsx)** (Excel 365). It opens with the data
cached, so it works without SQL Server; *Refresh All* needs the database.

## What it does

| Feature | How it is built |
|---|---|
| Month and country selectors | Data-validation drop-downs fed by Power Query tables, so new months and countries appear automatically |
| KPI block: revenue, orders, AOV, active customers, units, returns | `SUMIFS` on structured table references; comparisons with previous month (`EDATE -1`) and same month last year (`EDATE -12`) |
| Green / red changes | Conditional formatting. For return rate the colours are reversed (an increase is bad) and the change is in percentage points |
| 13-month trend + chart | Formulas driven by the selected month, a native Excel line chart, and data bars |
| Top 10 countries | Dynamic arrays: `FILTER` → `SORTBY` → `TAKE`, with share of total |
| Data refresh | 3 Power Query queries ([`powerquery/`](powerquery/)) reading SQL Server views ([`sql/`](sql/)) |
| KPI definitions | Documented on the *About* sheet and identical to the SQL views |

## A design decision worth explaining

Distinct customers **cannot be summed across countries**: a customer who orders from two
countries would be counted twice. So "All countries" reads a separate monthly-total table
(`tblTotal`), and a single country reads the month × country table (`tblCountry`).
Summing the country rows would have silently overstated active customers.

## Tested, not just built

[`build/test_report.ps1`](build/test_report.ps1) opens the workbook, switches between three
month/country selections and compares **24 KPI cells with the same numbers calculated directly
in SQL Server**. It also checks that the top-10 ranking is sorted. Last run: 24/24 match, 0 failures.

```
2011-11-01  All countries   Revenue   excel=1,442,904.74  sql=1,442,904.74  OK
2011-01-01  United Kingdom  Customers excel=       643.00 sql=       643.00 OK
2010-06-01  Germany         Returned  excel=       131.24 sql=       131.24 OK
...
Failures: 0
```

## Repository structure

```
Monthly_Sales_Report.xlsx     the report
sql/report_source_views.sql   month x country and monthly-total views (+ reconciliation check)
powerquery/*.pq               M code of the three queries
build/build_report.ps1        rebuilds the workbook from scratch (Excel COM automation)
build/test_report.ps1         checks Excel against SQL Server, exports the screenshot
```

## How to rebuild

1. Build the `RetailAnalytics` database ([retail-sales-kpi-analysis](https://github.com/Mustafa105/retail-sales-kpi-analysis)).
2. `sqlcmd -S localhost\SQLEXPRESS -E -C -i sql/report_source_views.sql`
3. `powershell -ExecutionPolicy Bypass -File build/build_report.ps1`
4. `powershell -ExecutionPolicy Bypass -File build/test_report.ps1`

---

*AI note: built with an AI-assisted workflow (Claude Code). I designed the report layout and KPI
logic, reviewed the formulas and verified the results against SQL Server.*
