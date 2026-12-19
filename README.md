# Monthly Sales Report (Excel + Power Query)

At Fridal a big part of my job was monthly reporting. The first version of a report was usually
copy-paste: export from the system, paste into Excel, fix the pivots, check everything again.
Automating those steps is how I cut a lot of the manual work.

This is a public-data version of that kind of report. It uses the clean sales data from my
[retail sales analysis](https://github.com/Mustafa105/retail-sales-kpi-analysis).

![Report](images/report.png)

**[Download the workbook](Monthly_Sales_Report.xlsx)** (Excel 365). The data is saved inside,
so it opens without SQL Server. Only *Refresh All* needs the database.

## How it works

- **Data:** two SQL Server views ([`sql/report_views.sql`](sql/report_views.sql)), one by month and
  country and one with monthly totals. Power Query loads them into Excel tables. Next month's
  data appears after *Data → Refresh All*.
- **Selectors:** pick a month and a country from the drop-down lists.
- **KPIs:** `SUMIFS` on the tables, compared with the previous month and the same month last
  year. Green/red with conditional formatting (for returns, up is red).
- **Top 10 countries:** `FILTER` + `SORTBY` + `TAKE`, so it updates by itself.
- **Last 13 months:** table with data bars plus a line chart.

One thing I had to think about: you can't add up customers across countries, because one
customer can order for more than one country and would be counted twice. So "All countries"
reads the totals view, and a single country reads the country view.

## Checking the numbers

Before using it I compared the report with the same numbers calculated directly in SQL
(revenue, orders, customers, units and returns) for three different month/country selections.
They all matched.

---

I used Claude Code (AI) to help build parts of this. The layout, the KPIs and the checks were
my decisions, and I checked the results against SQL Server.
