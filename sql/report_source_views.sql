/* =============================================================================
   report_source_views.sql
   Source views for the Excel monthly report. Built on the RetailAnalytics
   database from the retail-sales-kpi-analysis project.

   Grain: one row per month x country. All measures are additive across
   countries EXCEPT customers (a distinct count), which is why a separate
   monthly total view is provided for the "All countries" view of the report.
============================================================================= */
USE RetailAnalytics;
GO

CREATE OR ALTER VIEW mart.rpt_month_country AS
WITH s AS (
    SELECT DATEFROMPARTS(YEAR(invoice_date), MONTH(invoice_date), 1) AS month_start,
           country,
           SUM(revenue)                AS revenue,
           COUNT(DISTINCT invoice)     AS orders,
           COUNT(DISTINCT customer_id) AS customers,
           SUM(quantity)               AS units
    FROM mart.fact_sales
    WHERE invoice_date < '2011-12-01'
    GROUP BY DATEFROMPARTS(YEAR(invoice_date), MONTH(invoice_date), 1), country
),
r AS (
    SELECT DATEFROMPARTS(YEAR(invoice_date), MONTH(invoice_date), 1) AS month_start,
           country,
           SUM(returned_value) AS returned_value
    FROM mart.fact_returns
    WHERE invoice_date < '2011-12-01'
    GROUP BY DATEFROMPARTS(YEAR(invoice_date), MONTH(invoice_date), 1), country
)
SELECT s.month_start, s.country, s.revenue, s.orders, s.customers, s.units,
       COALESCE(r.returned_value, 0) AS returned_value
FROM s
LEFT JOIN r ON r.month_start = s.month_start AND r.country = s.country;
GO

CREATE OR ALTER VIEW mart.rpt_month_total AS
SELECT month_start, revenue, orders, active_customers AS customers, units, returned_value
FROM mart.kpi_monthly;
GO

-- Check: country rows add up to the monthly totals (customers excepted)
SELECT t.month_start,
       t.revenue - SUM(c.revenue) AS revenue_diff,
       t.orders  - SUM(c.orders)  AS orders_diff
FROM mart.rpt_month_total t
JOIN mart.rpt_month_country c ON c.month_start = t.month_start
GROUP BY t.month_start, t.revenue, t.orders
HAVING t.revenue <> SUM(c.revenue) OR t.orders <> SUM(c.orders);
GO
