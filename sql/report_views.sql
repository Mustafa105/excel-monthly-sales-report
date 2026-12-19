-- report_views.sql
-- Two views the Excel report reads with Power Query.
-- They use the clean `sales` and `returns` tables from the retail-sales-kpi-analysis project.
-- Dec 2011 is left out because the data stops on 9 Dec.

USE OnlineRetail;
GO

-- One row per month and country
CREATE OR ALTER VIEW monthly_sales_by_country AS
WITH s AS (
    SELECT DATEFROMPARTS(YEAR(order_date), MONTH(order_date), 1) AS month,
           country,
           SUM(revenue)                AS revenue,
           COUNT(DISTINCT invoice)     AS orders,
           COUNT(DISTINCT customer_id) AS customers,
           SUM(quantity)               AS units
    FROM sales
    WHERE order_date < '2011-12-01'
    GROUP BY DATEFROMPARTS(YEAR(order_date), MONTH(order_date), 1), country
),
r AS (
    SELECT DATEFROMPARTS(YEAR(return_date), MONTH(return_date), 1) AS month,
           country,
           SUM(returned_value) AS returned_value
    FROM returns
    WHERE return_date < '2011-12-01'
    GROUP BY DATEFROMPARTS(YEAR(return_date), MONTH(return_date), 1), country
)
SELECT s.month, s.country, s.revenue, s.orders, s.customers, s.units,
       ISNULL(r.returned_value, 0) AS returned_value
FROM s
LEFT JOIN r ON r.month = s.month AND r.country = s.country;
GO

-- One row per month, all countries together.
-- I need this separately because customers can't be added up across countries
-- (someone who orders for two countries would be counted twice).
CREATE OR ALTER VIEW monthly_sales_total AS
WITH s AS (
    SELECT DATEFROMPARTS(YEAR(order_date), MONTH(order_date), 1) AS month,
           SUM(revenue)                AS revenue,
           COUNT(DISTINCT invoice)     AS orders,
           COUNT(DISTINCT customer_id) AS customers,
           SUM(quantity)               AS units
    FROM sales
    WHERE order_date < '2011-12-01'
    GROUP BY DATEFROMPARTS(YEAR(order_date), MONTH(order_date), 1)
),
r AS (
    SELECT DATEFROMPARTS(YEAR(return_date), MONTH(return_date), 1) AS month,
           SUM(returned_value) AS returned_value
    FROM returns
    WHERE return_date < '2011-12-01'
    GROUP BY DATEFROMPARTS(YEAR(return_date), MONTH(return_date), 1)
)
SELECT s.month, s.revenue, s.orders, s.customers, s.units,
       ISNULL(r.returned_value, 0) AS returned_value
FROM s
LEFT JOIN r ON r.month = s.month;
GO
