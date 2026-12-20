-- ============================================================
-- 01_整体经营指标.sql
-- 目的：2021–2024 年整体销售、订单、销量、毛利、毛利率与增长趋势
-- 口径：销售表一行 = 订单-产品明细行；销售额/毛利/销量按明细求和；
--       订单数 = COUNT(DISTINCT order_id)；
--       毛利率 = SUM(gross_profit) / SUM(sales)（加权口径，不是明细毛利率的简单平均）
-- 注意：Ship Date 存在约 2000 天系统性偏移，不参与任何指标计算
-- 数据源：02_SQL练习/candy_distributor.db（sales）
-- 日期：2026-12-20
-- ============================================================

-- @export 01_年度经营指标.csv
WITH yearly AS (
    SELECT
        substr(order_date, 1, 4) AS year,
        COUNT(*)                 AS rows,
        COUNT(DISTINCT order_id) AS orders,
        SUM(units)               AS units,
        SUM(sales)               AS sales,
        SUM(gross_profit)        AS gross_profit
    FROM sales
    GROUP BY substr(order_date, 1, 4)
)
SELECT
    year,
    rows,
    orders,
    units,
    ROUND(sales, 2)                                                          AS sales,
    ROUND(gross_profit, 2)                                                   AS gross_profit,
    ROUND(gross_profit / sales * 100, 2)                                     AS margin_pct,
    ROUND((sales - LAG(sales) OVER (ORDER BY year))
          / LAG(sales) OVER (ORDER BY year) * 100, 2)                        AS sales_yoy_pct,
    ROUND((gross_profit - LAG(gross_profit) OVER (ORDER BY year))
          / LAG(gross_profit) OVER (ORDER BY year) * 100, 2)                 AS gp_yoy_pct
FROM yearly
ORDER BY year;

-- @export 01b_月度销售趋势.csv
-- 月度销售额与毛利率（48 个月，用于趋势图）
SELECT
    substr(order_date, 1, 7)               AS month,
    COUNT(*)                               AS rows,
    ROUND(SUM(sales), 2)                   AS sales,
    ROUND(SUM(gross_profit), 2)            AS gross_profit,
    ROUND(SUM(gross_profit) / SUM(sales) * 100, 2) AS margin_pct
FROM sales
GROUP BY substr(order_date, 1, 7)
ORDER BY month;

-- @export 01c_区域汇总.csv
-- 按 Region 汇总（整体结构）
SELECT
    region,
    COUNT(*)                                                   AS rows,
    ROUND(SUM(sales), 2)                                       AS sales,
    ROUND(SUM(gross_profit), 2)                                AS gross_profit,
    ROUND(SUM(gross_profit) / SUM(sales) * 100, 2)             AS margin_pct,
    ROUND(SUM(sales) / (SELECT SUM(sales) FROM sales) * 100, 2) AS sales_share_pct
FROM sales
GROUP BY region
ORDER BY sales DESC;
