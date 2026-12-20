-- ============================================================
-- 04_工厂线路分析.sql
-- 目的：工厂汇总、工厂→州线路销量/毛利/平均直线距离
-- 口径与限制：
--   - 工厂归属来自 products.factory；距离计算仅限美国订单（us_zips 可匹配）
--   - 加拿大 200 行（2,953.29 美元）邮编无法匹配 us_zips，已从距离分析剔除
--   - 距离 = 客户邮编质心（us_zips.lat/lng）到发货工厂（factories.lat/lng）的
--     大圆直线距离（Haversine，地球半径 3,958.8 英里），不是公路里程
--   - 工厂汇总表 04 含全部订单；线路表 05/06 仅美国订单
-- 数据源：sales, products, factories, us_zips
-- 日期：2026-12-20
-- ============================================================

-- @export 04_工厂汇总.csv
SELECT
    p.factory,
    COUNT(*)                                                            AS rows,
    ROUND(SUM(s.sales), 2)                                              AS sales,
    ROUND(SUM(s.gross_profit), 2)                                       AS gross_profit,
    ROUND(SUM(s.gross_profit) / SUM(s.sales) * 100, 2)                  AS margin_pct,
    ROUND(SUM(s.sales) / (SELECT SUM(sales) FROM sales) * 100, 2)       AS sales_share_pct
FROM sales s
JOIN products p ON p.product_id = s.product_id
GROUP BY p.factory
ORDER BY sales DESC;

-- @export 05_工厂州线路.csv
WITH rows_dist AS (
    SELECT
        s.row_id,
        s.state,
        p.factory,
        s.sales,
        s.gross_profit,
        3958.8 * 2 * ASIN(SQRT(
            POWER(SIN(RADIANS(f.latitude - z.latitude) / 2), 2) +
            COS(RADIANS(z.latitude)) * COS(RADIANS(f.latitude)) *
            POWER(SIN(RADIANS(f.longitude - z.longitude) / 2), 2)
        )) AS distance_miles
    FROM sales s
    JOIN products  p ON p.product_id = s.product_id
    JOIN factories f ON f.factory    = p.factory
    JOIN us_zips   z ON z.zip        = s.postal_code
),
lanes AS (
    SELECT
        factory,
        state,
        COUNT(*)             AS rows,
        SUM(sales)           AS sales,
        SUM(gross_profit)    AS gross_profit,
        AVG(distance_miles)  AS avg_distance_miles
    FROM rows_dist
    GROUP BY factory, state
)
SELECT
    factory,
    state,
    rows,
    ROUND(sales, 2)                             AS sales,
    ROUND(gross_profit, 2)                      AS gross_profit,
    ROUND(gross_profit / sales * 100, 2)        AS margin_pct,
    ROUND(avg_distance_miles, 1)                AS avg_distance_miles
FROM lanes
ORDER BY sales DESC
LIMIT 20;

-- @export 06_长距离线路关注.csv
-- 销售额 ≥ 100 美元且平均直线距离最长的线路 Top 10（美国订单）
WITH rows_dist AS (
    SELECT
        s.row_id,
        s.state,
        p.factory,
        s.sales,
        3958.8 * 2 * ASIN(SQRT(
            POWER(SIN(RADIANS(f.latitude - z.latitude) / 2), 2) +
            COS(RADIANS(z.latitude)) * COS(RADIANS(f.latitude)) *
            POWER(SIN(RADIANS(f.longitude - z.longitude) / 2), 2)
        )) AS distance_miles
    FROM sales s
    JOIN products  p ON p.product_id = s.product_id
    JOIN factories f ON f.factory    = p.factory
    JOIN us_zips   z ON z.zip        = s.postal_code
),
lanes AS (
    SELECT
        factory,
        state,
        COUNT(*)             AS rows,
        SUM(sales)           AS sales,
        AVG(distance_miles)  AS avg_distance_miles
    FROM rows_dist
    GROUP BY factory, state
)
SELECT
    factory,
    state,
    rows,
    ROUND(sales, 2)               AS sales,
    ROUND(avg_distance_miles, 1)  AS avg_distance_miles
FROM lanes
WHERE sales >= 100
ORDER BY avg_distance_miles DESC
LIMIT 10;
