-- ============================================================
-- 05_情景测算底表.sql
-- 目的：候选发货工厂调整的方向性情景测算（“当前工厂” vs “最近工厂”）
-- 假设（重要，报告必须同步披露）：
--   1. 仅美国订单（9,994 行 / 138,830.34 美元）；加拿大 200 行邮编无法匹配被剔除
--   2. 5 家工厂均为任意产品的候选发货工厂（忽略产品-工厂绑定、产能、原料、单位成本差异）
--   3. 运输成本与直线距离成正比，不区分运费率、时效、服务水平
--   4. 距离为 ZIP 质心到工厂的大圆直线距离（Haversine，英里），不是公路里程
--   5. 结果只用于方向性讨论，不能当作真实降本金额或承诺
-- 口径：
--   - 当前加权平均距离 = SUM(sales × 当前工厂距离) / SUM(sales)
--   - 最近工厂 = 同一订单行在 5 家工厂中直线距离最小者
--   - 可切换销售占比 = 最近工厂 ≠ 当前工厂的订单行销售额 / 美国销售额
-- 数据源：sales, products, factories, us_zips
-- 日期：2026-12-20
-- ============================================================

-- @export 07_情景测算_总体.csv
WITH candidates AS (
    SELECT
        s.row_id,
        s.state,
        s.sales,
        p.factory       AS current_factory,
        f.factory       AS candidate_factory,
        3958.8 * 2 * ASIN(SQRT(
            POWER(SIN(RADIANS(f.latitude - z.latitude) / 2), 2) +
            COS(RADIANS(z.latitude)) * COS(RADIANS(f.latitude)) *
            POWER(SIN(RADIANS(f.longitude - z.longitude) / 2), 2)
        )) AS miles
    FROM sales s
    JOIN products  p ON p.product_id = s.product_id
    JOIN us_zips   z ON z.zip        = s.postal_code
    CROSS JOIN factories f
),
ranked AS (
    SELECT
        candidates.*,
        ROW_NUMBER() OVER (PARTITION BY row_id ORDER BY miles, candidate_factory) AS rn
    FROM candidates
),
per_row AS (
    SELECT
        row_id,
        state,
        sales,
        current_factory,
        MAX(CASE WHEN candidate_factory = current_factory THEN miles END) AS current_miles,
        MAX(CASE WHEN rn = 1 THEN miles END)                              AS nearest_miles,
        MAX(CASE WHEN rn = 1 THEN candidate_factory END)                  AS nearest_factory
    FROM ranked
    GROUP BY row_id, state, sales, current_factory
)
SELECT '美国订单行数' AS metric, COUNT(*) AS value, '行' AS unit FROM per_row
UNION ALL
SELECT '美国销售额', ROUND(SUM(sales), 2), '美元' FROM per_row
UNION ALL
SELECT '当前工厂销售加权平均直线距离', ROUND(SUM(sales * current_miles) / SUM(sales), 1), '英里' FROM per_row
UNION ALL
SELECT '最近工厂销售加权平均直线距离', ROUND(SUM(sales * nearest_miles) / SUM(sales), 1), '英里' FROM per_row
UNION ALL
SELECT '加权平均距离可减少',
       ROUND((SUM(sales * current_miles) - SUM(sales * nearest_miles)) / SUM(sales), 1),
       '英里' FROM per_row
UNION ALL
SELECT '加权平均距离降幅',
       ROUND((1 - SUM(sales * nearest_miles) / SUM(sales * current_miles)) * 100, 1),
       '%' FROM per_row
UNION ALL
SELECT '可切换工厂的销售额占比',
       ROUND(SUM(CASE WHEN nearest_factory <> current_factory THEN sales ELSE 0 END)
             / SUM(sales) * 100, 1),
       '%' FROM per_row
UNION ALL
SELECT '可切换工厂的订单行占比',
       ROUND(SUM(CASE WHEN nearest_factory <> current_factory THEN 1 ELSE 0 END) * 100.0
             / COUNT(*), 1),
       '%' FROM per_row
UNION ALL
SELECT '因邮编未匹配被剔除的加拿大订单行数', COUNT(*), '行'
FROM sales s LEFT JOIN us_zips z ON z.zip = s.postal_code WHERE z.zip IS NULL
UNION ALL
SELECT '因邮编未匹配被剔除的加拿大销售额', ROUND(SUM(s.sales), 2), '美元'
FROM sales s LEFT JOIN us_zips z ON z.zip = s.postal_code WHERE z.zip IS NULL;

-- @export 08_情景测算_工厂对比.csv
WITH candidates AS (
    SELECT
        s.row_id,
        s.sales,
        p.factory AS current_factory,
        f.factory AS candidate_factory,
        3958.8 * 2 * ASIN(SQRT(
            POWER(SIN(RADIANS(f.latitude - z.latitude) / 2), 2) +
            COS(RADIANS(z.latitude)) * COS(RADIANS(f.latitude)) *
            POWER(SIN(RADIANS(f.longitude - z.longitude) / 2), 2)
        )) AS miles
    FROM sales s
    JOIN products  p ON p.product_id = s.product_id
    JOIN us_zips   z ON z.zip        = s.postal_code
    CROSS JOIN factories f
),
ranked AS (
    SELECT
        candidates.*,
        ROW_NUMBER() OVER (PARTITION BY row_id ORDER BY miles, candidate_factory) AS rn
    FROM candidates
),
per_row AS (
    SELECT
        row_id,
        sales,
        current_factory,
        MAX(CASE WHEN candidate_factory = current_factory THEN miles END) AS current_miles,
        MAX(CASE WHEN rn = 1 THEN candidate_factory END)                  AS nearest_factory
    FROM ranked
    GROUP BY row_id, sales, current_factory
)
SELECT
    f.factory,
    SUM(CASE WHEN pr.current_factory = f.factory THEN 1 ELSE 0 END)                AS current_rows,
    ROUND(SUM(CASE WHEN pr.current_factory = f.factory THEN pr.sales ELSE 0 END), 2) AS current_sales,
    ROUND(SUM(CASE WHEN pr.current_factory = f.factory THEN pr.sales * pr.current_miles ELSE 0 END)
          / NULLIF(SUM(CASE WHEN pr.current_factory = f.factory THEN pr.sales ELSE 0 END), 0), 1)
                                                                                   AS current_weighted_avg_distance_miles,
    SUM(CASE WHEN pr.nearest_factory = f.factory THEN 1 ELSE 0 END)                AS nearest_rows,
    ROUND(SUM(CASE WHEN pr.nearest_factory = f.factory THEN pr.sales ELSE 0 END), 2) AS nearest_sales,
    SUM(CASE WHEN pr.nearest_factory = f.factory THEN 1 ELSE 0 END)
        - SUM(CASE WHEN pr.current_factory = f.factory THEN 1 ELSE 0 END)          AS row_change
FROM factories f
CROSS JOIN per_row pr
GROUP BY f.factory
ORDER BY current_sales DESC;
