-- ============================================================
-- 03_产品与利润.sql
-- 目的：15 个产品的销售、销量、毛利、毛利率、销售/毛利贡献占比与排名
-- 口径：
--   - 销售占比 = 产品销售额 / 全部销售额 × 100%
--   - 毛利占比 = 产品毛利 / 全部毛利 × 100%
--   - 贡献差（百分点）= 毛利占比 − 销售占比；为负说明利润贡献落后于收入贡献
--   - flag：贡献差 < −0.5 个百分点 → “重点排查：利润贡献落后于收入贡献”
--   - 事业部以 products.division 为准
-- 数据源：sales, products
-- 日期：2026-12-20
-- ============================================================

-- @export 03_产品利润排名.csv
WITH totals AS (
    SELECT SUM(sales) AS total_sales, SUM(gross_profit) AS total_gp
    FROM sales
),
prod AS (
    SELECT
        p.product_id,
        p.product_name,
        p.division,
        p.factory,
        COUNT(*)             AS rows,
        SUM(s.units)         AS units,
        SUM(s.sales)         AS sales,
        SUM(s.gross_profit)  AS gross_profit
    FROM sales s
    JOIN products p ON p.product_id = s.product_id
    GROUP BY p.product_id, p.product_name, p.division, p.factory
),
shares AS (
    SELECT
        prod.*,
        sales / (SELECT total_sales FROM totals)        AS sales_share,
        gross_profit / (SELECT total_gp FROM totals)   AS gp_share
    FROM prod
)
SELECT
    product_id,
    product_name,
    division,
    factory,
    rows,
    units,
    ROUND(sales, 2)                                            AS sales,
    ROUND(gross_profit, 2)                                     AS gross_profit,
    ROUND(gross_profit / sales * 100, 2)                       AS margin_pct,
    ROUND(sales_share * 100, 2)                                AS sales_share_pct,
    ROUND(gp_share * 100, 2)                                   AS gp_share_pct,
    ROUND((gp_share - sales_share) * 100, 2)                   AS contribution_gap_pp,
    RANK() OVER (ORDER BY gross_profit DESC)                   AS profit_rank,
    CASE
        WHEN (gp_share - sales_share) * 100 < -0.5
        THEN '重点排查：利润贡献落后于收入贡献'
        ELSE '正常'
    END                                                        AS flag
FROM shares
ORDER BY sales DESC;
