-- ============================================================
-- 02_目标达成.sql
-- 目的：2024 年各事业部销售额 vs 年度目标，计算达成率与缺口
-- 口径：事业部归属统一采用产品主表 products.division
--       （销售表有 6 行 OTH-FIZ-56000 记为 Sugar，产品主表为 Other，按口径统一修正）
--       达成率 = 2024 销售额 / 目标 × 100%；缺口 = 2024 销售额 − 目标（正数为超额）
-- 数据源：sales, products, targets
-- 日期：2026-12-20
-- ============================================================

-- @export 02_事业部目标达成_2024.csv
SELECT
    p.division                                                                        AS division,
    ROUND(SUM(s.sales), 2)                                                            AS sales_2024,
    ROUND(t.target, 2)                                                                AS target_2024,
    ROUND(SUM(s.sales) - t.target, 2)                                                 AS gap_amount,
    ROUND(SUM(s.sales) / t.target * 100, 2)                                           AS attainment_pct,
    CASE WHEN SUM(s.sales) >= t.target THEN '达标' ELSE '未达标' END                  AS status,
    ROUND(SUM(s.gross_profit), 2)                                                     AS gross_profit_2024,
    ROUND(SUM(s.gross_profit) / SUM(s.sales) * 100, 2)                                AS margin_pct
FROM sales s
JOIN products p ON p.product_id = s.product_id
JOIN targets  t ON t.division   = p.division
WHERE substr(s.order_date, 1, 4) = '2024'
GROUP BY p.division, t.target
ORDER BY SUM(s.sales) DESC;

-- 校验参考（不导出）：2024 各事业部合计应等于 46,968.11，目标合计 45,000
-- SELECT ROUND(SUM(sales), 2) FROM sales WHERE substr(order_date, 1, 4) = '2024';
-- SELECT SUM(target) FROM targets;
