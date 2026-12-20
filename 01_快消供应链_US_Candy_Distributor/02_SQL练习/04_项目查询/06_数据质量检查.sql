-- ============================================================
-- 06_数据质量检查.sql
-- 目的：把项目中的数据边界与质量问题固化为可复现的检查表
-- 说明：所有检查均基于 candy_distributor.db（由原始 CSV 只读导入）
-- 数据源：sales, products, us_zips
-- 日期：2026-12-20
-- ============================================================

-- @export 09_数据质量检查.csv
SELECT '销售明细行数' AS check_item, COUNT(*) AS result, '行' AS unit,
       '一行 = 订单-产品明细行；Row ID 唯一' AS note FROM sales
UNION ALL
SELECT '不同 Order ID 数', COUNT(DISTINCT order_id), '个',
       'Order ID 不唯一，按 Order ID 口径统计订单量' FROM sales
UNION ALL
SELECT '对应多行明细的 Order ID 数', COUNT(*), '个',
       '这些 Order ID 各对应 ≥2 行明细（共 3,018 行），不能把明细行数当订单数'
FROM (SELECT order_id FROM sales GROUP BY order_id HAVING COUNT(*) > 1)
UNION ALL
SELECT '同客户+同产品+同日期但不同 Order ID 的组数', COUNT(*), '组',
       '同一客户同一天重复购买同产品却拆成不同订单，订单量口径需说明'
FROM (SELECT customer_id, product_id, order_date FROM sales
      GROUP BY customer_id, product_id, order_date HAVING COUNT(DISTINCT order_id) > 1)
UNION ALL
SELECT '销售表与产品表事业部不一致行数', COUNT(*), '行',
       '产品 OTH-FIZ-56000：销售表记 Sugar，产品主表为 Other（销售额 78.75），统一以 products 为准'
FROM sales s JOIN products p ON p.product_id = s.product_id WHERE s.division <> p.division
UNION ALL
SELECT '相关不一致行销售额', ROUND(SUM(s.sales), 2), '美元',
       '金额小但会导致事业部口径错位，因此统一以 products.division 为准'
FROM sales s JOIN products p ON p.product_id = s.product_id WHERE s.division <> p.division
UNION ALL
SELECT '加拿大订单行数', COUNT(*), '行',
       'Postal Code 为加拿大格式（如 V5K、M2N），无法匹配美国邮编表 us_zips'
FROM sales WHERE country <> 'United States'
UNION ALL
SELECT '加拿大订单销售额', ROUND(SUM(sales), 2), '美元',
       '线路与距离分析（情景测算）剔除这 200 行'
FROM sales WHERE country <> 'United States'
UNION ALL
SELECT 'Postal Code 以 0 开头的行数', COUNT(*), '行',
       '邮编按 TEXT 存储保留前导 0（如 02908）；若存为数字会丢失 0 导致无法匹配 us_zips'
FROM sales WHERE postal_code LIKE '0%'
UNION ALL
SELECT '前导 0 邮编中可匹配 us_zips 的行数', COUNT(*), '行',
       '449 行前导 0 邮编全部可匹配 us_zips；未匹配的 200 行均为加拿大邮编（非前导 0）'
FROM sales s JOIN us_zips z ON z.zip = s.postal_code WHERE s.postal_code LIKE '0%'
UNION ALL
SELECT '销售额 ≠ 毛利 + 成本 的行数', COUNT(*), '行',
       '核对 Sales = Gross Profit + Cost，数据自洽'
FROM sales WHERE ABS(sales - gross_profit - cost) > 0.01
UNION ALL
SELECT '关键数值字段空值行数', COUNT(*), '行',
       'sales / units / gross_profit / cost 均无缺失'
FROM sales WHERE sales IS NULL OR units IS NULL OR gross_profit IS NULL OR cost IS NULL
UNION ALL
SELECT 'Ship Date 最小滞后天数', CAST(MIN(julianday(ship_date) - julianday(order_date)) AS INTEGER), '天',
       '正常配送不可能滞后数千天，说明 Ship Date 整体被平移约 2000 天'
FROM sales
UNION ALL
SELECT 'Ship Date 最大滞后天数', CAST(MAX(julianday(ship_date) - julianday(order_date)) AS INTEGER), '天',
       '与订单日期跨度（2021–2024）及 Ship Date 年份（2026–2030）对照可见异常'
FROM sales
UNION ALL
SELECT 'Ship Date 平均滞后天数', ROUND(AVG(julianday(ship_date) - julianday(order_date)), 1), '天',
       '按运输方式：Same Day 约 2000 天，Standard Class 约 2005 天；Ship Date 不用于配送时长/OTIF 分析'
FROM sales;
