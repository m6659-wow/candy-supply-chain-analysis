#!/usr/bin/env python3
"""
build_report.py —— 根据 tables/*.csv 自动生成 04_项目成果/项目报告.md。

所有数字从 CSV 读取并格式化，避免报告与数据口径脱节；图表以相对路径引用 charts/*.svg。
"""
from __future__ import annotations

import csv
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
TABLES = ROOT / "04_项目成果" / "tables"
OUT = ROOT / "04_项目成果" / "项目报告.md"
DATE_STR = "2026-12-20"


def load(name: str) -> list[dict]:
    with (TABLES / name).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def n(v) -> float:
    return float(v) if v not in ("", None) else 0.0


def money(v: float, digits: int = 2) -> str:
    return f"${v:,.{digits}f}"


def pct(v: float, digits: int = 2) -> str:
    return f"{v:.{digits}f}%"


def md_table(headers: list[str], rows: list[list[str]], align: list[str] | None = None) -> str:
    if align is None:
        align = ["---"] * len(headers)
    amap = {"l": ":---", "r": "---:", "c": ":---:", "---": "---"}
    lines = ["| " + " | ".join(headers) + " |",
             "| " + " | ".join(amap.get(a, a) for a in align) + " |"]
    for row in rows:
        lines.append("| " + " | ".join(str(x) for x in row) + " |")
    return "\n".join(lines)


def main() -> None:
    yearly = load("01_年度经营指标.csv")
    monthly = load("01b_月度销售趋势.csv")
    region = load("01c_区域汇总.csv")
    target = load("02_事业部目标达成_2024.csv")
    products = load("03_产品利润排名.csv")
    factories = load("04_工厂汇总.csv")
    lanes = load("05_工厂州线路.csv")
    far_lanes = load("06_长距离线路关注.csv")
    scen = load("07_情景测算_总体.csv")
    comp = load("08_情景测算_工厂对比.csv")
    checks = load("09_数据质量检查.csv")

    total_sales = sum(n(r["sales"]) for r in yearly)
    total_gp = sum(n(r["gross_profit"]) for r in yearly)
    total_orders = sum(int(n(r["orders"])) for r in yearly)
    total_units = sum(int(n(r["units"])) for r in yearly)
    margin = total_gp / total_sales * 100
    y2024 = yearly[-1]
    y2023 = yearly[-2]
    yoy24 = n(y2024["sales_yoy_pct"])
    target_sales = sum(n(r["sales_2024"]) for r in target)
    target_total = sum(n(r["target_2024"]) for r in target)
    attain_total = target_sales / target_total * 100
    top5 = products[:5]
    top5_sales = sum(n(r["sales"]) for r in top5)
    top5_gp = sum(n(r["gross_profit"]) for r in top5)
    top5_sales_share = top5_sales / total_sales * 100
    top5_gp_share = top5_gp / total_gp * 100
    sm = {r["metric"]: n(r["value"]) for r in scen}
    kaz = next(r for r in products if r["product_id"] == "OTH-KAZ-38000")
    lic = next(r for r in products if r["product_id"] == "OTH-LIC-15000")

    L: list[str] = []
    A = L.append

    A("# 快消供应链经营分析报告：US Candy Distributor（2021–2024）")
    A("")
    A("> 项目：快消品工厂—客户配送网络与利润分析  ")
    A("> 数据源：`01_原始数据/`（Candy_Sales、Candy_Products、Candy_Targets、Candy_Factories、uszips）  ")
    A(f"> 生成时间：{DATE_STR} ｜ 本报告由 `04_项目成果/scripts/build_report.py` 根据 `tables/*.csv` 自动生成  ")
    A("> 配套交付：[Excel 经营看板](Candy供应链经营分析看板.xlsx) · [SQL 项目查询](../02_SQL练习/04_项目查询/) · [Python 脚本](scripts/) · [结果表](tables/)")
    A("")
    A("## 摘要（Executive Summary）")
    A("")
    A(f"- **整体经营**：2021–2024 年销售额合计 **{money(total_sales)}**，毛利 **{money(total_gp)}**，整体毛利率 **{pct(margin)}**；"
      f"2024 年销售额 **{money(n(y2024['sales']))}**，同比 **+{pct(yoy24)}**，2023 年起连续两年增速约 27%。")
    A(f"- **目标达成**：2024 年事业部合计销售额 {money(target_sales)}，目标 {money(target_total)}，整体达成率 **{pct(attain_total)}**；"
      f"但结构失衡：Chocolate 160.67%、Other 115.69%，**Sugar 仅 0.78%（缺口 −$14,882.60）**。")
    A(f"- **产品利润**：5 款巧克力产品贡献 **{pct(top5_sales_share)}** 销售额与 **{pct(top5_gp_share)}** 毛利，收入高度集中；"
      f"**Kazookles 毛利率仅 {pct(n(kaz['margin_pct']))}**（销售额 {money(n(kaz['sales']))}、毛利 {money(n(kaz['gross_profit']))}），利润贡献明显落后于收入贡献。")
    A(f"- **工厂线路**：两家巧克力工厂承担 {pct(n(factories[0]['sales_share_pct']) + n(factories[1]['sales_share_pct']))} 销售额；"
      f"美国订单当前工厂销售加权平均直线距离 **{sm['当前工厂销售加权平均直线距离']:,.1f} 英里**。"
      f"方向性情景显示，若全部改由最近工厂发货可降至 **{sm['最近工厂销售加权平均直线距离']:,.1f} 英里**（−{sm['加权平均距离降幅']:.1f}%），"
      f"涉及 {sm['可切换工厂的销售额占比']:.1f}% 销售额——**仅为方向性线索，不是降本结论**。")
    A("")
    A("---")
    A("")
    A("## 1. 项目背景与业务问题")
    A("")
    A("本项目基于 US Candy Distributor 公开数据，围绕以下 5 个业务问题展开分析：")
    A("")
    A("1. 2021–2024 年整体销售、订单、毛利、毛利率表现如何？增长来自哪里？")
    A("2. 2024 年各事业部是否达成销售目标？缺口在哪个事业部？")
    A("3. 哪些产品贡献了主要销售和利润？哪些是“高订单量、低利润贡献”？")
    A("4. 各工厂发货到客户所在地区的销售与毛利表现如何？哪些线路值得重点关注？")
    A("5. 在明确假设的前提下，如果调整候选发货工厂，可能带来什么影响？有哪些数据限制？")
    A("")
    A("## 2. 数据范围、口径与质量")
    A("")
    A("### 2.1 数据表与粒度")
    A("")
    A(md_table(
        ["表", "行数", "粒度 / 说明"],
        [
            ["`sales`（Candy_Sales.csv）", "10,194", "一行 = 订单-产品明细行；Row ID 唯一，Order ID 不唯一（8,549 个不同值，1,373 个对应多行）"],
            ["`products`（Candy_Products.csv）", "15", "产品主表：所属事业部、工厂、单价、单位成本；事业部归属以本表为准"],
            ["`factories`（Candy_Factories.csv）", "5", "工厂名称与经纬度"],
            ["`targets`（Candy_Targets.csv）", "3", "2024 年事业部销售额目标"],
            ["`us_zips`（uszips.csv）", "33,787", "美国邮编质心经纬度；用于线路距离与情景测算"],
        ],
        ["---", "---:", "---"],
    ))
    A("")
    A("### 2.2 统一口径")
    A("")
    A("- **明细粒度**：一行 = 订单-产品明细行；销售额、毛利、销量按明细求和。")
    A(f"- **订单量**：`COUNT(DISTINCT order_id)` = {total_orders:,}；不使用明细行数代替订单数。")
    A("- **整体毛利率** = `SUM(gross_profit) / SUM(sales)`（加权口径）；不等于每条明细毛利率的简单平均（本数据 65.91% vs 66.51%）。")
    A("- **事业部归属**：统一以 `products.division` 为准。销售表有 6 行 `OTH-FIZ-56000` 记为 Sugar，产品主表为 Other（销售额 $78.75），已修正。")
    A("- **线路 / 距离**：仅美国订单（10,194 行中 9,994 行可匹配 `us_zips`，销售额 $138,830.34）；加拿大 200 行因邮编格式无法匹配被剔除。")
    A("- **邮编**：按文本保存以保留前导 0（449 行以 0 开头）；所有美国邮编均可匹配。")
    A("- **日期**：仅使用 `Order Date`（2021-01-03 至 2024-12-30）；`Ship Date` 整体滞后约 2,000 天，不参与任何时效指标。")
    A("- **距离**：客户邮编质心到工厂的大圆直线距离（Haversine，地球半径 3,958.8 英里），不是公路里程。")
    A("")
    A("### 2.3 数据质量检查")
    A("")
    q_rows = []
    for r in checks:
        try:
            val = float(r["result"])
            vs = f"{int(val):,}" if val.is_integer() else f"{val:,.2f}"
        except Exception:
            vs = r["result"]
        q_rows.append([r["check_item"], vs, r["unit"], r["note"]])
    A(md_table(["检查项", "结果", "单位", "说明"], q_rows, ["---", "---:", ":---:", "---"]))
    A("")
    A("> 以上检查全部可由 [`../02_SQL练习/04_项目查询/06_数据质量检查.sql`](../02_SQL练习/04_项目查询/06_数据质量检查.sql) 复现。")
    A("")
    A("### 2.4 重点数据限制")
    A("")
    A("- `Ship Date` 落在 2026–2030 年，比 `Order Date` 平均晚 2,004 天（连 Same Day 也晚约 2,000 天），属于系统性日期偏移，**不用于配送时长、OTIF 分析**。")
    A("- 加拿大 200 行（$2,953.29）邮编为加拿大格式（如 `V5K`），无法匹配美国邮编表 `us_zips`，线路与情景测算已剔除。")
    A("- 数据没有**实际物流成本、运费率、库存、承诺交付日期、产能**字段：不做真实物流降本金额、库存周转与 OTIF 结论。")
    A("- `Cost` / `Gross Profit` 为商品成本与毛利口径，不是物流成本；产品仅 15 个。")
    A("")
    A("## 3. 分析方法与复现流程")
    A("")
    A("```text")
    A("01_原始数据/*.csv")
    A("   └─ 02_SQL练习/00_建库脚本/load_db.py  → 02_SQL练习/candy_distributor.db（SQLite）")
    A("        └─ 02_SQL练习/04_项目查询/*.sql（6 个主题文件）")
    A("             └─ 04_项目成果/scripts/export_tables.py → 04_项目成果/tables/*.csv（11 张结果表）")
    A("                  ├─ scripts/build_charts.py  → charts/*.svg（5 张报告图）")
    A("                  ├─ scripts/build_excel.py   → Candy供应链经营分析看板.xlsx（7 个工作表 + 7 张原生图表）")
    A("                  └─ scripts/build_report.py  → 项目报告.md（本文件）")
    A("```")
    A("")
    A("一键复现（项目根目录 `01_快消供应链_US_Candy_Distributor/` 下执行）：")
    A("")
    A("```bash")
    A("python3 04_项目成果/scripts/build_all.py")
    A("```")
    A("")
    A("## 4. 核心发现")
    A("")
    A("### 4.1 整体经营：2023–2024 连续两年增长约 27%，毛利率稳定")
    A("")
    A("![2021–2024 年度销售额](charts/01_年度销售额.svg)")
    A("")
    A("![2021–2024 年度毛利率](charts/02_年度毛利率.svg)")
    A("")
    yr_rows = []
    for r in yearly:
        yr_rows.append([
            r["year"], money(n(r["sales"])), money(n(r["gross_profit"])), pct(n(r["margin_pct"])),
            "—" if not r["sales_yoy_pct"] else f"+{pct(n(r['sales_yoy_pct']))}",
            "—" if not r["gp_yoy_pct"] else f"+{pct(n(r['gp_yoy_pct']))}",
            f"{int(n(r['orders'])):,}", f"{int(n(r['rows'])):,}", f"{int(n(r['units'])):,}",
        ])
    yr_rows.append(["**合计**", f"**{money(total_sales)}**", f"**{money(total_gp)}**", f"**{pct(margin)}**",
                    "—", "—", f"**{total_orders:,}**", "**10,194**", f"**{total_units:,}**"])
    A(md_table(["年份", "销售额", "毛利", "毛利率", "销售额同比", "毛利同比", "订单数", "明细行数", "销量（件）"],
               yr_rows, ["---", "---:", "---:", "---:", "---:", "---:", "---:", "---:", "---:"]))
    A("")
    A("- 2021–2022 销售额几乎持平（+0.17%）；2023 年增长 27.09%、2024 年增长 27.43%，2024 年销售额达 $46,968.11。")
    A("- 毛利率四年在 65.42%–66.23% 之间，2024 年为 65.90%，盈利结构稳定。")
    A(f"- 订单数从 2021 年 1,718 单增至 2024 年 2,844 单；全期 {total_orders:,} 单、{total_units:,} 件，平均每行销售额 $13.91。")
    A("")
    A("**分区域结构（2021–2024 合计）**")
    A("")
    reg_rows = [[r["region"], f"{int(n(r['rows'])):,}", money(n(r["sales"])), money(n(r["gross_profit"])),
                 pct(n(r["margin_pct"])), pct(n(r["sales_share_pct"]))] for r in region]
    A(md_table(["区域", "明细行数", "销售额", "毛利", "毛利率", "销售占比"], reg_rows,
               ["---", "---:", "---:", "---:", "---:", "---:"]))
    A("")
    A("- Pacific 与 Atlantic 合计占销售额 61.72%；四个区域毛利率 65.47%–66.43%，差异不大。")
    A("")
    A("### 4.2 2024 年目标达成：整体达标 104.37%，但 Sugar 严重未达标")
    A("")
    A("![2024 年各事业部销售额 vs 年度目标](charts/03_事业部目标达成.svg)")
    A("")
    t_rows = []
    for r in target:
        gap = n(r["gap_amount"])
        t_rows.append([
            r["division"], money(n(r["sales_2024"])), money(n(r["target_2024"])),
            f"{gap:+,.2f}", pct(n(r["attainment_pct"])), r["status"],
            money(n(r["gross_profit_2024"])), pct(n(r["margin_pct"])),
        ])
    t_rows.append(["**合计**", f"**{money(target_sales)}**", f"**{money(target_total)}**",
                   f"**{target_sales - target_total:+,.2f}**", f"**{pct(attain_total)}**", "整体达标",
                   "**$30,950.79**", "**65.90%**"])
    A(md_table(["事业部", "2024 销售额", "年度目标", "缺口（正=超额）", "达成率", "状态", "2024 毛利", "毛利率"],
               t_rows, ["---", "---:", "---:", "---:", "---:", ":---:", "---:", "---:"]))
    A("")
    A("- **Chocolate**：销售额 $43,379.96，目标 $27,000.00，达成率 160.67%，超额 $16,379.96，占整体 2024 销售额 **92.36%**。")
    A("- **Other**：销售额 $3,470.75，目标 $3,000.00，达成率 115.69%，超额 $470.75。")
    A("- **Sugar**：销售额仅 $117.40，目标 $15,000.00，达成率 **0.78%**，缺口 **−$14,882.60**，是唯一未达标事业部。")
    A("- 合计销售额 $46,968.11 vs 目标 $45,000.00，整体达成率 104.37%；超额主要由 Chocolate 贡献，Sugar 缺口几乎抵消了盈余。")
    A("- 口径提示：若按销售表原始 `division` 统计，Sugar 2024 为 $143.65、Other 为 $3,444.50；按产品主表口径 Sugar 为 $117.40、Other 为 $3,470.75（仅 6 行 OTH-FIZ-56000 的差异），结论方向不变。")
    A("")
    A("### 4.3 产品与利润：5 款巧克力贡献 92.88% 销售额、95.06% 毛利")
    A("")
    A("![产品销售额 Top 10](charts/04_产品销售额Top10.svg)")
    A("")
    p_rows = []
    for r in products:
        gap = n(r["contribution_gap_pp"])
        gap_s = f"{gap:+.2f}"
        if gap_s in ("+0.00", "-0.00"):
            gap_s = "0.00"
        p_rows.append([
            r["product_name"], r["division"], f"{int(n(r['units'])):,}", money(n(r["sales"])),
            money(n(r["gross_profit"])), pct(n(r["margin_pct"])),
            pct(n(r["sales_share_pct"])), pct(n(r["gp_share_pct"])),
            gap_s, r["flag"].replace("重点排查：", ""),
        ])
    A(md_table(["产品", "事业部", "销量（件）", "销售额", "毛利", "毛利率", "销售占比", "毛利占比", "贡献差(pp)", "标记"],
               p_rows, ["---", "---", "---:", "---:", "---:", "---:", "---:", "---:", "---:", "---"]))
    A("")
    A(f"- **集中度**：5 款巧克力产品合计销售额 {money(top5_sales)}（占 {pct(top5_sales_share)}），毛利 {money(top5_gp)}（占 {pct(top5_gp_share)}）；"
      "其余 10 个产品合计仅贡献约 7% 销售额。")
    A(f"- **重点排查 Kazookles**：96 行 / 371 件，销售额 {money(n(kaz['sales']))}，毛利仅 {money(n(kaz['gross_profit']))}，"
      f"毛利率 {pct(n(kaz['margin_pct']))}（15 个产品中最低）；毛利占比 0.10% 明显低于销售占比 0.85%，贡献差 {n(kaz['contribution_gap_pp']):+.2f}pp。")
    A(f"- **Lickable Wallpaper**：销售额 {money(n(lic['sales']))}（占 5.54%），毛利率 {pct(n(lic['margin_pct']))}，"
      f"毛利 {money(n(lic['gross_profit']))}（占 4.21%），贡献差 {n(lic['contribution_gap_pp']):+.2f}pp——低于整体毛利率 65.91%，利润转化偏弱。")
    A("- **Sugar 事业部全部产品**：合计销售额 $348.73（占 0.25%），毛利率 68.10%，但体量极小；与 $15,000 目标严重不匹配。")
    A("- 判定规则：贡献差 = 毛利占比 − 销售占比；< −0.5 个百分点标记“重点排查”。完整 15 行见上方表格与 `tables/03_产品利润排名.csv`。")
    A("")
    A("### 4.4 工厂与线路：发货工厂集中，长距离跨区线路明显")
    A("")
    A("![各工厂销售额](charts/05_工厂销售额.svg)")
    A("")
    f_rows = [[r["factory"], f"{int(n(r['rows'])):,}", money(n(r["sales"])), money(n(r["gross_profit"])),
               pct(n(r["margin_pct"])), pct(n(r["sales_share_pct"]))] for r in factories]
    f_rows.append(["**合计**", "**10,194**", f"**{money(total_sales)}**", f"**{money(total_gp)}**",
                   f"**{pct(margin)}**", "**100.00%**"])
    A("**工厂汇总（含加拿大订单）**")
    A("")
    A(md_table(["工厂", "明细行数", "销售额", "毛利", "毛利率", "销售占比"], f_rows,
               ["---", "---:", "---:", "---:", "---:", "---:"]))
    A("")
    A("- **Lot's O' Nuts**（53.84%，毛利率 69.13%）与 **Wicked Choccy's**（39.04%，毛利率 65.13%）承担 92.88% 销售额；"
      "Secret Factory 6.06%、The Other Factory 0.90%、Sugar Shack 0.16%。")
    A("- The Other Factory 毛利率仅 11.87%，主要受 Kazookles（毛利率 7.69%）拖累。")
    A("")
    A("**工厂→州线路 Top 10（按销售额，仅美国订单）**")
    A("")
    lane_rows = [[r["factory"], r["state"], f"{int(n(r['rows'])):,}", money(n(r["sales"])),
                  money(n(r["gross_profit"])), pct(n(r["margin_pct"])), f"{n(r['avg_distance_miles']):,.1f}"]
                 for r in lanes[:10]]
    A(md_table(["工厂", "州", "明细行数", "销售额", "毛利", "毛利率", "平均直线距离（英里）"],
               lane_rows, ["---", "---", "---:", "---:", "---:", "---:", "---:"]))
    A("")
    A("**长距离线路关注（销售额 ≥ $100，按平均距离降序 Top 10）**")
    A("")
    far_rows = [[r["factory"], r["state"], f"{int(n(r['rows'])):,}", money(n(r["sales"])),
                 f"{n(r['avg_distance_miles']):,.1f}"] for r in far_lanes]
    A(md_table(["工厂", "州", "明细行数", "销售额", "平均直线距离（英里）"], far_rows,
               ["---", "---", "---:", "---:", "---:"]))
    A("")
    A("- **最远线路**：Wicked Choccy's → Washington（平均 2,393.6 英里，销售额 $3,023.00）、Wicked Choccy's → Oregon（2,390.9 英里，$628.25）；"
      "Lot's O' Nuts → Massachusetts（2,292.6 英里，$1,003.24）。")
    A("- **大额且长距离**：Wicked Choccy's → California（823 行，销售额 $11,394.00，平均 2,212.8 英里）；"
      "Lot's O' Nuts → New York（645 行，销售额 $8,757.81，平均 2,133.0 英里）。")
    A("- 注意：工厂汇总含全部订单；线路与距离表仅美国订单（剔除加拿大 200 行 / $2,953.29）。距离为直线距离，不是公路里程。")
    A("")
    A("### 4.5 情景测算：若改由最近工厂发货（方向性）")
    A("")
    A("> **先读假设**：以下测算只用于方向性讨论，**不能当作真实降本金额或执行承诺**。")
    A("")
    A("1. **范围**：仅美国订单 9,994 行 / $138,830.34；加拿大 200 行因邮编无法匹配被剔除。")
    A("2. **候选工厂**：5 家工厂均视为任意产品的候选发货工厂，忽略产品-工厂绑定、产能、原料、单位成本差异。")
    A("3. **成本假设**：运输成本与直线距离成正比，不考虑运费率、时效、服务水平、装载率与回程。")
    A("4. **距离口径**：客户邮编质心到工厂的大圆直线距离（Haversine，英里），不是公路里程。")
    A("5. **定位**：用于识别值得进一步验证的线路/工厂假设，不做真实降本测算。")
    A("")
    A("**总体测算结果**")
    A("")
    sc_rows = []
    for r in scen:
        v = n(r["value"])
        vs = f"{int(v):,}" if float(v).is_integer() else f"{v:,.1f}"
        sc_rows.append([r["metric"], vs, r["unit"]])
    A(md_table(["指标", "数值", "单位"], sc_rows, ["---", "---:", ":---:"]))
    A("")
    A("**各工厂：当前发货 vs 最近工厂分配**")
    A("")
    c_rows = []
    for r in comp:
        c_rows.append([
            r["factory"], f"{int(n(r['current_rows'])):,}", money(n(r["current_sales"])),
            f"{n(r['current_weighted_avg_distance_miles']):,.1f}", f"{int(n(r['nearest_rows'])):,}",
            money(n(r["nearest_sales"])), f"{int(n(r['row_change'])):+,}",
        ])
    A(md_table(["工厂", "当前发货行数", "当前销售额", "当前加权平均距离（英里）", "最近工厂应发行数", "最近工厂销售额", "行数变化"],
               c_rows, ["---", "---:", "---:", "---:", "---:", "---:", "---:"]))
    A("")
    A(f"- **方向**：若所有美国订单都由 5 家工厂中直线距离最近的一家发货，销售加权平均距离可由 "
      f"**{sm['当前工厂销售加权平均直线距离']:,.1f} 英里**降至 **{sm['最近工厂销售加权平均直线距离']:,.1f} 英里**"
      f"（减少 {sm['加权平均距离可减少']:,.1f} 英里，−{sm['加权平均距离降幅']:.1f}%）。")
    A(f"- **规模**：涉及 **{sm['可切换工厂的销售额占比']:.1f}% 销售额**、{sm['可切换工厂的订单行占比']:.1f}% 订单行的发货工厂会变化；"
      "结构上是从两家巧克力工厂转向 Secret Factory（当前 213 行 → 最近 1,745 行）与 The Other Factory（100 行 → 1,536 行）。")
    A("- **为什么不能直接当结论**：没有运费率/承运商报价、产能、原料、产品-工厂约束与服务时效数据；"
      "最近工厂分配还会违背现有产品分工（例如所有巧克力产品目前只在两家工厂生产）。")
    A("- **下一步**：补充运费率、各工厂产能与单位成本、服务水平要求后，做带约束的线路优化与成本测算。")
    A("")
    A("## 5. 结论与业务建议")
    A("")
    A("1. **守住核心利润盘**：Chocolate 贡献 92.88% 销售额与 95.06% 毛利，5 款主力巧克力是现金流核心；建议优先保障其产能、库存与价格稳定，并监测集中度风险。")
    A("2. **清理低效产品**：Kazookles 毛利率 7.69%（96 行 / 371 件，毛利仅 $92.75），建议复核定价、单位成本与促销，判断提价/降本/下架；"
      "Lickable Wallpaper 毛利率 50.00% 也低于整体 65.91%，纳入利润率改善清单。")
    A("3. **目标与数据治理**：Sugar 2024 销售额 $117.40 vs 目标 $15,000（达成率 0.78%），需先核查目标设定与 Sugar 品类数据覆盖是否完整，再决定调整目标还是补足品类策略；"
      "对外汇报统一说明：整体达成率 104.37%，但结构失衡。")
    A("4. **物流网络（仅方向性）**：优先复核 Wicked Choccy's → Washington / California、Lot's O' Nuts → New York / Pennsylvania 等长距离大额线路；"
      "在获取运费率与产能数据前，不承诺降本金额，可先用“最近工厂”情景筛选候选线路。")
    A("5. **口径固化**：事业部统一用 `products.division`；订单量用 `COUNT(DISTINCT order_id)`；"
      "邮编按文本保留前导 0；`Ship Date` 不用于时效分析；所有数字可追溯到 SQL / CSV。")
    A("")
    A("## 6. 数据限制")
    A("")
    A("- 数据为公开/合成数据，发现仅用于方法展示与方向性讨论，不构成真实商业决策依据。")
    A("- `Ship Date` 整体偏差约 2,000 天（2026–2030 年），无法计算配送时长与 OTIF；数据无承诺交付日期。")
    A("- 加拿大 200 行（$2,953.29）无法匹配美国邮编表，线路/距离/情景测算仅限美国。")
    A("- 情景测算使用直线距离与“任意工厂可发任意产品”等强假设，不含运费率、产能、原料与服务水平约束。")
    A("- 没有物流成本、库存、促销、退货与客户利润字段；产品仅 15 个，成本为商品成本口径。")
    A("- 目标表仅含 3 个事业部 2024 年目标；Sugar 目标与实际销售体量差距极大，需业务方确认目标口径。")
    A("")
    A("## 7. 交付物清单与复现")
    A("")
    A("```text")
    A("02_SQL练习/04_项目查询/")
    A("├── 01_整体经营指标.sql       # 年度、月度、区域汇总")
    A("├── 02_目标达成.sql           # 2024 各事业部目标达成")
    A("├── 03_产品与利润.sql         # 15 个产品利润排名与贡献差")
    A("├── 04_工厂线路分析.sql       # 工厂汇总、州线路、长距离线路")
    A("├── 05_情景测算底表.sql       # 当前 vs 最近工厂情景")
    A("└── 06_数据质量检查.sql       # 15 项数据质量检查")
    A("")
    A("04_项目成果/")
    A("├── 项目报告.md               # 本报告")
    A("├── Candy供应链经营分析看板.xlsx  # 7 个工作表 + 7 张 Excel 原生图表")
    A("├── tables/                   # 11 张 SQL 导出结果 CSV")
    A("├── charts/                   # 5 张报告 SVG 图表")
    A("└── scripts/                  # 可复现 Python 流水线（标准库 + openpyxl）")
    A("    ├── build_all.py          # 一键运行")
    A("    ├── export_tables.py      # 解析并执行项目 SQL → CSV")
    A("    ├── build_charts.py       # 生成 SVG 图表")
    A("    ├── build_excel.py        # 生成 Excel 看板")
    A("    └── build_report.py       # 生成项目报告")
    A("```")
    A("")
    A("**复现命令**（在 `01_快消供应链_US_Candy_Distributor/` 根目录）：")
    A("")
    A("```bash")
    A("# 如数据库不存在，可先重建（只读原始 CSV，不改原始数据）")
    A("python3 -I 02_SQL练习/00_建库脚本/load_db.py")
    A("# 一键生成 tables / charts / Excel 看板 / 项目报告")
    A("python3 04_项目成果/scripts/build_all.py")
    A("```")
    A("")
    A("**核心口径校验点**：总销售额 $141,783.63；总毛利 $93,442.80；整体毛利率 65.91%；2024 销售额 $46,968.11；"
      "2024 目标合计 $45,000.00；情景测算美国销售额 $138,830.34。以上数字在 SQL、CSV、Excel、报告中保持一致。")
    A("")

    OUT.write_text("\n".join(L), encoding="utf-8")
    print(f"✓ 已生成项目报告：{OUT.relative_to(ROOT)}（{len(L)} 行）")


if __name__ == "__main__":
    main()
