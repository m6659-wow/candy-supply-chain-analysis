#!/usr/bin/env python3
"""
verify_outputs.py —— 交付物自检：
1) 重新从数据库核对关键数字；
2) 核对 tables/ 各表之间的加总与勾稽关系；
3) 核对 Excel 看板结构、图表数量与关键数值；
4) 核对图表、报告文件是否存在且包含核心结论。
任何一项失败都会抛出 AssertionError（非零退出码）。
"""
from __future__ import annotations

import csv
import sqlite3
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[2]
TABLES = ROOT / "04_项目成果" / "tables"
EXCEL = ROOT / "04_项目成果" / "Candy供应链经营分析看板.xlsx"
REPORT = ROOT / "04_项目成果" / "项目报告.md"
CHARTS = ROOT / "04_项目成果" / "charts"
DB = ROOT / "02_SQL练习" / "candy_distributor.db"


def load(name):
    with (TABLES / name).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def close(a, b, tol=0.011):
    return abs(float(a) - float(b)) <= tol


def main() -> None:
    checks: list[str] = []

    def ok(cond, msg):
        if not cond:
            raise AssertionError("FAILED: " + msg)
        checks.append(msg)

    # ---------- 1. 数据库直查 ----------
    con = sqlite3.connect(DB)
    row = con.execute(
        "SELECT COUNT(*), ROUND(SUM(sales),2), ROUND(SUM(gross_profit),2), SUM(units), COUNT(DISTINCT order_id) FROM sales"
    ).fetchone()
    ok(row[0] == 10194, "DB 销售明细行数 = 10,194")
    ok(close(row[1], 141783.63), "DB 总销售额 = 141,783.63")
    ok(close(row[2], 93442.80), "DB 总毛利 = 93,442.80")
    ok(row[3] == 38654, "DB 总销量 = 38,654")
    ok(row[4] == 8549, "DB 不同 Order ID 数 = 8,549")
    ok(close(row[1] - row[2] - con.execute("SELECT SUM(cost) FROM sales").fetchone()[0], 0, 0.02),
       "DB 销售额 = 毛利 + 成本（差额为 0）")

    # ---------- 2. tables 交叉核对 ----------
    yearly = load("01_年度经营指标.csv")
    target = load("02_事业部目标达成_2024.csv")
    products = load("03_产品利润排名.csv")
    factories = load("04_工厂汇总.csv")
    lanes = load("05_工厂州线路.csv")
    far_lanes = load("06_长距离线路关注.csv")
    scen = load("07_情景测算_总体.csv")
    comp = load("08_情景测算_工厂对比.csv")
    checks_t = load("09_数据质量检查.csv")
    region = load("01c_区域汇总.csv")

    total_sales = sum(float(r["sales"]) for r in yearly)
    total_gp = sum(float(r["gross_profit"]) for r in yearly)
    ok(close(total_sales, 141783.63), "年度表销售额合计 = 141,783.63")
    ok(close(total_gp, 93442.80), "年度表毛利合计 = 93,442.80")
    ok(close(total_gp / total_sales * 100, 65.91, 0.01), "整体毛利率 = 65.91%")
    ok(close(yearly[-1]["sales"], 46968.11) and close(yearly[-1]["sales_yoy_pct"], 27.43),
       "2024 销售额 46,968.11 且同比 +27.43%")
    ok(close(sum(float(r["sales"]) for r in region), total_sales), "区域表销售额合计 = 年度表合计")
    ok(close(sum(float(r["sales"]) for r in products), total_sales), "产品表销售额合计 = 总销售额")
    ok(close(sum(float(r["gross_profit"]) for r in products), total_gp), "产品表毛利合计 = 总毛利")
    ok(close(sum(float(r["sales"]) for r in factories), total_sales), "工厂表销售额合计 = 总销售额")
    ok(close(sum(float(r["sales_2024"]) for r in target), 46968.11), "2024 各事业部销售额合计 = 46,968.11")
    ok(close(sum(float(r["target_2024"]) for r in target), 45000.00), "目标合计 = 45,000.00")
    ok(close(sum(float(r["sales_2024"]) for r in target) / 45000 * 100, 104.37, 0.01),
       "2024 整体达成率 = 104.37%")
    tmap = {r["division"]: r for r in target}
    ok(close(tmap["Chocolate"]["attainment_pct"], 160.67) and tmap["Chocolate"]["status"] == "达标",
       "Chocolate 达成率 160.67% 达标")
    ok(close(tmap["Other"]["attainment_pct"], 115.69) and tmap["Other"]["status"] == "达标",
       "Other 达成率 115.69% 达标")
    ok(close(tmap["Sugar"]["attainment_pct"], 0.78) and tmap["Sugar"]["status"] == "未达标"
       and close(tmap["Sugar"]["gap_amount"], -14882.60), "Sugar 达成率 0.78% 未达标、缺口 -14,882.60")

    top5_sales = sum(float(r["sales"]) for r in products[:5])
    top5_gp = sum(float(r["gross_profit"]) for r in products[:5])
    ok(close(top5_sales / total_sales * 100, 92.88, 0.01), "Top5 产品销售额占比 = 92.88%")
    ok(close(top5_gp / total_gp * 100, 95.06, 0.01), "Top5 产品毛利占比 = 95.06%")
    p_kaz = next(r for r in products if r["product_id"] == "OTH-KAZ-38000")
    ok(close(p_kaz["margin_pct"], 7.69) and p_kaz["flag"].startswith("重点排查"),
       "Kazookles 毛利率 7.69% 且被标记重点排查")
    p_lic = next(r for r in products if r["product_id"] == "OTH-LIC-15000")
    ok(close(p_lic["margin_pct"], 50.00) and p_lic["flag"].startswith("重点排查"),
       "Lickable Wallpaper 毛利率 50.00% 且被标记重点排查")

    sm = {r["metric"]: float(r["value"]) for r in scen}
    ok(sm["美国订单行数"] == 9994 and close(sm["美国销售额"], 138830.34),
       "美国订单 9,994 行 / 138,830.34 美元")
    ok(close(sm["当前工厂销售加权平均直线距离"], 1235.6)
       and close(sm["最近工厂销售加权平均直线距离"], 499.1)
       and close(sm["加权平均距离降幅"], 59.6), "情景距离 1235.6 → 499.1（-59.6%）")
    ok(close(sm["可切换工厂的销售额占比"], 68.5) and close(sm["可切换工厂的订单行占比"], 67.9),
       "可切换占比 销售额 68.5% / 订单行 67.9%")
    ok(sum(int(float(r["current_rows"])) for r in comp) == 9994
       and sum(int(float(r["nearest_rows"])) for r in comp) == 9994,
       "情景工厂表当前/最近行数合计均为 9,994")
    ok(close(sum(float(r["current_sales"]) for r in comp), 138830.34), "情景工厂表当前销售额合计 = 138,830.34")
    ok(sum(int(float(r["row_change"])) for r in comp) == 0, "情景工厂表行数变化合计 = 0")
    ok(close(sm["因邮编未匹配被剔除的加拿大订单行数"], 200)
       and close(sm["因邮编未匹配被剔除的加拿大销售额"], 2953.29),
       "剔除加拿大 200 行 / 2,953.29 美元")
    ok(len(lanes) == 20 and len(far_lanes) == 10, "线路表 Top20 + 长距离 Top10 行数正确")
    ok(close(lanes[0]["sales"], 15044.90), "线路 Top1 销售额 15,044.90")
    ok(far_lanes[0]["factory"] == "Wicked Choccy's" and far_lanes[0]["state"] == "Washington"
       and close(far_lanes[0]["avg_distance_miles"], 2393.6), "最远线路为 Wicked Choccy's→Washington 2,393.6 英里")

    q = {r["check_item"]: r["result"] for r in checks_t}
    ok(len(checks_t) == 15, "数据质量检查 15 项")
    ok(q["销售明细行数"] == "10194" and q["不同 Order ID 数"] == "8549"
       and q["对应多行明细的 Order ID 数"] == "1373" and q["销售表与产品表事业部不一致行数"] == "6"
       and q["加拿大订单行数"] == "200" and q["Postal Code 以 0 开头的行数"] == "449"
       and q["销售额 ≠ 毛利 + 成本 的行数"] == "0" and q["关键数值字段空值行数"] == "0"
       and q["Ship Date 最小滞后天数"] == "2000" and q["Ship Date 最大滞后天数"] == "2011"
       and close(q["Ship Date 平均滞后天数"], 2004.0),
       "数据质量检查关键值全部正确")
    con.close()

    # ---------- 3. Excel 看板 ----------
    ok(EXCEL.exists(), "Excel 看板文件存在")
    wb = load_workbook(EXCEL)
    ok(wb.sheetnames == ["说明", "经营总览", "目标达成", "产品利润", "工厂线路", "情景测算", "数据质量与口径"],
       "Excel 工作表名称/顺序正确")
    chart_counts = {ws.title: len(ws._charts) for ws in wb.worksheets}
    ok(chart_counts == {"说明": 0, "经营总览": 3, "目标达成": 1, "产品利润": 1,
                        "工厂线路": 1, "情景测算": 1, "数据质量与口径": 0},
       "Excel 原生图表数量正确（共 7 张）")
    ok(close(wb["目标达成"]["C6"].value, 43379.96) and close(wb["目标达成"]["F8"].value, 0.0078, 1e-6),
       "Excel 目标达成表数值与 CSV 一致")
    ok(close(wb["经营总览"]["C28"].value, 28953.55) and close(wb["经营总览"]["C31"].value, 46968.11),
       "Excel 经营总览年度表数值一致")
    ok(close(wb["产品利润"]["H6"].value, 28485.0)
       and close(wb["产品利润"]["K12"].value, 0.0085, 1e-5)
       and close(wb["产品利润"]["M12"].value, -0.0075, 1e-5)
       and wb["产品利润"]["N12"].value.startswith("重点排查"),
       "Excel 产品利润表数值一致（Kazookles 标记与贡献差正确）")
    ok(close(wb["情景测算"]["C18"].value, 59.6) and close(wb["情景测算"]["C19"].value, 68.5)
       and close(wb["情景测算"]["C15"].value, 1235.6) and close(wb["情景测算"]["C16"].value, 499.1),
       "Excel 情景测算总体表数值一致")

    # ---------- 4. 图表与报告 ----------
    svgs = sorted(CHARTS.glob("*.svg"))
    ok(len(svgs) == 5, "SVG 图表 5 张齐全")
    ok(REPORT.exists(), "项目报告存在")
    rep = REPORT.read_text(encoding="utf-8")
    for kw in ["141,783.63", "93,442.80", "65.91%", "46,968.11", "104.37%", "92.88%", "95.06%",
               "Kazookles", "1,235.6", "499.1", "59.6%", "9,994", "138,830.34"]:
        ok(kw in rep, f"项目报告包含关键数字/词：{kw}")

    print(f"✓ 全部自检通过（{len(checks)} 项）")


if __name__ == "__main__":
    main()
