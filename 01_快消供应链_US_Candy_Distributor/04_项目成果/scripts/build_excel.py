#!/usr/bin/env python3
"""
build_excel.py —— 读取 tables/*.csv，生成 04_项目成果/Candy供应链经营分析看板.xlsx

结构：
  说明 / 经营总览 / 目标达成 / 产品利润 / 工厂线路 / 情景测算 / 数据质量与口径

设计约定：
- 数值来自 SQL 导出的 CSV，本脚本只负责排版与原生 Excel 图表，不重新计算口径。
- 图表遵循 dataviz 规范：不使用双 Y 轴；单系列统一蓝色；实际 vs 目标用蓝/橙并直接标注；
  每张图旁边/下方都有同一数据源的表格视图。
- 依赖：openpyxl（macOS 系统自带 python3 已安装 3.1.5）。
"""
from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[2]
TABLES = ROOT / "04_项目成果" / "tables"
OUT = ROOT / "04_项目成果" / "Candy供应链经营分析看板.xlsx"

# 色板（dataviz 参考调色板验证通过：蓝 / 橙 / 青绿 三色 adjacent 全部 PASS）
INK = "191919"
INK2 = "666666"
BLUE = "257DE0"
ORANGE = "F47230"
AQUA = "00B894"
HEADER_BG = "0F4A96"
GRID = "E7E7E7"
BORDER_C = "D0D7E5"
CARD_BG = "EAF3FD"
WARN_BG = "FDEBE1"
GOOD_BG = "E2F4E5"
GOOD_TX = "006C10"
BAD_BG = "FBE3E3"
BAD_TX = "B42318"
FONT_NAME = "微软雅黑"

thin = Side(style="thin", color=BORDER_C)
border = Border(left=thin, right=thin, top=thin, bottom=thin)
F_TITLE = Font(name=FONT_NAME, size=18, bold=True, color=HEADER_BG)
F_SUB = Font(name=FONT_NAME, size=10, color=INK2)
F_BODY = Font(name=FONT_NAME, size=10.5, color=INK)
F_BOLD = Font(name=FONT_NAME, size=10.5, bold=True, color=INK)
F_HEAD = Font(name=FONT_NAME, size=10.5, bold=True, color="FFFFFF")
F_SECTION = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
F_NOTE = Font(name=FONT_NAME, size=9.5, color=INK2)
FILL_HEAD = PatternFill("solid", fgColor=HEADER_BG)
FILL_SECTION = PatternFill("solid", fgColor=HEADER_BG)
FILL_BAND = PatternFill("solid", fgColor="F4F8FD")
FILL_CARD = PatternFill("solid", fgColor=CARD_BG)

MONEY = '"$"#,##0.00'
MONEY0 = '"$"#,##0'
INT = '#,##0'
PCT = '0.00%'
NUM1 = '#,##0.0'


def load(name: str) -> list[dict]:
    with (TABLES / name).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def n(v) -> float:
    return float(v) if v not in ("", None) else 0.0


def pct(v) -> float:
    """CSV 里是 65.91（百分数数值），Excel 百分比单元格需要 0.6591。"""
    return n(v) / 100.0


def title(ws, text: str, sub: str, last_col: str) -> None:
    ws.merge_cells(f"B1:{last_col}1")
    c = ws["B1"]; c.value = text; c.font = F_TITLE
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 32
    ws.merge_cells(f"B2:{last_col}2")
    c = ws["B2"]; c.value = sub; c.font = F_SUB
    c.alignment = Alignment(vertical="center", wrap_text=False)
    ws.row_dimensions[2].height = 20


def section(ws, row: int, text: str, last_col: str = "M") -> None:
    ws.merge_cells(f"B{row}:{last_col}{row}")
    c = ws[f"B{row}"]; c.value = text; c.font = F_SECTION; c.fill = FILL_SECTION
    c.alignment = Alignment(vertical="center", indent=1)
    for col in range(2, ws[f"{last_col}1"].column + 1):
        ws.cell(row=row, column=col).fill = FILL_SECTION
    ws.row_dimensions[row].height = 24


def header(ws, row: int, headers: list[str], start_col: int = 2) -> None:
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = F_HEAD; c.fill = FILL_HEAD; c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 24


def cell(ws, row: int, col: int, value, fmt: str | None = None, bold: bool = False,
         align: str = "left", fill: PatternFill | None = None,
         color: str | None = None, wrap: bool = False):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name=FONT_NAME, size=10.5, bold=bold, color=color or INK)
    c.border = border
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


def note_block(ws, row: int, lines: list[str], last_col: str = "M", heading: str = "关键发现") -> int:
    ws.merge_cells(f"B{row}:{last_col}{row}")
    c = ws[f"B{row}"]; c.value = heading
    c.font = Font(name=FONT_NAME, size=11, bold=True, color=HEADER_BG)
    c.fill = FILL_CARD
    c.alignment = Alignment(vertical="center", indent=1)
    for col in range(2, ws[f"{last_col}1"].column + 1):
        ws.cell(row=row, column=col).fill = FILL_CARD
    ws.row_dimensions[row].height = 22
    r = row + 1
    for line in lines:
        ws.merge_cells(f"B{r}:{last_col}{r}")
        cc = ws[f"B{r}"]; cc.value = line
        cc.font = F_BODY
        cc.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[r].height = 21
        r += 1
    return r


# ---------------- 图表辅助 ----------------
def style_axes(chart, y_numfmt: str | None = None) -> None:
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    if y_numfmt:
        chart.y_axis.numFmt = y_numfmt
        chart.x_axis.numFmt = "General"
    chart.y_axis.majorGridlines = ChartLines(
        spPr=GraphicalProperties(ln=LineProperties(solidFill=GRID, w=9525))
    )


def bar_chart(ws, title_text: str, cats_ref: Reference, data_ref: Reference,
              color: str = BLUE, anchor: str = "B10",
              width: float = 16, height: float = 8.2,
              y_title: str | None = None, num_fmt: str = MONEY0,
              horizontal: bool = False, legend: bool = False,
              labels: bool = True, gap: int = 60) -> BarChart:
    ch = BarChart()
    ch.type = "bar" if horizontal else "col"
    ch.grouping = "clustered"
    ch.gapWidth = gap
    ch.title = title_text
    ch.add_data(data_ref, titles_from_data=True)
    ch.set_categories(cats_ref)
    ch.legend = None
    if labels:
        ch.dataLabels = DataLabelList()
        ch.dataLabels.showVal = True
        ch.dataLabels.numFmt = num_fmt
    src = ch.series[0]
    src.graphicalProperties = GraphicalProperties(solidFill=color)
    style_axes(ch, num_fmt)
    if y_title:
        ch.y_axis.title = y_title
    if horizontal:
        ch.x_axis.scaling.orientation = "maxMin"   # 类别轴（bar 图显示为纵向）反转：第一行显示在最上方
        ch.x_axis.majorGridlines = None
        ch.y_axis.majorGridlines = ChartLines(
            spPr=GraphicalProperties(ln=LineProperties(solidFill=GRID, w=9525))
        )
    ch.width = width
    ch.height = height
    ws.add_chart(ch, anchor)
    return ch


def line_chart(ws, title_text: str, cats_ref: Reference, data_ref: Reference,
               anchor: str = "B10", width: float = 16, height: float = 8.2,
               num_fmt: str = '0.00%', y_title: str | None = None) -> LineChart:
    ch = LineChart()
    ch.title = title_text
    ch.add_data(data_ref, titles_from_data=True)
    ch.set_categories(cats_ref)
    ch.legend = None
    src = ch.series[0]
    src.graphicalProperties = GraphicalProperties(
        ln=LineProperties(solidFill=BLUE, w=28575)
    )
    src.marker = Marker(symbol="circle", size=7)
    src.marker.graphicalProperties = GraphicalProperties(
        solidFill=BLUE, ln=LineProperties(solidFill="FFFFFF", w=12700)
    )
    ch.dataLabels = DataLabelList()
    ch.dataLabels.showVal = True
    ch.dataLabels.numFmt = num_fmt
    style_axes(ch, num_fmt)
    if y_title:
        ch.y_axis.title = y_title
    ch.width = width
    ch.height = height
    ws.add_chart(ch, anchor)
    return ch


def grouped_bar(ws, title_text: str, cats_ref: Reference, data_ref: Reference,
                colors: tuple[str, str], anchor: str, width: float = 16, height: float = 8.6,
                num_fmt: str = MONEY0, gap: int = 80) -> BarChart:
    ch = BarChart()
    ch.type = "col"
    ch.grouping = "clustered"
    ch.gapWidth = gap
    ch.overlap = -8  # 组内两根柱留出 2px 级空隙
    ch.title = title_text
    ch.add_data(data_ref, titles_from_data=True)
    ch.set_categories(cats_ref)
    ch.dataLabels = DataLabelList()
    ch.dataLabels.showVal = True
    ch.dataLabels.numFmt = num_fmt
    for s, col in zip(ch.series, colors):
        s.graphicalProperties = GraphicalProperties(solidFill=col)
    style_axes(ch, num_fmt)
    ch.legend.position = "b"
    ch.width = width
    ch.height = height
    ws.add_chart(ch, anchor)
    return ch


# ---------------- 各工作表 ----------------
def build_cover(wb: Workbook, kpi: dict) -> None:
    ws = wb.active
    ws.title = "说明"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 120

    ws["B2"] = "Candy 快消供应链经营分析看板"
    ws["B2"].font = Font(name=FONT_NAME, size=24, bold=True, color=HEADER_BG)
    ws.row_dimensions[2].height = 40
    ws["B3"] = "US Candy Distributor · 2021–2024 销售 / 毛利 / 目标达成 / 产品利润 / 工厂线路 / 情景测算"
    ws["B3"].font = Font(name=FONT_NAME, size=13, color=INK)
    ws.row_dimensions[3].height = 24
    ws["B4"] = "数据源：Candy_Sales.csv（10,194 行）、Candy_Products.csv、Candy_Targets.csv、Candy_Factories.csv、uszips.csv  ｜  自动生成：04_项目成果/scripts/build_all.py"
    ws["B4"].font = F_SUB
    ws.row_dimensions[4].height = 20

    def cover_h(row, text):
        c = ws.cell(row=row, column=2, value=text)
        c.font = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
        c.fill = FILL_SECTION
        c.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[row].height = 24

    def cover_p(row, text, bold=False):
        c = ws.cell(row=row, column=2, value=text)
        c.font = Font(name=FONT_NAME, size=10.5, bold=bold, color=INK)
        c.alignment = Alignment(vertical="center", indent=1, wrap_text=False)
        ws.row_dimensions[row].height = 20

    cover_h(6, "一页看懂（核心结论）")
    findings = [
        f"1. 整体：2021–2024 年销售额合计 ${kpi['total_sales']:,.2f}，毛利 ${kpi['total_gp']:,.2f}，整体毛利率 {kpi['margin']:.2%}；"
        f"2024 年销售额 ${kpi['sales_2024']:,.2f}，同比增长 {kpi['yoy_2024']:.2%}。",
        f"2. 目标：2024 年整体达成率 {kpi['attain_2024']:.2%}（${kpi['sales_2024']:,.2f} / ${kpi['target_total']:,.2f}），但结构失衡——"
        f"Chocolate 160.67%、Other 115.69%，Sugar 仅 0.78%（缺口 −$14,882.60）。",
        f"3. 产品：5 款巧克力产品贡献 {kpi['top5_sales_share']:.2%} 销售额与 {kpi['top5_gp_share']:.2%} 毛利；"
        f"Kazookles 毛利率仅 7.69%，利润贡献明显落后于收入贡献。",
        f"4. 线路：美国订单当前工厂销售加权平均直线距离 {kpi['avg_dist_current']:,.1f} 英里；若全部改由最近工厂发货为 "
        f"{kpi['avg_dist_nearest']:,.1f} 英里（−{kpi['dist_reduction_pct']:.1f}%），涉及 {kpi['switch_sales_share']:.1f}% 销售额——"
        f"仅为方向性情景，不是降本结论。",
    ]
    r = 7
    for f in findings:
        c = ws.cell(row=r, column=2, value=f)
        c.font = F_BODY
        c.alignment = Alignment(vertical="center", indent=1, wrap_text=False)
        ws.row_dimensions[r].height = 21
        r += 1

    cover_h(12, "工作表导航")
    nav = [
        ("经营总览", "整体 KPI、年度销售额/毛利率趋势、月度趋势与年度明细"),
        ("目标达成", "2024 年各事业部销售额 vs 目标：达成率、缺口与状态"),
        ("产品利润", "15 个产品销售额、毛利、毛利率、贡献占比与重点排查标记"),
        ("工厂线路", "工厂汇总、工厂→州 Top 线路与长距离线路关注"),
        ("情景测算", "当前工厂 vs 最近候选工厂的方向性测算、假设与限制"),
        ("数据质量与口径", "数据质量检查、指标口径定义与数据限制"),
    ]
    r = 13
    for name, desc in nav:
        ws.cell(row=r, column=2, value=f"· {name}：{desc}").font = F_BODY
        ws.cell(row=r, column=2).alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[r].height = 20
        r += 1

    cover_h(20, "复现方式")
    cover_p(21, "终端运行：python3 04_项目成果/scripts/build_all.py")
    cover_p(22, "流程：SQL 查询（02_SQL练习/04_项目查询）→ CSV（04_项目成果/tables）→ Excel 看板 + SVG 图表 + 项目报告")
    cover_p(23, "说明：本工作簿为完整参考成果，自动生成、可重复运行；学习记录与练习文件在 00_学习管理/ 与 03_Excel分析/。")


def build_overview(wb: Workbook, yearly: list[dict], monthly: list[dict], kpi: dict) -> None:
    ws = wb.create_sheet("经营总览")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for col in "BCDEFGHIJKLM":
        ws.column_dimensions[col].width = 13
    title(ws, "经营总览｜2021–2024 整体表现", "口径：销售额/毛利为明细求和；毛利率 = 总毛利 ÷ 总销售额（加权口径）；日期仅使用 Order Date", "M")

    cards = [
        ("总销售额", f"${kpi['total_sales']:,.2f}", "2021–2024 · 10,194 条明细"),
        ("整体毛利率", f"{kpi['margin']:.2%}", f"总毛利 ${kpi['total_gp']:,.2f} · 加权口径"),
        ("2024 年销售额", f"${kpi['sales_2024']:,.2f}", f"同比 +{kpi['yoy_2024']:.2%}"),
        ("2024 年目标达成率", f"{kpi['attain_2024']:.2%}", f"实际 ${kpi['sales_2024']:,.2f} / 目标 ${kpi['target_total']:,.2f}"),
    ]
    spans = [("B", "D"), ("E", "G"), ("H", "J"), ("K", "M")]
    for (lab, val, note), (c1, c2) in zip(cards, spans):
        ws.merge_cells(f"{c1}4:{c2}4")
        a = ws[f"{c1}4"]; a.value = lab; a.font = Font(name=FONT_NAME, size=10, color=INK2)
        a.alignment = Alignment(horizontal="left", vertical="bottom", indent=1)
        ws.merge_cells(f"{c1}5:{c2}5")
        b = ws[f"{c1}5"]; b.value = val; b.font = Font(name=FONT_NAME, size=20, bold=True, color=INK)
        b.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.merge_cells(f"{c1}6:{c2}6")
        c = ws[f"{c1}6"]; c.value = note; c.font = Font(name=FONT_NAME, size=9, color=INK2)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for row in (4, 5, 6):
            for col in range(ws[f"{c1}4"].column, ws[f"{c2}4"].column + 1):
                ws.cell(row=row, column=col).fill = FILL_CARD
                ws.cell(row=row, column=col).border = Border(
                    left=Side(style="thin", color="FFFFFF"), right=Side(style="thin", color="FFFFFF"),
                    top=Side(style="thin", color="FFFFFF"), bottom=Side(style="thin", color="FFFFFF"))
    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 30
    ws.row_dimensions[6].height = 18

    section(ws, 8, "年度经营趋势（销售额与毛利率分开成两张图，避免双 Y 轴误导）", "M")
    header(ws, 27, ["年份", "销售额（美元）", "毛利（美元）", "毛利率", "销售额同比", "毛利同比", "订单数"])
    for i, r in enumerate(yearly):
        row = 28 + i
        cell(ws, row, 2, r["year"], align="center")
        cell(ws, row, 3, n(r["sales"]), MONEY, align="right")
        cell(ws, row, 4, n(r["gross_profit"]), MONEY, align="right")
        cell(ws, row, 5, pct(r["margin_pct"]), PCT, align="right")
        cell(ws, row, 6, pct(r["sales_yoy_pct"]) if r["sales_yoy_pct"] else "—",
             PCT if r["sales_yoy_pct"] else None, align="right")
        cell(ws, row, 7, pct(r["gp_yoy_pct"]) if r["gp_yoy_pct"] else "—",
             PCT if r["gp_yoy_pct"] else None, align="right")
        cell(ws, row, 8, int(n(r["orders"])), INT, align="right")
        for col in range(2, 9):
            if i % 2 == 1:
                ws.cell(row=row, column=col).fill = FILL_BAND
    # 合计行
    row = 32
    vals = ["合计", kpi["total_sales"], kpi["total_gp"], kpi["margin"] / 100, "—", "—", int(kpi["total_orders"])]
    for i, v in enumerate(vals):
        c = cell(ws, row, 2 + i, v, bold=True, align="center" if i == 0 else "right",
                 fill=PatternFill("solid", fgColor="E8EEF7"))
        if i == 1 or i == 2:
            c.number_format = MONEY
        if i == 3:
            c.number_format = PCT
        if i == 6:
            c.number_format = INT
    ws.row_dimensions[32].height = 20

    # 图 1：年度销售额（B9）
    ch1 = BarChart(); ch1.type = "col"; ch1.grouping = "clustered"; ch1.gapWidth = 70
    ch1.title = "年度销售额（美元）"
    data = Reference(ws, min_col=3, min_row=27, max_row=31)  # 含标题行
    cats = Reference(ws, min_col=2, min_row=28, max_row=31)
    ch1.add_data(data, titles_from_data=True); ch1.set_categories(cats)
    ch1.legend = None
    ch1.dataLabels = DataLabelList(); ch1.dataLabels.showVal = True; ch1.dataLabels.numFmt = MONEY0
    ch1.series[0].graphicalProperties = GraphicalProperties(solidFill=BLUE)
    style_axes(ch1, MONEY0)
    ch1.y_axis.title = "销售额（美元）"
    ch1.width = 15.5; ch1.height = 8.2
    ws.add_chart(ch1, "B9")

    # 图 2：年度毛利率（I9）
    ch2 = LineChart()
    ch2.title = "年度整体毛利率"
    data2 = Reference(ws, min_col=5, min_row=27, max_row=31)
    ch2.add_data(data2, titles_from_data=True); ch2.set_categories(cats)
    ch2.legend = None
    ch2.dataLabels = DataLabelList(); ch2.dataLabels.showVal = True; ch2.dataLabels.numFmt = PCT
    s = ch2.series[0]
    s.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill=BLUE, w=28575))
    s.marker = Marker(symbol="circle", size=7)
    s.marker.graphicalProperties = GraphicalProperties(solidFill=BLUE, ln=LineProperties(solidFill="FFFFFF", w=12700))
    style_axes(ch2, PCT)
    ch2.y_axis.title = "毛利率"
    ch2.width = 12.5; ch2.height = 8.2
    ws.add_chart(ch2, "I9")

    # 月度趋势折线图（B35）
    section(ws, 34, "月度销售额趋势（2021-01 至 2024-12，共 48 个月）", "M")
    # 月度数据写在隐藏辅助区 P:Q，避免主画面拥挤
    ws.cell(row=27, column=16, value="月份").font = F_HEAD
    ws.cell(row=27, column=17, value="销售额").font = F_HEAD
    ws.cell(row=27, column=16).fill = FILL_HEAD
    ws.cell(row=27, column=17).fill = FILL_HEAD
    for i, m in enumerate(monthly, start=28):
        ws.cell(row=i, column=16, value=f"{m['month'][2:]}")
        ws.cell(row=i, column=17, value=n(m["sales"]))
    mch = LineChart()
    mch.title = "月度销售额（美元）"
    mdata = Reference(ws, min_col=17, min_row=27, max_row=27 + len(monthly))
    mcats = Reference(ws, min_col=16, min_row=28, max_row=27 + len(monthly))
    mch.add_data(mdata, titles_from_data=True); mch.set_categories(mcats)
    mch.legend = None
    ms = mch.series[0]
    ms.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill=BLUE, w=22000))
    ms.smooth = False
    style_axes(mch, MONEY0)
    mch.y_axis.title = "销售额（美元）"
    mch.width = 27.5; mch.height = 8.8
    ws.add_chart(mch, "B35")
    # 辅助数据列设窄/隐藏
    ws.column_dimensions["P"].hidden = True
    ws.column_dimensions["Q"].hidden = True

    end = note_block(ws, 54, [
        "· 2021→2022 销售额基本持平（+0.17%），2023、2024 连续两年增长约 27%（+27.09% / +27.43%），2024 年销售额达 $46,968.11。",
        "· 整体毛利率稳定在 65.4%–66.2% 区间，2024 年为 65.90%；毛利增长与收入增长基本同步（2024 毛利同比 +27.16%）。",
        "· 订单数从 2021 年 1,718 单增至 2024 年 2,844 单；平均每行销售额 $13.91（总销售额 ÷ 10,194 行）。",
    ], "M")
    ws.row_dimensions[54].height = 22


def build_target(wb: Workbook, target: list[dict], kpi: dict) -> None:
    ws = wb.create_sheet("目标达成")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for col, w in zip("BCDEFGHI", [14, 16, 14, 15, 15, 12, 15, 14]):
        ws.column_dimensions[col].width = w
    title(ws, "2024 年事业部目标达成", "口径：事业部归属以 products.division 为准（修正销售表 6 行 Sugar→Other 的口径差异）；达成率 = 2024 销售额 ÷ 目标", "M")

    section(ws, 4, "2024 年目标达成明细", "M")
    header(ws, 5, ["事业部", "2024 销售额", "年度目标", "缺口（正=超额）", "达成率", "状态", "2024 毛利", "毛利率"])
    for i, r in enumerate(target):
        row = 6 + i
        cell(ws, row, 2, r["division"], align="left")
        cell(ws, row, 3, n(r["sales_2024"]), MONEY, align="right")
        cell(ws, row, 4, n(r["target_2024"]), MONEY, align="right")
        gap = n(r["gap_amount"])
        cell(ws, row, 5, gap, MONEY, align="right",
             color=GOOD_TX if gap >= 0 else BAD_TX, bold=True)
        cell(ws, row, 6, pct(r["attainment_pct"]), PCT, align="right")
        ok = r["status"] == "达标"
        cell(ws, row, 7, r["status"], align="center", bold=True,
             fill=PatternFill("solid", fgColor=GOOD_BG if ok else BAD_BG),
             color=GOOD_TX if ok else BAD_TX)
        cell(ws, row, 8, n(r["gross_profit_2024"]), MONEY, align="right")
        cell(ws, row, 9, pct(r["margin_pct"]), PCT, align="right")
    # 合计
    row = 9
    total_sales = sum(n(r["sales_2024"]) for r in target)
    total_target = sum(n(r["target_2024"]) for r in target)
    total_gp = sum(n(r["gross_profit_2024"]) for r in target)
    totals = ["合计", total_sales, total_target, total_sales - total_target,
              total_sales / total_target, "整体达标", total_gp, total_gp / total_sales]
    fmts = [None, MONEY, MONEY, MONEY, PCT, None, MONEY, PCT]
    for i, (v, fmt) in enumerate(zip(totals, fmts)):
        c = cell(ws, row, 2 + i, v, fmt, bold=True,
                 align="center" if i in (0, 5) else "right",
                 fill=PatternFill("solid", fgColor="E8EEF7"))
    ws.row_dimensions[9].height = 20

    # 图：实际 vs 目标（蓝 / 橙）
    ch = BarChart()
    ch.type = "col"; ch.grouping = "clustered"; ch.gapWidth = 70; ch.overlap = -8
    ch.title = "2024 年各事业部销售额 vs 年度目标（美元）"
    ch.add_data(Reference(ws, min_col=3, max_col=4, min_row=5, max_row=8), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=6, max_row=8))
    ch.dataLabels = DataLabelList(); ch.dataLabels.showVal = True; ch.dataLabels.numFmt = MONEY0
    ch.series[0].graphicalProperties = GraphicalProperties(solidFill=BLUE)
    ch.series[1].graphicalProperties = GraphicalProperties(solidFill=ORANGE)
    style_axes(ch, MONEY0)
    ch.legend.position = "b"
    ch.width = 17; ch.height = 9
    ws.add_chart(ch, "B12")

    note_block(ws, 31, [
        "· Chocolate：2024 销售额 $43,379.96，目标 $27,000.00，达成率 160.67%，超额 $16,379.96（占整体销售额 92.36%）。",
        "· Other：2024 销售额 $3,470.75，目标 $3,000.00，达成率 115.69%，超额 $470.75。",
        "· Sugar：2024 销售额仅 $117.40，目标 $15,000.00，达成率 0.78%，缺口 −$14,882.60，是唯一未达标事业部。",
        "· 整体：合计 $46,968.11 vs 目标 $45,000.00，达成率 104.37%；但超额几乎全部来自 Chocolate，结构失衡明显。",
        "· 建议：先核查 Sugar 目标设定与数据覆盖（销量/明细极少），再决定是调整目标还是补足品类策略，不能只看整体达标率。",
    ], "M")
    ws.row_dimensions[31].height = 22


def build_products(wb: Workbook, products: list[dict], kpi: dict) -> None:
    ws = wb.create_sheet("产品利润")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    widths = {"B": 6, "C": 36, "D": 11, "E": 18, "F": 8, "G": 8, "H": 12, "I": 12,
              "J": 9, "K": 10, "L": 10, "M": 11, "N": 30}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    title(ws, "产品利润｜15 个产品（2021–2024 合计）", "口径：贡献差 = 毛利占比 − 销售占比（百分点）；贡献差 < −0.5pp 标记为“重点排查”（利润贡献落后于收入贡献）", "N")

    section(ws, 4, "产品利润明细（按销售额降序）", "N")
    header(ws, 5, ["利润排名", "产品名称", "事业部", "工厂", "明细行数", "销量（件）",
                   "销售额", "毛利", "毛利率", "销售占比", "毛利占比", "贡献差(pp)", "标记"])
    for i, r in enumerate(products):
        row = 6 + i
        flagged = r["flag"] != "正常"
        fill = PatternFill("solid", fgColor=WARN_BG) if flagged else (FILL_BAND if i % 2 == 1 else None)
        cell(ws, row, 2, int(n(r["profit_rank"])), INT, align="center", fill=fill)
        cell(ws, row, 3, r["product_name"], align="left", fill=fill)
        cell(ws, row, 4, r["division"], align="center", fill=fill)
        cell(ws, row, 5, r["factory"], align="center", fill=fill)
        cell(ws, row, 6, int(n(r["rows"])), INT, align="right", fill=fill)
        cell(ws, row, 7, int(n(r["units"])), INT, align="right", fill=fill)
        cell(ws, row, 8, n(r["sales"]), MONEY, align="right", fill=fill)
        cell(ws, row, 9, n(r["gross_profit"]), MONEY, align="right", fill=fill)
        cell(ws, row, 10, pct(r["margin_pct"]), PCT, align="right", fill=fill,
             color=BAD_TX if n(r["margin_pct"]) < 30 else None,
             bold=n(r["margin_pct"]) < 30)
        cell(ws, row, 11, pct(r["sales_share_pct"]), PCT, align="right", fill=fill)
        cell(ws, row, 12, pct(r["gp_share_pct"]), PCT, align="right", fill=fill)
        gap = n(r["contribution_gap_pp"])
        cell(ws, row, 13, gap / 100.0, '+0.00%;-0.00%;0.00%', align="right", fill=fill,
             color=BAD_TX if gap < 0 else None)
        cell(ws, row, 14, r["flag"], align="left", fill=fill,
             color=ACCENT_TX if flagged else INK2, bold=flagged, wrap=False)
    # 合计行
    row = 21
    total_sales = kpi["total_sales"]; total_gp = kpi["total_gp"]
    totals = ["", "合计", "", "", int(n(kpi["total_rows"])), int(n(kpi["total_units"])),
              total_sales, total_gp, total_gp / total_sales, 1.0, 1.0, 0.0, ""]
    for i, v in enumerate(totals):
        c = cell(ws, row, 2 + i, v, bold=True, align="center" if i in (0, 1, 2, 3, 12) else "right",
                 fill=PatternFill("solid", fgColor="E8EEF7"))
        if i in (6, 7): c.number_format = MONEY
        if i == 8: c.number_format = PCT
        if i in (9, 10): c.number_format = PCT
        if i == 11: c.number_format = '0.00'
        if i == 4 or i == 5: c.number_format = INT

    # 图：Top 10 产品销售额（排序为降序的 6~15 行；横向条形）
    ch = BarChart(); ch.type = "bar"; ch.grouping = "clustered"; ch.gapWidth = 45
    ch.title = "产品销售额 Top 10（美元）"
    ch.add_data(Reference(ws, min_col=8, min_row=5, max_row=15), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=3, min_row=6, max_row=15))
    ch.legend = None
    ch.dataLabels = DataLabelList(); ch.dataLabels.showVal = True; ch.dataLabels.numFmt = MONEY0
    ch.series[0].graphicalProperties = GraphicalProperties(solidFill=BLUE)
    ch.x_axis.scaling.orientation = "maxMin"
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.x_axis.numFmt = MONEY0
    ch.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill=GRID, w=9525)))
    ch.x_axis.majorGridlines = None
    ch.width = 20; ch.height = 11.5
    ws.add_chart(ch, "B24")

    note_block(ws, 48, [
        f"· 5 款巧克力产品合计销售额 $131,692.90，占全部销售额 {kpi['top5_sales_share']:.2%}；毛利 $88,824.62，占全部毛利 {kpi['top5_gp_share']:.2%}——收入与利润高度集中。",
        "· 重点排查 Kazookles：96 行 / 371 件，销售额 $1,205.75，毛利仅 $92.75，毛利率 7.69%（15 个产品中最低）；毛利占比 0.10%，销售占比 0.85%，贡献差 −0.75pp。",
        "· Lickable Wallpaper：销售额 $7,860.00（占 5.54%），毛利率 50.00%，毛利 $3,930.00（占 4.21%），贡献差 −1.34pp——销售贡献高于利润贡献。",
        "· 其余产品贡献较小（Sugar 事业部全部产品合计销售额 $348.73，占 0.25%）；数据只有 15 个产品，无产品层级成本明细。",
    ], "N")
    ws.row_dimensions[48].height = 22


def build_factory(wb: Workbook, factories: list[dict], lanes: list[dict], far_lanes: list[dict]) -> None:
    ws = wb.create_sheet("工厂线路")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    widths = {"B": 22, "C": 10, "D": 14, "E": 14, "F": 10, "G": 16, "H": 15, "I": 14, "J": 12}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    title(ws, "工厂与线路分析", "口径：工厂归属来自 products.factory；工厂汇总含全部订单，线路与距离仅美国订单（剔除加拿大 200 行）；距离为 ZIP 质心到工厂的大圆直线距离（英里）", "M")

    section(ws, 4, "工厂汇总（2021–2024，含加拿大订单）", "M")
    header(ws, 5, ["工厂", "明细行数", "销售额", "毛利", "毛利率", "销售占比"])
    for i, r in enumerate(factories):
        row = 6 + i
        fill = FILL_BAND if i % 2 == 1 else None
        cell(ws, row, 2, r["factory"], align="left", fill=fill)
        cell(ws, row, 3, int(n(r["rows"])), INT, align="right", fill=fill)
        cell(ws, row, 4, n(r["sales"]), MONEY, align="right", fill=fill)
        cell(ws, row, 5, n(r["gross_profit"]), MONEY, align="right", fill=fill)
        cell(ws, row, 6, pct(r["margin_pct"]), PCT, align="right", fill=fill)
        cell(ws, row, 7, pct(r["sales_share_pct"]), PCT, align="right", fill=fill)
    row = 11
    tot_s = sum(n(r["sales"]) for r in factories); tot_gp = sum(n(r["gross_profit"]) for r in factories)
    vals = ["合计", int(sum(n(r["rows"]) for r in factories)), tot_s, tot_gp, tot_gp / tot_s, 1.0]
    for i, v in enumerate(vals):
        c = cell(ws, row, 2 + i, v, bold=True, align="left" if i == 0 else "right",
                 fill=PatternFill("solid", fgColor="E8EEF7"))
        if i in (2, 3): c.number_format = MONEY
        if i == 4: c.number_format = PCT
        if i == 5: c.number_format = PCT
        if i == 1: c.number_format = INT

    ch = BarChart(); ch.type = "bar"; ch.grouping = "clustered"; ch.gapWidth = 45
    ch.title = "各工厂销售额（美元）"
    ch.add_data(Reference(ws, min_col=4, min_row=5, max_row=10), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=6, max_row=10))
    ch.legend = None
    ch.dataLabels = DataLabelList(); ch.dataLabels.showVal = True; ch.dataLabels.numFmt = MONEY0
    ch.series[0].graphicalProperties = GraphicalProperties(solidFill=BLUE)
    ch.x_axis.scaling.orientation = "maxMin"
    ch.y_axis.numFmt = MONEY0
    ch.x_axis.numFmt = MONEY0
    ch.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill=GRID, w=9525)))
    ch.width = 15.5; ch.height = 8.2
    ws.add_chart(ch, "J5")

    # 线路 Top 10（销售额）
    section(ws, 14, "工厂→州线路 Top 10（按销售额，仅美国订单）", "M")
    header(ws, 15, ["排名", "工厂", "州", "明细行数", "销售额", "毛利", "毛利率", "平均直线距离(英里)"])
    for i, r in enumerate(lanes[:10]):
        row = 16 + i
        fill = FILL_BAND if i % 2 == 1 else None
        cell(ws, row, 2, i + 1, align="center", fill=fill)
        cell(ws, row, 3, r["factory"], align="left", fill=fill)
        cell(ws, row, 4, r["state"], align="left", fill=fill)
        cell(ws, row, 5, int(n(r["rows"])), INT, align="right", fill=fill)
        cell(ws, row, 6, n(r["sales"]), MONEY, align="right", fill=fill)
        cell(ws, row, 7, n(r["gross_profit"]), MONEY, align="right", fill=fill)
        cell(ws, row, 8, pct(r["margin_pct"]), PCT, align="right", fill=fill)
        cell(ws, row, 9, n(r["avg_distance_miles"]), NUM1, align="right", fill=fill)

    # 长距离线路关注
    section(ws, 28, "长距离线路关注（销售额 ≥ $100，按平均直线距离降序 Top 10，仅美国订单）", "M")
    header(ws, 29, ["排名", "工厂", "州", "明细行数", "销售额", "平均直线距离(英里)"])
    for i, r in enumerate(far_lanes):
        row = 30 + i
        fill = PatternFill("solid", fgColor=WARN_BG) if i < 3 else (FILL_BAND if i % 2 == 1 else None)
        cell(ws, row, 2, i + 1, align="center", fill=fill)
        cell(ws, row, 3, r["factory"], align="left", fill=fill)
        cell(ws, row, 4, r["state"], align="left", fill=fill)
        cell(ws, row, 5, int(n(r["rows"])), INT, align="right", fill=fill)
        cell(ws, row, 6, n(r["sales"]), MONEY, align="right", fill=fill)
        cell(ws, row, 7, n(r["avg_distance_miles"]), NUM1, align="right", fill=fill)

    note_block(ws, 41, [
        "· 工厂集中：Lot's O' Nuts（53.84% 销售额，毛利率 69.13%）与 Wicked Choccy's（39.04%，65.13%）合计贡献 92.88% 销售额。",
        "· 长距离线路：Wicked Choccy's → Washington 平均 2,393.6 英里（销售额 $3,023.00）；Wicked Choccy's → California 平均 2,212.8 英里（销售额 $11,394.00）。",
        "· Lot's O' Nuts → New York（平均 2,133.0 英里，$8,757.81）与 Lot's O' Nuts → Pennsylvania（2,075.7 英里，$4,338.55）同样存在跨区远距离发货。",
        "· 注意：距离是直线距离且仅美国订单；数据不含运费率，不能直接换算为物流成本；详细情景见“情景测算”工作表。",
    ], "M")
    ws.row_dimensions[41].height = 22


def build_scenario(wb: Workbook, scen: list[dict], comp: list[dict], kpi: dict) -> None:
    ws = wb.create_sheet("情景测算")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for col, w in zip("BCDEFGHI", [46, 16, 10, 24, 18, 18, 14, 14]):
        ws.column_dimensions[col].width = w
    title(ws, "情景测算｜候选发货工厂（方向性）", "当前工厂 vs 最近候选工厂；仅美国订单；结果不能当作真实降本金额或承诺", "H")

    section(ws, 4, "核心假设（先读）", "H")
    assumptions = [
        "1. 范围：仅美国订单 9,994 行 / $138,830.34；加拿大 200 行（$2,953.29）因邮编无法匹配 us_zips 被剔除。",
        "2. 候选：5 家工厂均视为任意产品的候选发货工厂，忽略产品-工厂绑定、产能、原料、单位成本差异。",
        "3. 成本：假设运输成本与直线距离成正比，不考虑运费率、时效、服务水平、装载率与回程。",
        "4. 距离：客户邮编质心到工厂的大圆直线距离（Haversine，地球半径 3,958.8 英里），不是公路里程。",
        "5. 定位：仅用于方向性讨论，落地前需物流成本、产能、时效与服务约束数据验证。",
    ]
    for i, a in enumerate(assumptions):
        r = 5 + i
        ws.merge_cells(f"B{r}:H{r}")
        c = ws[f"B{r}"]; c.value = a; c.font = F_BODY
        c.fill = PatternFill("solid", fgColor="FFF7E6")
        c.alignment = Alignment(vertical="center", indent=1, wrap_text=True)
        ws.row_dimensions[r].height = 20

    section(ws, 11, "总体测算结果", "H")
    header(ws, 12, ["指标", "数值", "单位"])
    for i, r in enumerate(scen):
        row = 13 + i
        fill = FILL_BAND if i % 2 == 1 else None
        cell(ws, row, 2, r["metric"], align="left", fill=fill)
        val = n(r["value"])
        fmt = '#,##0.0' if val % 1 else INT
        cell(ws, row, 3, val, fmt, align="right", fill=fill)
        cell(ws, row, 4, r["unit"], align="center", fill=fill)

    section(ws, 24, "各工厂：当前发货 vs 最近工厂分配（美国订单）", "H")
    header(ws, 25, ["工厂", "当前发货行数", "当前销售额", "当前销售加权平均距离(英里)",
                    "最近工厂应发行数", "最近工厂销售额", "行数变化"])
    for i, r in enumerate(comp):
        row = 26 + i
        fill = FILL_BAND if i % 2 == 1 else None
        cell(ws, row, 2, r["factory"], align="left", fill=fill)
        cell(ws, row, 3, int(n(r["current_rows"])), INT, align="right", fill=fill)
        cell(ws, row, 4, n(r["current_sales"]), MONEY, align="right", fill=fill)
        cell(ws, row, 5, n(r["current_weighted_avg_distance_miles"]), NUM1, align="right", fill=fill)
        cell(ws, row, 6, int(n(r["nearest_rows"])), INT, align="right", fill=fill)
        cell(ws, row, 7, n(r["nearest_sales"]), MONEY, align="right", fill=fill)
        chg = int(n(r["row_change"]))
        cell(ws, row, 8, chg, '+#,##0;-#,##0;0', align="right", fill=fill,
             color=GOOD_TX if chg > 0 else (BAD_TX if chg < 0 else INK))
    # 合计（来自总体指标，避免手写数字）
    row = 31
    sm = {r["metric"]: n(r["value"]) for r in scen}
    us_rows = int(sm["美国订单行数"]); us_sales = sm["美国销售额"]
    cur_dist = sm["当前工厂销售加权平均直线距离"]
    totals = ["合计", us_rows, us_sales, cur_dist, us_rows, us_sales, 0]
    for i, v in enumerate(totals):
        c = cell(ws, row, 2 + i, v, bold=True, align="left" if i == 0 else "right",
                 fill=PatternFill("solid", fgColor="E8EEF7"))
        if i in (1, 4, 6): c.number_format = INT
        if i in (2, 5): c.number_format = MONEY
        if i == 3: c.number_format = NUM1

    # 分组条形图：当前发货行数 vs 最近工厂应发行数
    ch = BarChart()
    ch.type = "col"; ch.grouping = "clustered"; ch.gapWidth = 80; ch.overlap = -8
    ch.title = "各工厂订单行数：当前发货 vs 最近工厂分配"
    # 数据需要两列相邻；C=当前行数, F=最近行数不相邻，用辅助列隐藏 J:K
    ws.cell(row=25, column=10, value="当前发货行数").font = F_HEAD
    ws.cell(row=25, column=11, value="最近工厂应发行数").font = F_HEAD
    ws.cell(row=25, column=10).fill = FILL_HEAD
    ws.cell(row=25, column=11).fill = FILL_HEAD
    for i, r in enumerate(comp):
        ws.cell(row=26 + i, column=10, value=int(n(r["current_rows"])))
        ws.cell(row=26 + i, column=11, value=int(n(r["nearest_rows"])))
    ch.add_data(Reference(ws, min_col=10, max_col=11, min_row=25, max_row=25 + len(comp)), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=26, max_row=25 + len(comp)))
    ch.dataLabels = DataLabelList(); ch.dataLabels.showVal = True; ch.dataLabels.numFmt = INT
    ch.series[0].graphicalProperties = GraphicalProperties(solidFill=BLUE)
    ch.series[1].graphicalProperties = GraphicalProperties(solidFill=ORANGE)
    style_axes(ch, INT)
    ch.legend.position = "b"
    ch.width = 18; ch.height = 9
    ws.add_chart(ch, "B34")
    ws.column_dimensions["J"].hidden = True
    ws.column_dimensions["K"].hidden = True

    note_block(ws, 53, [
        f"· 方向：若所有美国订单都由 5 家工厂中直线距离最近的一家发货，销售加权平均距离可由 {kpi['avg_dist_current']:,.1f} 英里降至 {kpi['avg_dist_nearest']:,.1f} 英里（−{kpi['dist_reduction_pct']:.1f}%）。",
        f"· 规模：涉及 {kpi['switch_sales_share']:.1f}% 销售额、{kpi['switch_rows_share']:.1f}% 订单行的发货工厂会变化，主要从两家巧克力工厂转向 Secret Factory / The Other Factory（见工厂对比表）。",
        "· 解读限制：没有物流成本、产能、原料、产品-工厂约束数据，无法判断是否真的省钱或可行；且最近工厂分配会忽视产品配方与工厂分工，结论仅作下一步验证的线索。",
        "· 下一步：补充运费率/承运商报价、各工厂产能与单位成本、服务水平要求后，做带约束的线路优化与成本测算。",
    ], "H")
    ws.row_dimensions[53].height = 22


def build_quality(wb: Workbook, checks: list[dict]) -> None:
    ws = wb.create_sheet("数据质量与口径")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for col, w in zip("BCDE", [38, 14, 10, 78]):
        ws.column_dimensions[col].width = w
    title(ws, "数据质量与口径", "所有检查可由 02_SQL练习/04_项目查询/06_数据质量检查.sql 复现；口径先于计算", "E")

    section(ws, 4, "数据质量检查（SQL 06 导出）", "E")
    header(ws, 5, ["检查项", "结果", "单位", "说明"])
    for i, r in enumerate(checks):
        row = 6 + i
        fill = FILL_BAND if i % 2 == 1 else None
        cell(ws, row, 2, r["check_item"], align="left", fill=fill, wrap=False)
        try:
            val = float(r["result"])
            val_out = int(val) if val.is_integer() else val
        except Exception:
            val_out = r["result"]
        cell(ws, row, 3, val_out, '#,##0.###', align="right", fill=fill, bold=True)
        cell(ws, row, 4, r["unit"], align="center", fill=fill)
        cell(ws, row, 5, r["note"], align="left", fill=fill, wrap=False)
        ws.row_dimensions[row].height = 19

    r0 = 6 + len(checks) + 1  # 22
    section(ws, r0, "指标口径与方法", "E")
    defs = [
        "· 明细粒度：一行 = 订单-产品明细行（Row ID 唯一，共 10,194 行）；销售额、毛利、销量按明细求和。",
        "· 订单量：COUNT(DISTINCT order_id) = 8,549；1,373 个 Order ID 对应多行明细（共 3,018 行），不能用明细行数代替订单数。",
        "· 销售额 Sales / 毛利 Gross Profit / 成本 Cost 均为美元；核对 Sales = Gross Profit + Cost（0 行不一致）。",
        "· 整体毛利率 = SUM(gross_profit) ÷ SUM(sales)（加权口径）；不等于每条明细毛利率的简单平均（本数据 65.91% vs 66.51%）。",
        "· 事业部归属：统一以 products.division 为准；销售表 6 行 OTH-FIZ-56000 记为 Sugar，产品主表为 Other（销售额 $78.75），已修正。",
        "· 线路与距离：仅美国订单（10,194 行中 9,994 行可匹配 us_zips，销售额 $138,830.34）；加拿大 200 行因邮编格式无法匹配被剔除。",
        "· 邮编：按文本处理以保留前导 0（449 行以 0 开头）；所有美国邮编均可匹配 us_zips。",
        "· 日期：仅使用 Order Date（2021-01-03 至 2024-12-30）；Ship Date 整体滞后约 2,000 天，不用于配送时长/OTIF 分析。",
        "· 距离：客户邮编质心到工厂的大圆直线距离（Haversine，英里），不是公路里程，不含实际路线与运输方式差异。",
        "· 成本口径：Cost / Gross Profit 为商品成本与毛利口径；数据中没有物流成本、库存、承诺交付日期。",
    ]
    rr = r0 + 1
    for d in defs:
        ws.merge_cells(f"B{rr}:E{rr}")
        c = ws[f"B{rr}"]; c.value = d; c.font = F_BODY
        c.alignment = Alignment(vertical="center", indent=1, wrap_text=False)
        ws.row_dimensions[rr].height = 20
        rr += 1

    rr += 1
    section(ws, rr, "数据限制与不做的结论", "E")
    limits = [
        "· 不做真实物流降本金额：缺少运费率/承运商报价与实际公路里程，情景测算只能比较直线距离。",
        "· 不做 OTIF / 交付准时率：Ship Date 存在约 2,000 天的系统性偏移，且没有承诺交付日期字段。",
        "· 不做库存周转：数据没有库存字段。",
        "· 线路覆盖仅限美国：加拿大 200 行（$2,953.29）无法匹配美国邮编表，相关结论必须注明范围。",
        "· 目标达成以 products.division 口径为准：Sugar 目标 $15,000 与 2024 年销售额 $117.40 差距极大，建议先核查目标设定与数据覆盖。",
        "· 这是公开/合成数据，发现用于方法展示与方向性讨论，不构成真实商业决策依据。",
    ]
    rr += 1
    for d in limits:
        ws.merge_cells(f"B{rr}:E{rr}")
        c = ws[f"B{rr}"]; c.value = d; c.font = F_BODY
        c.alignment = Alignment(vertical="center", indent=1, wrap_text=False)
        ws.row_dimensions[rr].height = 20
        rr += 1


ACCENT_TX = "C55A11"


def main() -> None:
    yearly = load("01_年度经营指标.csv")
    monthly = load("01b_月度销售趋势.csv")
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
    y2024 = yearly[-1]
    target_sales = sum(n(r["sales_2024"]) for r in target)
    target_total = sum(n(r["target_2024"]) for r in target)
    top5_sales = sum(n(r["sales"]) for r in products[:5])
    top5_gp = sum(n(r["gross_profit"]) for r in products[:5])
    scen_map = {r["metric"]: n(r["value"]) for r in scen}
    kpi = {
        "total_sales": total_sales,
        "total_gp": total_gp,
        "margin": total_gp / total_sales,
        "total_rows": sum(int(n(r["rows"])) for r in yearly),
        "total_orders": sum(int(n(r["orders"])) for r in yearly),
        "total_units": sum(int(n(r["units"])) for r in yearly),
        "sales_2024": n(y2024["sales"]),
        "yoy_2024": n(y2024["sales_yoy_pct"]) / 100,
        "attain_2024": target_sales / target_total,
        "target_total": target_total,
        "top5_sales_share": top5_sales / total_sales,
        "top5_gp_share": top5_gp / total_gp,
        "avg_dist_current": scen_map["当前工厂销售加权平均直线距离"],
        "avg_dist_nearest": scen_map["最近工厂销售加权平均直线距离"],
        "dist_reduction_pct": scen_map["加权平均距离降幅"],
        "switch_sales_share": scen_map["可切换工厂的销售额占比"],
        "switch_rows_share": scen_map["可切换工厂的订单行占比"],
    }

    wb = Workbook()
    build_cover(wb, kpi)
    build_overview(wb, yearly, monthly, kpi)
    build_target(wb, target, kpi)
    build_products(wb, products, kpi)
    build_factory(wb, factories, lanes, far_lanes)
    build_scenario(wb, scen, comp, kpi)
    build_quality(wb, checks)
    wb.calculation.fullCalcOnLoad = True
    wb.save(OUT)
    print(f"✓ 已生成 Excel 看板：{OUT.relative_to(ROOT)}（{OUT.stat().st_size/1024:.0f} KB）")


if __name__ == "__main__":
    main()
