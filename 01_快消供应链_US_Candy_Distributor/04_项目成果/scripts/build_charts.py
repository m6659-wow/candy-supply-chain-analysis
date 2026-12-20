#!/usr/bin/env python3
"""
build_charts.py —— 读取 04_项目成果/tables/*.csv，生成报告用 SVG 图表。

设计约定（遵循 dataviz 规范）：
- 不使用双 Y 轴：销售额与毛利率拆成两张图。
- 单系列用同一蓝色；实际 vs 目标用蓝 + 橙（已通过色盲/对比度校验），并直接标注数值。
- 细网格线、弱化坐标轴、只做必要的直接标签；每个数据点带 <title> 悬停提示。
- 输出目录：04_项目成果/charts/
"""
from __future__ import annotations

import csv
from html import escape
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
TABLES = ROOT / "04_项目成果" / "tables"
CHARTS = ROOT / "04_项目成果" / "charts"

SURFACE = "#ffffff"
INK = "#191919"
INK2 = "#666666"
GRID = "#e7e7e7"
AXIS = "#c2c2c2"
BLUE = "#257de0"
ORANGE = "#f47230"
FONT = "PingFang SC, Microsoft YaHei, Segoe UI, system-ui, -apple-system, sans-serif"


def read_csv(name: str) -> list[dict]:
    with (TABLES / name).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def fnum(v: float, digits: int = 0) -> str:
    return f"{v:,.{digits}f}"


def nice_ticks(vmax: float, count: int = 4) -> tuple[float, list[float]]:
    """从 0 开始生成好看的刻度。"""
    if vmax <= 0:
        return 1.0, [0.0, 1.0]
    raw = vmax / count
    mag = 10 ** (len(str(int(raw))) - 1) if raw >= 1 else 10 ** (-len(str(int(1 / raw))) - 1)
    for m in (1, 2, 2.5, 5, 10):
        step = m * mag
        if step * count >= vmax:
            break
    top = step * count
    return top, [round(step * i, 10) for i in range(count + 1)]


def svg_open(width: int, height: int, title: str) -> list[str]:
    return [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" '
        f'viewBox="0 0 {width} {height}" role="img" aria-label="{escape(title)}">',
        f"<style>text{{font-family:{FONT};}}</style>",
        f'<rect width="{width}" height="{height}" fill="{SURFACE}"/>',
    ]


def axis_frame(parts: list[str], x0: float, y0: float, plot_w: float, plot_h: float,
               ymax: float, ticks: list[float], y_fmt) -> None:
    for t in ticks:
        y = y0 + plot_h - (t / ymax) * plot_h
        parts.append(f'<line x1="{x0:.1f}" y1="{y:.1f}" x2="{x0 + plot_w:.1f}" y2="{y:.1f}" '
                     f'stroke="{GRID if t > 0 else AXIS}" stroke-width="1"/>')
        parts.append(f'<text x="{x0 - 10:.1f}" y="{y + 4:.1f}" text-anchor="end" '
                     f'font-size="11" fill="{INK2}">{escape(y_fmt(t))}</text>')


def title_block(parts: list[str], title: str, subtitle: str, width: int, source: str) -> None:
    parts.append(f'<text x="24" y="30" font-size="16" font-weight="700" fill="{INK}">{escape(title)}</text>')
    parts.append(f'<text x="24" y="49" font-size="11.5" fill="{INK2}">{escape(subtitle)}</text>')
    parts.append(f'<text x="24" y="{parts_height_hint[0] - 10}" '
                 f'font-size="10" fill="{INK2}">{escape(source)}</text>')


parts_height_hint = [0]


def column_chart(path: Path, title: str, subtitle: str, labels: list[str], values: list[float],
                 y_fmt, value_fmt, source: str, width: int = 760, height: int = 360) -> None:
    parts_height_hint[0] = height
    parts = svg_open(width, height, title)
    title_block(parts, title, subtitle, width, source)
    x0, y_top, plot_w, plot_h = 68, 78, width - 68 - 28, height - 78 - 46
    ymax, ticks = nice_ticks(max(values))
    axis_frame(parts, x0, y_top, plot_w, plot_h, ymax, ticks, y_fmt)
    n = len(values)
    slot = plot_w / n
    bw = min(72, slot * 0.52)
    for i, (lab, val) in enumerate(zip(labels, values)):
        cx = x0 + slot * (i + 0.5)
        h = max(2.0, val / ymax * plot_h)
        bx, by = cx - bw / 2, y_top + plot_h - h
        r = 4
        parts.append(
            f'<path d="M{bx:.1f},{by + h:.1f} L{bx:.1f},{by + r:.1f} Q{bx:.1f},{by:.1f} {bx + r:.1f},{by:.1f} '
            f'L{bx + bw - r:.1f},{by:.1f} Q{bx + bw:.1f},{by:.1f} {bx + bw:.1f},{by + r:.1f} '
            f'L{bx + bw:.1f},{by + h:.1f} Z" fill="{BLUE}"><title>{escape(lab)}：{escape(value_fmt(val))}</title></path>'
        )
        parts.append(f'<text x="{cx:.1f}" y="{by - 8:.1f}" text-anchor="middle" font-size="12" '
                     f'font-weight="600" fill="{INK}">{escape(value_fmt(val))}</text>')
        parts.append(f'<text x="{cx:.1f}" y="{y_top + plot_h + 20:.1f}" text-anchor="middle" '
                     f'font-size="11.5" fill="{INK2}">{escape(lab)}</text>')
    parts.append("</svg>")
    path.write_text("\n".join(parts), encoding="utf-8")


def line_chart(path: Path, title: str, subtitle: str, labels: list[str], values: list[float],
               y_fmt, value_fmt, source: str, width: int = 760, height: int = 340) -> None:
    parts_height_hint[0] = height
    parts = svg_open(width, height, title)
    title_block(parts, title, subtitle, width, source)
    x0, y_top, plot_w, plot_h = 68, 78, width - 68 - 40, height - 78 - 46
    lo, hi = min(values), max(values)
    pad = max((hi - lo) * 0.35, 0.5)
    ymin, ymax = lo - pad, hi + pad
    # 取整刻度
    span = ymax - ymin
    step = 0.5 if span <= 3 else 1.0
    t0 = (int(ymin / step)) * step
    ticks = []
    t = t0
    while t <= ymax + 1e-9:
        if t >= ymin - 1e-9:
            ticks.append(round(t, 4))
        t += step
    ymin = min(ticks)
    ymax = max(ticks)

    def ypos(v: float) -> float:
        return y_top + plot_h - (v - ymin) / (ymax - ymin) * plot_h

    for tv in ticks:
        y = ypos(tv)
        parts.append(f'<line x1="{x0}" y1="{y:.1f}" x2="{x0 + plot_w}" y2="{y:.1f}" '
                     f'stroke="{GRID}" stroke-width="1"/>')
        parts.append(f'<text x="{x0 - 10}" y="{y + 4:.1f}" text-anchor="end" font-size="11" '
                     f'fill="{INK2}">{escape(y_fmt(tv))}</text>')
    parts.append(f'<line x1="{x0}" y1="{y_top + plot_h}" x2="{x0 + plot_w}" y2="{y_top + plot_h}" '
                 f'stroke="{AXIS}" stroke-width="1"/>')
    n = len(values)
    slot = plot_w / n
    pts = []
    for i, v in enumerate(values):
        cx = x0 + slot * (i + 0.5)
        pts.append((cx, ypos(v)))
    parts.append('<polyline fill="none" stroke="' + BLUE + '" stroke-width="2" stroke-linejoin="round" '
                 'stroke-linecap="round" points="' + " ".join(f"{x:.1f},{y:.1f}" for x, y in pts) + '"/>')
    for i, ((cx, cy), lab, val) in enumerate(zip(pts, labels, values)):
        parts.append(f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="4.5" fill="{BLUE}" stroke="{SURFACE}" stroke-width="2">'
                     f'<title>{escape(lab)}：{escape(value_fmt(val))}</title></circle>')
        parts.append(f'<text x="{cx:.1f}" y="{cy - 12:.1f}" text-anchor="middle" font-size="12" '
                     f'font-weight="600" fill="{INK}">{escape(value_fmt(val))}</text>')
        parts.append(f'<text x="{cx:.1f}" y="{y_top + plot_h + 20:.1f}" text-anchor="middle" '
                     f'font-size="11.5" fill="{INK2}">{escape(lab)}</text>')
    parts.append("</svg>")
    path.write_text("\n".join(parts), encoding="utf-8")


def grouped_bar_chart(path: Path, title: str, subtitle: str, labels: list[str],
                      series_a: tuple[str, list[float]], series_b: tuple[str, list[float]],
                      y_fmt, value_fmt, source: str, width: int = 760, height: int = 380) -> None:
    parts_height_hint[0] = height
    parts = svg_open(width, height, title)
    title_block(parts, title, subtitle, width, source)
    x0, y_top, plot_w, plot_h = 72, 92, width - 72 - 32, height - 92 - 50
    ymax, ticks = nice_ticks(max(max(series_a[1]), max(series_b[1])))
    axis_frame(parts, x0, y_top, plot_w, plot_h, ymax, ticks, y_fmt)
    # legend（固定顺序：实际=蓝，目标=橙）
    lx = width - 220
    parts.append(f'<rect x="{lx}" y="66" width="10" height="10" rx="2" fill="{BLUE}"/>')
    parts.append(f'<text x="{lx + 15}" y="75" font-size="11" fill="{INK2}">{escape(series_a[0])}</text>')
    parts.append(f'<rect x="{lx + 96}" y="66" width="10" height="10" rx="2" fill="{ORANGE}"/>')
    parts.append(f'<text x="{lx + 111}" y="75" font-size="11" fill="{INK2}">{escape(series_b[0])}</text>')
    n = len(labels)
    slot = plot_w / n
    bw = min(54, slot * 0.26)
    gap = 2
    for i, lab in enumerate(labels):
        cx = x0 + slot * (i + 0.5)
        for j, (ser, color) in enumerate(((series_a, BLUE), (series_b, ORANGE))):
            val = ser[1][i]
            h = max(2.0, val / ymax * plot_h)
            bx = cx - bw - gap / 2 if j == 0 else cx + gap / 2
            by = y_top + plot_h - h
            r = 4
            parts.append(
                f'<path d="M{bx:.1f},{by + h:.1f} L{bx:.1f},{by + r:.1f} Q{bx:.1f},{by:.1f} {bx + r:.1f},{by:.1f} '
                f'L{bx + bw - r:.1f},{by:.1f} Q{bx + bw:.1f},{by:.1f} {bx + bw:.1f},{by + r:.1f} '
                f'L{bx + bw:.1f},{by + h:.1f} Z" fill="{color}">'
                f'<title>{escape(lab)} · {escape(ser[0])}：{escape(value_fmt(val))}</title></path>'
            )
            parts.append(f'<text x="{bx + bw / 2:.1f}" y="{by - 7:.1f}" text-anchor="middle" font-size="11" '
                         f'font-weight="600" fill="{INK}">{escape(value_fmt(val))}</text>')
        parts.append(f'<text x="{cx:.1f}" y="{y_top + plot_h + 20:.1f}" text-anchor="middle" '
                     f'font-size="12" fill="{INK2}">{escape(lab)}</text>')
    parts.append("</svg>")
    path.write_text("\n".join(parts), encoding="utf-8")


def hbar_chart(path: Path, title: str, subtitle: str, labels: list[str], values: list[float],
               value_fmt, source: str, width: int = 820, label_w: int = 250,
               height: int | None = None) -> None:
    row_h = 34
    height = height or (84 + row_h * len(labels) + 30)
    parts_height_hint[0] = height
    parts = svg_open(width, height, title)
    title_block(parts, title, subtitle, width, source)
    x0 = 24 + label_w
    plot_w = width - x0 - 86
    y_top = 74
    vmax, ticks = nice_ticks(max(values))
    for tv in ticks:
        x = x0 + tv / vmax * plot_w
        parts.append(f'<line x1="{x:.1f}" y1="{y_top - 4}" x2="{x:.1f}" y2="{y_top + row_h * len(labels)}" '
                     f'stroke="{GRID if tv > 0 else AXIS}" stroke-width="1"/>')
        parts.append(f'<text x="{x:.1f}" y="{y_top + row_h * len(labels) + 16}" text-anchor="middle" '
                     f'font-size="10.5" fill="{INK2}">{escape(fnum(tv))}</text>')
    for i, (lab, val) in enumerate(zip(labels, values)):
        cy = y_top + row_h * i + row_h / 2
        bh = 18
        bw = max(2.0, val / vmax * plot_w)
        bx, by = x0, cy - bh / 2
        r = 4
        parts.append(
            f'<path d="M{bx:.1f},{by:.1f} L{bx + bw - r:.1f},{by:.1f} Q{bx + bw:.1f},{by:.1f} {bx + bw:.1f},{by + r:.1f} '
            f'L{bx + bw:.1f},{by + bh - r:.1f} Q{bx + bw:.1f},{by + bh:.1f} {bx + bw - r:.1f},{by + bh:.1f} '
            f'L{bx:.1f},{by + bh:.1f} Z" fill="{BLUE}"><title>{escape(lab)}：{escape(value_fmt(val))}</title></path>'
        )
        parts.append(f'<text x="{x0 - 10}" y="{cy + 4:.1f}" text-anchor="end" font-size="11.5" '
                     f'fill="{INK}">{escape(lab)}</text>')
        parts.append(f'<text x="{bx + bw + 8:.1f}" y="{cy + 4:.1f}" font-size="11.5" font-weight="600" '
                     f'fill="{INK}">{escape(value_fmt(val))}</text>')
    parts.append("</svg>")
    path.write_text("\n".join(parts), encoding="utf-8")


def main() -> None:
    CHARTS.mkdir(parents=True, exist_ok=True)
    yearly = read_csv("01_年度经营指标.csv")
    years = [r["year"] for r in yearly]
    sales = [float(r["sales"]) for r in yearly]
    margins = [float(r["margin_pct"]) for r in yearly]

    column_chart(
        CHARTS / "01_年度销售额.svg",
        "2021–2024 年度销售额",
        "销售额连续两年双位数增长，2024 年达到 46,968 美元",
        years, sales,
        y_fmt=lambda v: f"{v/1000:.0f}k", value_fmt=lambda v: f"${fnum(v)}",
        source="数据：Candy_Sales.csv（10,194 行明细） · 口径：SUM(Sales)",
    )
    line_chart(
        CHARTS / "02_年度毛利率.svg",
        "2021–2024 年度整体毛利率",
        "毛利率稳定在 65.4%–66.2% 区间，2024 年为 65.90%",
        years, margins,
        y_fmt=lambda v: f"{v:.1f}%", value_fmt=lambda v: f"{v:.2f}%",
        source="口径：SUM(Gross Profit) ÷ SUM(Sales)，加权口径",
    )

    target = read_csv("02_事业部目标达成_2024.csv")
    grouped_bar_chart(
        CHARTS / "03_事业部目标达成.svg",
        "2024 年各事业部销售额 vs 年度目标",
        "Chocolate、Other 超额完成；Sugar 仅完成 0.78%，缺口约 1.49 万美元",
        [r["division"] for r in target],
        ("2024 销售额", [float(r["sales_2024"]) for r in target]),
        ("年度目标", [float(r["target_2024"]) for r in target]),
        y_fmt=lambda v: f"${v/1000:.0f}k", value_fmt=lambda v: f"${fnum(v)}",
        source="口径：事业部归属以 products.division 为准；目标表为 2024 年销售额目标",
    )

    products = read_csv("03_产品利润排名.csv")
    top10 = products[:10]
    hbar_chart(
        CHARTS / "04_产品销售额Top10.svg",
        "产品销售额 Top 10（2021–2024 合计）",
        "5 款巧克力产品贡献 92.88% 销售额与 95.06% 毛利，收入高度集中",
        [r["product_name"] for r in top10],
        [float(r["sales"]) for r in top10],
        value_fmt=lambda v: f"${fnum(v)}",
        source="口径：按产品汇总 SUM(Sales)；完整 15 个产品见 Excel 看板与 tables/03",
        width=880, label_w=280,
    )

    factories = read_csv("04_工厂汇总.csv")
    hbar_chart(
        CHARTS / "05_工厂销售额.svg",
        "各工厂发货销售额（2021–2024 合计）",
        "两家巧克力工厂承担 92.88% 销售额；Sugar Shack 仅占 0.16%",
        [f"{r['factory']}" for r in factories],
        [float(r["sales"]) for r in factories],
        value_fmt=lambda v: f"${fnum(v)}",
        source="口径：按 products.factory 汇总，含加拿大订单",
    )
    print(f"✓ 已生成 {len(list(CHARTS.glob('*.svg')))} 张 SVG 图表 → {CHARTS.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
