#!/usr/bin/env python3
"""
build_all.py —— 一键生成项目全部交付物：

1. 若 SQLite 数据库不存在，先用 02_SQL练习/00_建库脚本/load_db.py 从原始 CSV 重建；
2. 运行 02_SQL练习/04_项目查询/*.sql → 04_项目成果/tables/*.csv；
3. 生成报告 SVG 图表 → 04_项目成果/charts/；
4. 生成 Excel 经营看板 → 04_项目成果/Candy供应链经营分析看板.xlsx；
5. 生成项目报告 → 04_项目成果/项目报告.md；
6. 运行 verify_outputs.py 自检关键数字与勾稽关系。

运行（项目根目录下）：
    python3 04_项目成果/scripts/build_all.py
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SCRIPTS = Path(__file__).resolve().parent
DB = ROOT / "02_SQL练习" / "candy_distributor.db"
LOAD_DB = ROOT / "02_SQL练习" / "00_建库脚本" / "load_db.py"


def run(script: Path, args: list[str] | None = None) -> None:
    cmd = [sys.executable, *args, str(script)] if args else [sys.executable, str(script)]
    print(f"→ {script.name}")
    subprocess.run(cmd, check=True, cwd=ROOT)


def main() -> None:
    if not DB.exists():
        print("数据库不存在，先从原始 CSV 重建 …")
        subprocess.run([sys.executable, "-I", str(LOAD_DB)], check=True, cwd=ROOT)
    for name in ["export_tables.py", "build_charts.py", "build_excel.py", "build_report.py", "verify_outputs.py"]:
        run(SCRIPTS / name)
    print("\n全部完成：04_项目成果/ 已更新（tables / charts / Excel / 项目报告）。")


if __name__ == "__main__":
    main()
