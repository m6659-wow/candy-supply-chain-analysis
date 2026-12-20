#!/usr/bin/env python3
"""
export_tables.py —— 运行 02_SQL练习/04_项目查询/*.sql，把结果导出为 CSV。

约定：
- SQL 文件里以 `-- @export 文件名.csv` 标记紧随其后那条 SELECT 的输出文件名。
- 只读 candy_distributor.db；不会修改数据库。
- 输出目录：04_项目成果/tables/（UTF-8 with BOM，方便 Excel 直接打开中文 CSV）。

运行：
    python3 04_项目成果/scripts/export_tables.py
"""
from __future__ import annotations

import csv
import re
import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SQL_DIR = ROOT / "02_SQL练习" / "04_项目查询"
DB_PATH = ROOT / "02_SQL练习" / "candy_distributor.db"
OUT_DIR = ROOT / "04_项目成果" / "tables"

EXPORT_RE = re.compile(r"--\s*@export\s+(\S+\.csv)\s*$")


def split_statements(text: str) -> list[tuple[str | None, str]]:
    """按行尾分号把 SQL 文件拆成语句，并带上最近的 @export 名称。"""
    statements: list[tuple[str | None, str]] = []
    buf: list[str] = []
    export: str | None = None
    for line in text.splitlines():
        m = EXPORT_RE.search(line)
        if m:
            export = m.group(1)
        buf.append(line)
        if line.rstrip().endswith(";"):
            statements.append((export, "\n".join(buf)))
            buf, export = [], None
    leftover = "\n".join(buf).strip()
    if leftover and not all(
        (not ln.strip()) or ln.strip().startswith("--") for ln in buf
    ):
        raise ValueError(f"SQL 文件末尾有不完整语句：{leftover[:80]}")
    return statements


def export_all() -> list[Path]:
    if not DB_PATH.exists():
        raise FileNotFoundError(
            f"数据库不存在：{DB_PATH}\n请先运行：python3 -I 02_SQL练习/00_建库脚本/load_db.py"
        )
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    sql_files = sorted(SQL_DIR.glob("*.sql"))
    if not sql_files:
        raise FileNotFoundError(f"未找到项目 SQL：{SQL_DIR}")

    con = sqlite3.connect(DB_PATH)
    written: list[Path] = []
    try:
        for sql_file in sql_files:
            statements = split_statements(sql_file.read_text(encoding="utf-8"))
            for export_name, stmt in statements:
                cur = con.execute(stmt)
                if export_name and cur.description:
                    cols = [d[0] for d in cur.description]
                    rows = cur.fetchall()
                    out_path = OUT_DIR / export_name
                    with out_path.open("w", newline="", encoding="utf-8-sig") as f:
                        w = csv.writer(f)
                        w.writerow(cols)
                        w.writerows(rows)
                    written.append(out_path)
                    print(f"  ✓ {export_name:<28} {len(rows):>3} 行  ← {sql_file.name}")
                cur.close()
    finally:
        con.close()
    return written


if __name__ == "__main__":
    print("运行项目 SQL 并导出 tables/ …")
    files = export_all()
    print(f"完成：共导出 {len(files)} 张表到 {OUT_DIR.relative_to(ROOT)}")
    if len(files) == 0:
        sys.exit(1)
