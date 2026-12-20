#!/usr/bin/env python3
"""
从 01_原始数据 的 CSV 只读加载数据，生成 SQLite 数据库 02_SQL练习/candy_distributor.db。

说明：
- 不修改任何原始 CSV。
- 字段统一改为小写下划线命名，便于写 SQL。
- 邮编、客户 ID 等字段按 TEXT 存储，避免丢失前导 0。
- 重复运行会先删除旧库再重建（只删本项目内的 candy_distributor.db）。

运行方式（在项目根目录）：
    python3 -I 02_SQL练习/00_建库脚本/load_db.py
"""
import csv
import os
import sqlite3

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
RAW = os.path.join(ROOT, "01_原始数据")
DB = os.path.join(ROOT, "02_SQL练习", "candy_distributor.db")


def read_csv(name):
    path = os.path.join(RAW, name)
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def num(v, cast=float):
    v = (v or "").strip()
    return None if v == "" else cast(v)


def build():
    if os.path.exists(DB):
        os.remove(DB)
    con = sqlite3.connect(DB)
    cur = con.cursor()

    cur.executescript(
        """
        CREATE TABLE factories (
            factory   TEXT PRIMARY KEY,
            latitude  REAL,
            longitude REAL
        );

        CREATE TABLE products (
            product_id   TEXT PRIMARY KEY,
            division     TEXT,
            product_name TEXT,
            factory      TEXT,
            unit_price   REAL,
            unit_cost    REAL
        );

        CREATE TABLE targets (
            division TEXT PRIMARY KEY,
            target   REAL
        );

        CREATE TABLE sales (
            row_id       INTEGER PRIMARY KEY,
            order_id     TEXT,
            order_date   TEXT,
            ship_date    TEXT,
            ship_mode    TEXT,
            customer_id  TEXT,
            country      TEXT,
            city         TEXT,
            state        TEXT,
            postal_code  TEXT,
            division     TEXT,
            region       TEXT,
            product_id   TEXT,
            product_name TEXT,
            sales        REAL,
            units        INTEGER,
            gross_profit REAL,
            cost         REAL
        );

        CREATE TABLE us_zips (
            zip              TEXT PRIMARY KEY,
            latitude         REAL,
            longitude        REAL,
            city             TEXT,
            state_id         TEXT,
            state_name       TEXT,
            zcta             TEXT,
            parent_zcta      TEXT,
            population       INTEGER,
            density          REAL,
            county_fips      TEXT,
            county_name      TEXT,
            county_weights   TEXT,
            county_names_all TEXT,
            county_fips_all  TEXT,
            imprecise        TEXT,
            military         TEXT,
            timezone         TEXT
        );
        """
    )

    rows = read_csv("Candy_Factories.csv")
    cur.executemany(
        "INSERT INTO factories VALUES (?,?,?)",
        [(r["Factory"], num(r["Latitude"]), num(r["Longitude"])) for r in rows],
    )

    rows = read_csv("Candy_Products.csv")
    cur.executemany(
        "INSERT INTO products VALUES (?,?,?,?,?,?)",
        [
            (
                r["Product ID"],
                r["Division"],
                r["Product Name"],
                r["Factory"],
                num(r["Unit Price"]),
                num(r["Unit Cost"]),
            )
            for r in rows
        ],
    )

    rows = read_csv("Candy_Targets.csv")
    cur.executemany(
        "INSERT INTO targets VALUES (?,?)",
        [(r["Division"], num(r["Target"])) for r in rows],
    )

    rows = read_csv("Candy_Sales.csv")
    cur.executemany(
        """INSERT INTO sales VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        [
            (
                int(r["Row ID"]),
                r["Order ID"],
                r["Order Date"],
                r["Ship Date"],
                r["Ship Mode"],
                r["Customer ID"],
                r["Country/Region"],
                r["City"],
                r["State/Province"],
                r["Postal Code"],
                r["Division"],
                r["Region"],
                r["Product ID"],
                r["Product Name"],
                num(r["Sales"]),
                num(r["Units"], int),
                num(r["Gross Profit"]),
                num(r["Cost"]),
            )
            for r in rows
        ],
    )

    rows = read_csv("uszips.csv")
    cur.executemany(
        "INSERT INTO us_zips VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        [
            (
                r["zip"],
                num(r["lat"]),
                num(r["lng"]),
                r["city"],
                r["state_id"],
                r["state_name"],
                r["zcta"],
                r["parent_zcta"] or None,
                num(r["population"], int),
                num(r["density"]),
                r["county_fips"] or None,
                r["county_name"] or None,
                r["county_weights"] or None,
                r["county_names_all"] or None,
                r["county_fips_all"] or None,
                r["imprecise"],
                r["military"],
                r["timezone"],
            )
            for r in rows
        ],
    )

    cur.executescript(
        """
        CREATE INDEX idx_sales_product  ON sales(product_id);
        CREATE INDEX idx_sales_date     ON sales(order_date);
        CREATE INDEX idx_sales_zip      ON sales(postal_code);
        CREATE INDEX idx_sales_order    ON sales(order_id);
        CREATE INDEX idx_sales_division ON sales(division);
        CREATE INDEX idx_sales_state    ON sales(state);
        """
    )
    con.commit()

    for t in ["sales", "products", "factories", "targets", "us_zips"]:
        n = cur.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
        print(f"{t}: {n} 行")
    con.close()
    print("数据库已生成：", DB)


if __name__ == "__main__":
    build()
