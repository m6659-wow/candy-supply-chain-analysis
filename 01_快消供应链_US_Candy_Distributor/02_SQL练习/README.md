# 02_SQL练习 使用说明

## 一、目录组织

```
02_SQL练习/
├── candy_distributor.db      # SQLite 数据库（由脚本生成，可随时重建）
├── 00_建库脚本/
│   └── load_db.py            # 只读原始 CSV → 生成数据库（不要手改数据库表结构）
├── 01_基础练习/              # 第 1 周：lesson01_xxx.sql ...
├── 02_多表练习/              # 第 2 周：lesson06_xxx.sql ...
├── 03_进阶分析/              # 第 3 周：窗口函数、利润、线路分析
└── 04_项目查询/              # 最终项目可复现的取数 SQL（按主题编号）
    ├── 01_整体经营指标.sql
    ├── 02_目标达成.sql
    ├── 03_产品与利润.sql
    ├── 04_工厂线路分析.sql
    └── 05_情景测算底表.sql
```

### SQL 文件命名与书写约定

- 文件名：`lessonNN_主题.sql`（练习）或 `NN_主题.sql`（项目查询）。
- 每个文件顶部写注释：目的、口径、假设、日期。
- 每条查询结尾加 `;`，查询之间空一行。
- 个人练习先自己写，保存在对应文件夹；错题留在原文件里用注释标注错误原因，不要直接覆盖。

## 二、数据库表（已加载）

数据库位置：`02_SQL练习/candy_distributor.db`

| 表名 | 行数 | 粒度 | 主键 |
|---|---|---|---|
| `sales` | 10,194 | 订单-产品明细行 | `row_id` |
| `products` | 15 | 产品 | `product_id` |
| `factories` | 5 | 工厂 | `factory` |
| `targets` | 3 | 事业部年度目标（2024） | `division` |
| `us_zips` | 33,787 | 美国邮编 | `zip` |

### sales（销售明细）

| 字段 | 原字段 | 说明 |
|---|---|---|
| `row_id` | Row ID | 行唯一编号 |
| `order_id` | Order ID | 订单编号（**不唯一**，同一编号可有多行明细） |
| `order_date` | Order Date | 订单日期，TEXT，`YYYY-MM-DD` |
| `ship_date` | Ship Date | 发货日期（**异常，暂不使用**） |
| `ship_mode` | Ship Mode | 运输方式 |
| `customer_id` | Customer ID | 客户编号，TEXT |
| `country` | Country/Region | 国家 |
| `city` | City | 城市 |
| `state` | State/Province | 州/省 |
| `postal_code` | Postal Code | 邮编，TEXT（保留前导 0） |
| `division` | Division | 事业部（销售表口径，有 6 行与产品表不一致） |
| `region` | Region | 销售大区 |
| `product_id` | Product ID | 产品编号 |
| `product_name` | Product Name | 产品名称 |
| `sales` | Sales | 该行销售额（美元） |
| `units` | Units | 该行件数 |
| `gross_profit` | Gross Profit | 毛利 = sales − cost |
| `cost` | Cost | 生产成本（不是物流成本） |

### products（产品主表）

| 字段 | 说明 |
|---|---|
| `product_id` | 产品编号 |
| `division` | 事业部（**项目统一以此为准**） |
| `product_name` | 产品名称 |
| `factory` | 生产工厂 |
| `unit_price` | 单价 |
| `unit_cost` | 单位成本 |

### factories（工厂）

`factory`（工厂名）、`latitude`（纬度）、`longitude`（经度）

### targets（目标）

`division`（事业部）、`target`（2024 年销售额目标，美元）

### us_zips（美国邮编地理表）

`zip`（邮编，TEXT）、`latitude`、`longitude`、`city`、`state_id`、`state_name`、`zcta`、`population`、`density` 等（其余字段保留原样，后续按需使用）。

## 三、如何运行 SQL

在项目根目录打开终端：

```bash
sqlite3 02_SQL练习/candy_distributor.db
```

进入后常用设置：

```sql
.headers on
.mode column
.width 20 12 12 12
.tables
.schema sales
```

退出：`.quit`。也可以把查询写进 `.sql` 文件后用：

```bash
sqlite3 02_SQL练习/candy_distributor.db < 02_SQL练习/01_基础练习/lesson01_xxx.sql
```

> 说明：`sales` 等表字段名用英文小写下划线；SQLite 对字段名大小写不敏感。日期以 `YYYY-MM-DD` 文本存储，可直接比较大小或配合 `strftime` 使用。
