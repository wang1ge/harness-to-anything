"""Datacamp 项目⑨数据清理：造 100 行「脏」订单，生成清洗 recipe 与期望值。

脏数据设计：
- 10 行完全重复（按订单号去重后剩 90 行）
- 客户名大小写混乱、前后带空格
- 邮箱大写 + 前后空格
- 日期是文本，"2024/3/15" 与 "2024-03-15" 混用，另有 2 行写成 "未知"
- 金额是文本，"¥1,234.50" 与 "1234.5" 混用
"""

from __future__ import annotations

import json
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
DATA.mkdir(parents=True, exist_ok=True)
RECIPES = HERE / "recipes"
RECIPES.mkdir(parents=True, exist_ok=True)

random.seed(9)

REGIONS = ["华东", "华南", "华北", "西南", "东北"]
NAMES = ["alice chen", "bob li", "carol wang", "david zhao", "emma zhou",
         "frank sun", "grace wu", "henry xu", "ivy lin", "jack ma"]
HEADERS = ["订单号", "客户名", "邮箱", "下单日期", "金额", "备注", "地区"]


def one_order(i: int) -> list[str]:
    region = REGIONS[i % len(REGIONS)]
    name = NAMES[i % len(NAMES)]
    amount = round(random.uniform(50, 5000), 2)
    day = date(2024, 1, 1) + timedelta(days=i * 2 % 90)
    fmt = i % 2
    day_text = f"{day.year}/{day.month}/{day.day}" if fmt == 0 else day.strftime("%Y-%m-%d")
    if i in (7, 63):
        day_text = "未知"
    money = f"¥{amount:,.2f}" if i % 2 == 0 else f"{amount}"
    name_dirty = f"  {name if i % 3 else name.upper()}  "
    email = f"{name.split()[0].upper()}@Example.COM "
    return [f"ORD-{10000 + i}", name_dirty, email, day_text, money, "", region]


rows = [one_order(i) for i in range(90)]
dups = [list(rows[i]) for i in (3, 11, 19, 27, 35, 43, 51, 59, 67, 75)]
dirty = rows + dups
random.shuffle(dirty)

wb = Workbook()
ws = wb.active
ws.title = "原始"
ws.append(HEADERS)
for r in dirty:
    ws.append(r)
for col, width in {"A": 12, "B": 18, "C": 26, "D": 14, "E": 14, "F": 10, "G": 8}.items():
    ws.column_dimensions[col].width = width
ws.freeze_panes = "A2"
wb.save(DATA / "orders-raw.xlsx")

# 期望：按订单号去重（保留第一次出现），再清洗
seen: dict[str, list[str]] = {}
for r in dirty:
    seen.setdefault(r[0], r)
unique = list(seen.values())

clean = []
for r in unique:
    name = " ".join(w.capitalize() for w in r[1].split())
    email = r[2].strip().lower()
    try:
        d = r[3].replace("/", "-")
        y, m, dd = (int(x) for x in d.split("-"))
        value_date = date(y, m, dd)
    except ValueError:
        value_date = None
    money = float(r[4].replace("¥", "").replace(",", ""))
    clean.append({"order": r[0], "name": name, "email": email,
                  "date": value_date.isoformat() if value_date else None,
                  "amount": money, "region": r[6]})

bad = sum(1 for c in clean if c["date"] is None)
by_region = {k: round(sum(c["amount"] for c in clean if c["region"] == k), 2) for k in REGIONS}
expected = {
    "raw_rows": len(dirty),
    "unique": len(unique),
    "bad_dates": bad,
    "total": round(sum(c["amount"] for c in clean), 2),
    "byRegion": by_region,
    "first": clean[0],
    "ok": len(unique) - bad,
}

n = len(unique)
last = n + 1  # 原始/清洗 最后一行行号


def _op(op_name: str, **args):
    return {"op": f"excel.{op_name}", "args": args}


ops = [
    _op("open", path=str(DATA / "orders-raw.xlsx").replace("\\", "/")),
    _op("dedupe", range=f"原始!A1:G{len(dirty) + 1}", keys="A"),
    _op("sheet", action="add", name="清洗"),
    _op("sheet", action="select", name="清洗"),
    _op("write", range="A1:G1", values=[["订单号", "客户名", "邮箱", "下单日期", "金额", "校验", "地区"]]),
]

formulas = []
for i in range(2, last + 1):
    formulas.append([
        f"=原始!A{i}",
        f"=PROPER(TRIM(原始!B{i}))",
        f"=LOWER(TRIM(原始!C{i}))",
        f"=IFERROR(DATEVALUE(原始!D{i}),\"\")",
        f"=VALUE(SUBSTITUTE(SUBSTITUTE(原始!E{i},\"¥\",\"\"),\",\",\"\"))",
        f"=IF(D{i}=\"\",\"待核对\",\"OK\")",
        f"=TRIM(原始!G{i})",
    ])
ops.append(_op("write", range=f"A2:G{last}", values=formulas))

ops += [
    _op("format", range="A1:G1", bold=True, fill="#DDEBF7"),
    _op("format", range=f"D2:D{last}", number_format="yyyy-mm-dd"),
    _op("format", range=f"E2:E{last}", number_format="#,##0.00"),
    _op("condformat", range=f"F2:F{last}", rule="formula", formula='=$F2="待核对"', fill="#FFC7CE", color="#9C0006"),
    _op("width", autofit=False, widths={"A": 12, "B": 18, "C": 26, "D": 13, "E": 12, "F": 9, "G": 8}),
    _op("freeze", sheet="清洗", cell="A2"),
    _op("sheet", action="add", name="汇总"),
    _op("sheet", action="select", name="汇总"),
    _op("write", range="A1", values=[["订单数据汇总"]]),
    _op("write", range="A3:B3", values=[["地区", "金额"]]),
    _op("write", range="A4:A8", values=[[k] for k in REGIONS]),
    _op("write", range="B4:B8", values=[[f"=SUMIF(清洗!$G$2:$G${last},A{r},清洗!$E$2:$E${last})"] for r in range(4, 9)]),
    _op("write", range="D3:E3", values=[["校验状态", "行数"]]),
    _op("write", range="D4", values=[["OK"]]),
    _op("write", range="E4", values=[[f"=COUNTIF(清洗!$F$2:$F${last},\"OK\")"]]),
    _op("write", range="D5", values=[["待核对"]]),
    _op("write", range="E5", values=[[f"=COUNTIF(清洗!$F$2:$F${last},\"待核对\")"]]),
    _op("write", range="D6", values=[["总金额"]]),
    _op("write", range="E6", values=[[f"=SUM(清洗!$E$2:$E${last})"]]),
    _op("chart", name="地区金额", type="bar", range="A3:B8", at="A11", title="各地区订单金额"),
    _op("format", range="A1", bold=True, size=16, color="#1F4E78"),
    _op("format", range="A3:B3", bold=True),
    _op("format", range="D3:E3", bold=True),
    _op("format", range="B4:B8", number_format="#,##0.00"),
    _op("format", range="E6", number_format="#,##0.00"),
    _op("calc"),
    _op("save"),
]

(HERE / "recipes" / "09-cleaning.json").write_text(
    json.dumps({"purpose": "Datacamp 项目⑨数据清理：去重 + TRIM/PROPER/LOWER + 文本转日期金额 + 异常标记", "ops": ops},
               ensure_ascii=False, indent=2), encoding="utf-8")
(DATA / "expected.json").write_text(json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")
print("raw:", len(dirty), "unique:", n, "bad:", bad, "total:", expected["total"], "ops:", len(ops))