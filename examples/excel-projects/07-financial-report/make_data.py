"""Datacamp 项目⑦财务报表：100 笔交易 → 月度损益表 + 年度汇总。

数据：日期、类型（收入/成本/费用）、科目、部门、金额。
报表：12 个月 ×（收入、成本、毛利、费用、净利、净利率）+ 合计列，全部用 SUMIFS 汇总。
"""

from __future__ import annotations

import json
import random
from datetime import date
from pathlib import Path

from openpyxl import Workbook

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
RECIPES = HERE / "recipes"
DATA.mkdir(parents=True, exist_ok=True)
RECIPES.mkdir(parents=True, exist_ok=True)

random.seed(21)

REVENUE = ["产品收入", "服务收入", "订阅收入"]
COST = ["采购成本", "人力成本"]
EXPENSE = ["市场费用", "行政费用", "研发费用"]
DEPTS = ["销售部", "产品部", "技术部", "运营部"]

rows: list[list] = []
for i in range(100):
    month = i % 12 + 1
    day = date(2024, month, 1 + (i * 7) % 27)
    kind = "收入" if i % 2 == 0 else ("成本" if i % 5 == 0 else "费用")
    subject = random.choice({"收入": REVENUE, "成本": COST, "费用": EXPENSE}[kind])
    amount = round(random.uniform(20000, 90000) if kind == "收入" else random.uniform(5000, 40000), 2)
    rows.append([day.isoformat(), kind, subject, random.choice(DEPTS), amount])

wb = Workbook()
ws = wb.active
ws.title = "数据"
ws.append(["日期", "类型", "科目", "部门", "金额"])
for r in rows:
    ws.append([date.fromisoformat(r[0]), r[1], r[2], r[3], r[4]])
for col, width in {"A": 12, "B": 8, "C": 12, "D": 10, "E": 12}.items():
    ws.column_dimensions[col].width = width
ws.freeze_panes = "A2"
wb.save(DATA / "ledger-raw.xlsx")

months = [f"2024-{m:02d}" for m in range(1, 13)]
agg = {m: {"收入": 0.0, "成本": 0.0, "费用": 0.0} for m in months}
for r in rows:
    agg[r[0][:7]][r[1]] += r[4]

expected = {
    "rows": len(rows),
    "byMonth": {m: {k: round(v, 2) for k, v in vals.items()} for m, vals in agg.items()},
    "totalRevenue": round(sum(v["收入"] for v in agg.values()), 2),
    "totalCost": round(sum(v["成本"] for v in agg.values()), 2),
    "totalExpense": round(sum(v["费用"] for v in agg.values()), 2),
}
expected["totalProfit"] = round(expected["totalRevenue"] - expected["totalCost"] - expected["totalExpense"], 2)
expected["margin"] = round(expected["totalProfit"] / expected["totalRevenue"], 6)


def _op(op_name: str, **args):
    return {"op": f"excel.{op_name}", "args": args}


last = len(rows) + 1
D = "数据!"
MONEY = f"{D}$E$2:$E${last}"
TYPE = f"{D}$B$2:$B${last}"
DATES = f"{D}$A$2:$A${last}"


def sumifs(letter: str, kind: str) -> str:
    return (f"=SUMIFS({MONEY},{TYPE},\"{kind}\",{DATES},\">=\"&{letter}$3,"
            f"{DATES},\"<\"&EDATE({letter}$3,1))")


ops = [
    _op("open", path=str(DATA / "ledger-raw.xlsx").replace("\\", "/")),
    _op("sheet", action="add", name="损益表"),
    _op("sheet", action="select", name="损益表"),
    _op("write", range="A1", values=[["2024 年度损益表"]]),
    _op("write", range="A3:N3", values=[["项目"] + [f"m{n}" for n in range(1, 13)] + ["合计"]]),
    _op("write", range="B3:M3", values=[[f"=DATE(2024,{n},1)" for n in range(1, 13)]]),
    _op("format", range="B3:M3", number_format="m月"),
    _op("write", range="A4:A9", values=[["收入"], ["成本"], ["毛利"], ["费用"], ["净利"], ["净利率"]]),
]

LETTERS = "BCDEFGHIJKLM"
for letter in LETTERS:
    ops += [
        _op("write", range=f"{letter}4", values=[[sumifs(letter, "收入")]]),
        _op("write", range=f"{letter}5", values=[[sumifs(letter, "成本")]]),
        _op("write", range=f"{letter}6", values=[[f"={letter}4-{letter}5"]]),
        _op("write", range=f"{letter}7", values=[[sumifs(letter, "费用")]]),
        _op("write", range=f"{letter}8", values=[[f"={letter}6-{letter}7"]]),
        _op("write", range=f"{letter}9", values=[[f"=IFERROR({letter}8/{letter}4,0)"]]),
    ]

for row in range(4, 9):
    ops.append(_op("write", range=f"N{row}", values=[[f"=SUM(B{row}:M{row})"]]))
ops.append(_op("write", range="N9", values=[["=IFERROR(N8/N4,0)"]]))

ops += [
    _op("format", range="A1:N1", bold=True, size=16, color="#1F4E78"),
    _op("format", range="A3:N9", border="thin"),
    _op("format", range="A3:N3", bold=True, bg="#DDEBF7", align="center"),
    _op("format", range="A4:A9", bold=True),
    _op("format", range="A8:N9", bold=True, bg="#FFF2CC"),
    _op("format", range="B4:N8", number_format="#,##0.00"),
    _op("format", range="B9:N9", number_format="0.0%"),
    _op("width", autofit=False, widths={"A": 10, **{c: 8 for c in "BCDEFGHIJKLM"}, "N": 12}),
    _op("write", range="A11", values=[["年度汇总"]]),
    _op("write", range="A12:B12", values=[["指标", "金额"]]),
    _op("write", range="A13:A17", values=[["总收入"], ["总成本"], ["总费用"], ["净利润"], ["净利率"]]),
    _op("write", range="B13", values=[["=N4"]]),
    _op("write", range="B14", values=[["=N5"]]),
    _op("write", range="B15", values=[["=N7"]]),
    _op("write", range="B16", values=[["=N8"]]),
    _op("write", range="B17", values=[["=N9"]]),
    _op("format", range="A12:B17", border="thin"),
    _op("format", range="B13:B16", number_format="#,##0.00"),
    _op("format", range="B17", number_format="0.0%"),
    _op("format", range="A12:B12", bold=True, bg="#DDEBF7"),
    _op("chart", name="净利趋势", type="line", range="B8:M8", at="D11", title="月度净利润趋势", byColumns=True),
    _op("calc"),
    _op("save"),
]

(RECIPES / "07-financial-report.json").write_text(
    json.dumps({"purpose": "Datacamp 项目⑦财务报表：SUMIFS 月度损益 + 合计 + 年度汇总", "ops": ops},
               ensure_ascii=False, indent=2), encoding="utf-8")
(DATA / "expected.json").write_text(json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")
print("rows:", len(rows), "revenue:", expected["totalRevenue"], "profit:", expected["totalProfit"], "ops:", len(ops))