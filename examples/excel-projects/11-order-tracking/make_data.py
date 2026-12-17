"""Datacamp 项目⑪订单跟踪：100 笔订单 → 逾期判定 + 状态看板 + 三色预警。

数据：订单号、客户、下单日期、预计到达、实际到达、状态、金额。
"""

from __future__ import annotations

import datetime as dt
import json
import random
from pathlib import Path

from openpyxl import Workbook

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
RECIPES = HERE / "recipes"
DATA.mkdir(parents=True, exist_ok=True)
RECIPES.mkdir(parents=True, exist_ok=True)

random.seed(41)

CUSTOMERS = [f"客户{i:03d}" for i in range(1, 41)]
STATUS = ["已签收", "运输中", "已发货", "异常"]
TODAY = dt.date.today()

rows = []
for i in range(100):
    order = f"SO{20240001 + i}"
    customer = CUSTOMERS[i % len(CUSTOMERS)]
    placed = TODAY - dt.timedelta(days=random.randint(1, 60))
    status = "异常" if i % 23 == 0 else STATUS[i % 3]
    if status == "已签收":
        actual = TODAY - dt.timedelta(days=random.randint(0, 20))
        eta = actual - dt.timedelta(days=random.choice([-1, 0, 0, 0, 1, 2, 4]))
    else:
        actual = None
        if status == "异常":
            eta = TODAY - dt.timedelta(days=random.randint(1, 12))
        else:
            # 运输中/已发货：预计到达分布在今天前后，制造少量逾期
            eta = TODAY + dt.timedelta(days=random.randint(-3, 10))
    amount = round(random.uniform(88, 6800), 2)
    rows.append([order, customer, placed, eta, actual, status, amount])

wb = Workbook()
ws = wb.active
ws.title = "订单"
ws.append(["订单号", "客户", "下单日期", "预计到达", "实际到达", "状态", "金额"])
for r in rows:
    ws.append(r)
for col, width in {"A": 11, "B": 10, "C": 11, "D": 11, "E": 11, "F": 10, "G": 10}.items():
    ws.column_dimensions[col].width = width
ws.freeze_panes = "A2"
wb.save(DATA / "orders-raw.xlsx")


def late_days(row):
    if row[5] == "已签收" and row[4] is not None:
        return max(0, (row[4] - row[3]).days)
    if row[5] != "已签收" and TODAY > row[3]:
        return (TODAY - row[3]).days
    return 0


def risk(row):
    d = late_days(row)
    if row[5] == "已签收":
        return "准时" if d == 0 else f"晚 {d} 天"
    if d > 0:
        return f"逾期 {d} 天"
    return "在途"


by_status = {}
for r in rows:
    by_status[r[5]] = by_status.get(r[5], 0) + 1
late_count = sum(1 for r in rows if late_days(r) > 0)
late_amount = round(sum(r[6] for r in rows if late_days(r) > 0), 2)
risk_dist = {"准时": 0, "晚到": 0, "在途": 0, "逾期": 0}
for r in rows:
    d = late_days(r)
    if r[5] == "已签收":
        key = "准时" if d == 0 else "晚到"
    else:
        key = "逾期" if d > 0 else "在途"
    risk_dist[key] += 1

expected = {
    "rows": len(rows),
    "byStatus": by_status,
    "lateCount": late_count,
    "lateAmount": late_amount,
    "totalAmount": round(sum(r[6] for r in rows), 2),
    "riskDist": risk_dist,
}


def _op(op_name: str, **args):
    return {"op": f"excel.{op_name}", "args": args}


last = len(rows) + 1
ops = [
    _op("open", path=str(DATA / "orders-raw.xlsx").replace("\\", "/")),
    _op("sheet", action="add", name="跟踪"),
    _op("sheet", action="select", name="跟踪"),
    _op("write", range="A1", values=[["订单交付跟踪"]]),
    _op("write", range="A2:D2", values=[["订单总数", "逾期单数", "逾期金额", "总金额"]]),
    _op("write", range="A3:D3", values=[[
        f"=COUNTA(订单!A2:A{last})",
        "=COUNTIF(跟踪!H7:H106,\">0\")",
        "=SUMIF(跟踪!H7:H106,\">0\",跟踪!G7:G106)",
        f"=SUM(订单!G2:G{last})",
    ]]),
    # 明细：把原始表搬过来 + 逾期天数 + 风险标签
    _op("write", range="A6:H6", values=[["订单号", "客户", "下单日期", "预计到达", "实际到达", "状态", "金额", "逾期天数"]]),
    _op("write", range="A7:A106", values=[[f"=订单!A{r}"] for r in range(2, last + 1)]),
    _op("write", range="B7:B106", values=[[f"=订单!B{r}"] for r in range(2, last + 1)]),
    _op("write", range="C7:C106", values=[[f"=订单!C{r}"] for r in range(2, last + 1)]),
    _op("write", range="D7:D106", values=[[f"=订单!D{r}"] for r in range(2, last + 1)]),
    _op("write", range="E7:E106", values=[[f"=订单!E{r}"] for r in range(2, last + 1)]),
    _op("write", range="F7:F106", values=[[f"=订单!F{r}"] for r in range(2, last + 1)]),
    _op("write", range="G7:G106", values=[[f"=订单!G{r}"] for r in range(2, last + 1)]),
    _op("write", range="H7:H106", values=[[f'=IF(F{r}="已签收",MAX(0,E{r}-D{r}),MAX(0,TODAY()-D{r}))'] for r in range(7, 107)]),
    # 状态汇总
    _op("write", range="J5:K5", values=[["状态", "数量"]]),
    _op("write", range="J6:J9", values=[["已签收"], ["运输中"], ["已发货"], ["异常"]]),
    _op("write", range="K6:K9", values=[[f"=COUNTIF($F$7:$F$106,J6)"], [f"=COUNTIF($F$7:$F$106,J7)"],
                                        [f"=COUNTIF($F$7:$F$106,J8)"], [f"=COUNTIF($F$7:$F$106,J9)"]]),
    # 图表
    _op("chart", name="状态分布", type="pie", range="J5:K9", at="J12", title="订单状态分布", byColumns=True),
    _op("chart", name="逾期金额", type="column", range="A2:B3", at="A110", title="总单数 vs 逾期单数"),
    # 格式
    _op("format", range="A1", bold=True, size=16, color="#1F4E78"),
    _op("format", range="A2:D2", bold=True, bg="#DDEBF7"),
    _op("format", range="A6:H6", bold=True, bg="#DDEBF7"),
    _op("format", range="D3", number_format="#,##0.00"),
    _op("format", range="A3:B3", number_format="0"),
    _op("format", range="C3:D3", number_format="#,##0.00"),
    _op("format", range="G7:G106", number_format="#,##0.00"),
    # 三色预警：签收=绿、逾期=红、异常=橙（同类条件格式要分开加）
    _op("condformat", sheet="跟踪", range="F7:F106", rule="equal", value="已签收", fill="#C6EFCE", color="#006100"),
    _op("condformat", sheet="跟踪", range="F7:F106", rule="equal", value="异常", fill="#FFEB9C", color="#9C6500"),
    _op("condformat", sheet="跟踪", range="H7:H106", rule="greater", value="0", fill="#FFC7CE", color="#9C0006"),
    _op("filter", sheet="跟踪", range="A6:H106", field="6", criteria="运输中"),
    _op("width", sheet="跟踪", autofit=False, widths={"A": 11, "B": 10, "C": 11, "D": 11, "E": 11, "F": 10, "G": 11, "H": 10, "J": 10, "K": 10}),
    _op("calc"),
    _op("save"),
]

(RECIPES / "11-order-tracking.json").write_text(
    json.dumps({"purpose": "Datacamp 项目⑪订单跟踪：逾期判定 + 状态看板 + 三色预警", "ops": ops},
               ensure_ascii=False, indent=2), encoding="utf-8")
(DATA / "expected.json").write_text(json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")
print("rows:", len(rows), "lateCount:", late_count, "lateAmount:", late_amount, "ops:", len(ops))
print("byStatus:", by_status)
