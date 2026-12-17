"""Datacamp 项目⑧员工调查分析：100 份问卷 → 部门满意度透视 + 推荐率 + 三张图。

数据：工号、部门、满意度(1-5)、远程天数、工龄、是否推荐(N/Y)。
"""

from __future__ import annotations

import json
import random
from pathlib import Path

from openpyxl import Workbook

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
RECIPES = HERE / "recipes"
DATA.mkdir(parents=True, exist_ok=True)
RECIPES.mkdir(parents=True, exist_ok=True)

random.seed(33)

DEPTS = ["研发部", "销售部", "市场部", "客服部", "财务部"]
rows = []
for i in range(100):
    dept = DEPTS[i % len(DEPTS)]
    score = random.choice([1, 2, 3, 3, 4, 4, 4, 5, 5]) if i % 7 else 2
    remote = random.choice([0, 0, 1, 1, 2, 2, 3, 4, 5])
    tenure = round(random.uniform(0.5, 12), 1)
    recommend = "Y" if score >= 4 else ("N" if score <= 2 else random.choice(["Y", "N"]))
    rows.append([f"E{1000 + i}", dept, score, remote, tenure, recommend])

wb = Workbook()
ws = wb.active
ws.title = "问卷"
ws.append(["工号", "部门", "满意度", "远程天数", "工龄", "是否推荐"])
for r in rows:
    ws.append(r)
for col, width in {"A": 9, "B": 9, "C": 9, "D": 9, "E": 8, "F": 9}.items():
    ws.column_dimensions[col].width = width
ws.freeze_panes = "A2"
wb.save(DATA / "survey-raw.xlsx")

by_dept = {}
for r in rows:
    by_dept.setdefault(r[1], []).append(r)

dept_stats = {}
for dept, items in by_dept.items():
    dept_stats[dept] = {
        "count": len(items),
        "avg": round(sum(x[2] for x in items) / len(items), 4),
        "avgRemote": round(sum(x[3] for x in items) / len(items), 4),
    }

dist = {n: sum(1 for r in rows if r[2] == n) for n in range(1, 6)}
recommend = {
    "Y": sum(1 for r in rows if r[5] == "Y"),
    "N": sum(1 for r in rows if r[5] == "N"),
}
expected = {
    "rows": len(rows),
    "deptStats": dept_stats,
    "dist": dist,
    "recommend": recommend,
    "avgScore": round(sum(r[2] for r in rows) / len(rows), 4),
    "avgRemote": round(sum(r[3] for r in rows) / len(rows), 4),
    "avgTenure": round(sum(r[4] for r in rows) / len(rows), 2),
    "recommendRate": round(recommend["Y"] / len(rows), 6),
}


def _op(op_name: str, **args):
    return {"op": f"excel.{op_name}", "args": args}


last = len(rows) + 1
ops = [
    _op("open", path=str(DATA / "survey-raw.xlsx").replace("\\", "/")),
    _op("sheet", action="add", name="分析"),
    _op("sheet", action="select", name="分析"),
    _op("write", range="A1", values=[["员工满意度分析"]]),
    _op("write", range="A2:D2", values=[["指标", "数值", "指标", "数值"]]),
    _op("write", range="A3", values=[["问卷数"]]),
    _op("write", range="B3", values=[[f"=COUNTA(问卷!A2:A{last})"]]),
    _op("write", range="C3", values=[["平均满意度"]]),
    _op("write", range="D3", values=[[f"=ROUND(AVERAGE(问卷!C2:C{last}),2)"]]),
    _op("write", range="A4", values=[["平均远程天数"]]),
    _op("write", range="B4", values=[[f"=ROUND(AVERAGE(问卷!D2:D{last}),2)"]]),
    _op("write", range="C4", values=[["推荐率"]]),
    _op("write", range="D4", values=[[f"=COUNTIF(问卷!F2:F{last},\"Y\")/B3"]]),
    _op("pivot", source=f"问卷!A1:F{last}", at="A6", rows=["部门"], values="满意度", agg="average", name="部门满意度"),
    _op("pivot", source=f"问卷!A1:F{last}", at="D6", rows=["是否推荐"], values="工号", agg="count", name="推荐分布"),
    # 满意度分布表（J 列，避开透视表）
    _op("write", range="J5:K5", values=[["满意度", "人数"]]),
    _op("write", range="J6:J10", values=[[f"{n} 分"] for n in range(1, 6)]),
    _op("write", range="K6:K10", values=[[f"=COUNTIF(问卷!$C$2:$C${last},{n})"] for n in range(1, 6)]),
    # 图表
    _op("chart", name="部门满意度", type="column", range="A6:B11", at="A14", title="各部门平均满意度"),
    _op("chart", name="推荐分布", type="pie", range="D6:E8", at="E14", title="是否推荐分布", byColumns=True),
    _op("chart", name="满意度分布", type="column", range="J5:K10", at="J14", title="满意度评分分布"),
    _op("format", range="A1", bold=True, size=16, color="#1F4E78"),
    _op("format", range="A2:D2", bold=True, bg="#DDEBF7"),
    _op("format", range="D4", number_format="0.0%"),
    _op("format", range="A3:A4", bold=True),
    _op("format", range="K6:K10", bold=True),
    # 条件格式用 sheet 参数指定目标表；`sheet select` 在本机没有真正切 ActiveSheet（见文档）
    _op("condformat", sheet="问卷", range=f"C2:C{last}", rule="less_equal", value="2", fill="#FFC7CE", color="#9C0006"),
    _op("width", autofit=False, widths={"A": 12, "B": 12, "C": 12, "D": 12, "J": 10, "K": 10}),
    _op("freeze", cell="A2"),
    _op("calc"),
    _op("save"),
]

(RECIPES / "08-survey.json").write_text(
    json.dumps({"purpose": "Datacamp 项目⑧员工调查：部门平均满意度透视 + 推荐率 + 分布图", "ops": ops},
               ensure_ascii=False, indent=2), encoding="utf-8")
(DATA / "expected.json").write_text(json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")
print("rows:", len(rows), "avgScore:", expected["avgScore"], "recommendRate:", expected["recommendRate"], "ops:", len(ops))
print("dept:", {k: v["avg"] for k, v in dept_stats.items()})