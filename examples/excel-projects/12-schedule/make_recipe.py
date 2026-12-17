# -*- coding: utf-8 -*-
"""项目⑫ 项目排程：WORKDAY 结束日 + 21~30 天甘特（条件格式公式）+ 负责人统计。"""
import json
from pathlib import Path

BASE = Path(__file__).resolve().parent
DAYS = 30   # E..AH


def col(i: int) -> str:
    """1 → A"""
    s = ""
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


first = col(5)                 # E
last = col(5 + DAYS - 1)       # AH

ops = [
    {"op": "excel.open", "args": {"path": str((BASE / "data" / "schedule-raw.xlsx").as_posix())}},
    {"op": "excel.sheet", "args": {"action": "add", "name": "排程"}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": "A1", "values": [["2024 春季迭代排程（甘特）"]]}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": "A4:E4",
        "values": [["任务", "开始", "结束", "工期", "负责人"]]}},
    # 排程表：任务/开始/结束/工期/负责人
    {"op": "excel.write", "args": {"sheet": "排程", "range": "A5:A104",
        "values": [[f"=数据!A{i}"] for i in range(2, 102)]}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": "B5:B104",
        "values": [[f"=数据!C{i}"] for i in range(2, 102)]}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": "C5:C104",
        "values": [[f"=WORKDAY(B{i},D{i})"] for i in range(5, 105)]}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": "D5:D104",
        "values": [[f"=数据!D{i}"] for i in range(2, 102)]}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": "E5:E104",
        "values": [[f"=数据!B{i}"] for i in range(2, 102)]}},
    # 甘特日期表头：从最早开始日连续排 30 天
    {"op": "excel.write", "args": {"sheet": "排程", "range": f"{first}4",
        "values": [["=MIN(数据!C2:C101)"]]}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": f"{col(6)}4:{last}4",
        "values": [[f"={col(i - 1)}4+1" for i in range(6, 5 + DAYS)]]}},
    # 甘特着色：日期落在 [开始, 结束] 内就填绿色
    {"op": "excel.condformat", "args": {"sheet": "排程", "range": f"{first}5:{last}104",
        "rule": "formula", "formula": f"=AND({first}$4>=$B5,{first}$4<=$C5)", "fill": "#C6E0B4"}},
    # KPI
    {"op": "excel.write", "args": {"sheet": "排程", "range": "A107:A109",
        "values": [["任务总数"], ["平均工期(工作日)"], ["最早开始"]]}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": "B107:B109",
        "values": [["=COUNTA(A5:A104)"], ["=ROUND(AVERAGE(D5:D104),1)"], [f"=MIN(数据!C2:C101)"]]}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": "D107:D112",
        "values": [["负责人"], ["王磊"], ["李娜"], ["张伟"], ["陈静"], ["赵鹏"]]}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": "E108:E112",
        "values": [[f"=COUNTIF($E$5:$E$104,D{i})"] for i in range(108, 113)]}},
    {"op": "excel.write", "args": {"sheet": "排程", "range": "F107",
        "values": [["每人任务数"]]}},
    {"op": "excel.chart", "args": {"sheet": "排程", "name": "负责人负载", "type": "bar",
        "range": "D107:E111", "at": "A114", "title": "负责人任务数"}},
    {"op": "excel.format", "args": {"sheet": "排程", "range": "A1", "bold": True, "size": 14}},
    {"op": "excel.format", "args": {"sheet": "排程", "range": "A4:E4", "bold": True}},
    {"op": "excel.format", "args": {"sheet": "排程", "range": "B109", "number_format": "yyyy-mm-dd"}},
    {"op": "excel.width", "args": {"sheet": "排程", "autofit": False,
        "widths": {"A": 10, "B": 11, "C": 11, "D": 9, "E": 9}}},
    {"op": "excel.calc", "args": {"full": True}},
    {"op": "excel.save", "args": {"path": str((BASE / "artifacts" / "schedule-solution.xlsx").as_posix()), "overwrite": True}},
]

(BASE / "recipes" / "12-schedule.json").write_text(
    json.dumps({"purpose": "项目排程：WORKDAY + 甘特条件格式 + 负责人统计", "ops": ops},
               ensure_ascii=False, indent=2), encoding="utf-8")
print("ops:", len(ops))