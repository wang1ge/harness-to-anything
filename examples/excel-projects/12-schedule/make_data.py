# -*- coding: utf-8 -*-
"""生成「项目排程」原始数据：100 个任务 + 负责人 + 开始日 + 工期（工作日）。

甘特图由排程表用条件格式（公式规则）着色，结束日 = WORKDAY(开始, 工期-1)。
"""
import datetime as dt
import json
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

random.seed(2026)
BASE = Path(__file__).resolve().parent
START = dt.date(2024, 3, 4)          # 周一
OWNERS = ["王磊", "李娜", "张伟", "陈静", "赵鹏"]
PHASES = ["需求", "设计", "开发", "测试", "上线"]
rows = []

for i in range(100):
    task = f"T{i + 1:03d}"
    phase = PHASES[i % 5]
    start = START + dt.timedelta(days=random.randint(0, 21))
    days = random.randint(2, 10)
    rows.append([task, OWNERS[i % 5], start, days, phase])

wb = Workbook()
ws = wb.active
ws.title = "数据"
ws.append(["任务", "负责人", "开始日", "工期(工作日)", "阶段"])
for r in rows:
    ws.append(r)
for col, width in {"A": 8, "B": 9, "C": 12, "D": 13, "E": 8}.items():
    ws.column_dimensions[col].width = width
for c in ws[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="DDEBF7")


def workday(start, n):
    """Excel WORKDAY 语义：从 start 往后数 n 个工作日（不含 start 当天）。"""
    d = start
    count = 0
    while count < n:
        d += dt.timedelta(days=1)
        if d.weekday() < 5:
            count += 1
    return d


expected = {
    "tasks": 100,
    # 每个任务的结束日（字符串），用于逐行校验
    "ends": [(workday(r[2], r[3])).isoformat() for r in rows],
    "byOwner": {o: sum(1 for r in rows if r[1] == o) for o in OWNERS},
    "avgDays": round(sum(r[3] for r in rows) / len(rows), 2),
    "startMin": min(r[2] for r in rows).isoformat(),
}
(BASE / "data" / "expected.json").write_text(
    json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")
wb.save(BASE / "data" / "schedule-raw.xlsx")
print("rows:", len(rows), "avgDays:", expected["avgDays"], "startMin:", expected["startMin"])