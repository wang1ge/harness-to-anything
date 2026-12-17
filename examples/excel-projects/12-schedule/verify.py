# -*- coding: utf-8 -*-
"""校验项目⑫排程产物。"""
import datetime as dt

from openpyxl.utils.datetime import from_excel
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
BOOK = BASE / "artifacts" / "schedule-solution.xlsx"
EXP = json.loads((BASE / "data" / "expected.json").read_text(encoding="utf-8"))

if not BOOK.exists():
    sys.exit(f"缺少产物 {BOOK}")

wb = load_workbook(BOOK, data_only=True)
passed = failed = 0


def check(name, ok, got=""):
    global passed, failed
    if ok:
        passed += 1
        print(f"[PASS] {name}")
    else:
        failed += 1
        print(f"[FAIL] {name}  →  {got}")


ws = wb["排程"]
check("排程 100 行", ws.max_row >= 104, str(ws.max_row))

bad = 0
for i, want in enumerate(EXP["ends"], start=5):
    v = ws.cell(row=i, column=3).value
    got = (v.date() if isinstance(v, dt.datetime) else from_excel(v).date()).isoformat()
    if got != want:
        bad += 1
check("结束日 = WORKDAY(开始, 工期-1)（100 行）", bad == 0, f"{bad} 行不符")

# 甘特表头：连续 30 天
hdr = []
for c in range(5, 5 + 30):
    v = ws.cell(row=4, column=c).value
    if isinstance(v, (int, float)):
        hdr.append(from_excel(v).date())
    elif isinstance(v, dt.datetime):
        hdr.append(v.date())
check("甘特表头 30 天连续", len(hdr) == 30 and all((hdr[i + 1] - hdr[i]).days == 1 for i in range(29)),
      f"{len(hdr)} 天")

rules = sum(len(cf.rules) for cf in ws.conditional_formatting)
check("甘特条件格式 ≥1 条", rules >= 1, str(rules))

check("任务总数", ws["B107"].value == EXP["tasks"], str(ws["B107"].value))
check("平均工期", abs((ws["B108"].value or 0) - EXP["avgDays"]) < 0.1, str(ws["B108"].value))

owner_ok = 0
for r in range(108, 113):
    name = ws.cell(row=r, column=4).value
    cnt = ws.cell(row=r, column=5).value
    if name in EXP["byOwner"] and cnt == EXP["byOwner"][name]:
        owner_ok += 1
check("负责人任务数", owner_ok == 5, f"{owner_ok}/5")

check("柱状图 1 张", len(ws._charts) >= 1, str(len(ws._charts)))
check("任务数合计", sum(EXP["byOwner"].values()) == 100, "")

print(f"\n{passed}/{passed + failed} 通过")
raise SystemExit(1 if failed else 0)