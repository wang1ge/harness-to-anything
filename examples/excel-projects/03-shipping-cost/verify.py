# -*- coding: utf-8 -*-
"""校验项目③运费计算器产物。"""
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
BOOK = BASE / "artifacts" / "shipping-solution.xlsx"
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


res = wb["运费结果"]
check("结果表 100 行", res.max_row == 101, str(res.max_row))

# 计费重量与运费逐行对照（公式值）
bad = 0
for i, (cw, fee) in enumerate(zip(EXP["chargeWeight"], EXP["fees"]), start=2):
    if abs((res.cell(row=i, column=4).value or -1) - cw) > 0.02:
        bad += 1
    if abs((res.cell(row=i, column=7).value or -1) - fee) > 0.05:
        bad += 1
check("逐行计费重/总费用", bad == 0, f"{bad} 处不符")

total = sum((res.cell(row=i, column=7).value or 0) for i in range(2, 102))
check("100 行总费用合计", abs(total - EXP["totalFee"]) < 0.1, f"{total} vs {EXP['totalFee']}")

# 统计表
st = wb["统计"]
for r, (method, exp) in enumerate(EXP["byMethod"].items(), start=3):
    count = st.cell(row=r, column=2).value
    amount = st.cell(row=r, column=3).value
    avg = st.cell(row=r, column=4).value
    check(f"{method} 单数", count == exp["count"], f"{count} vs {exp['count']}")
    check(f"{method} 总费用", amount is not None and abs(amount - exp["amount"]) < 0.05, f"{amount} vs {exp['amount']}")
    check(f"{method} 客单价", avg is not None and abs(avg - round(exp["amount"] / exp["count"], 2)) < 0.05, f"{avg}")

check("柱状图 1 张", len(st._charts) >= 1, str(len(st._charts)))
check("饼图 1 张", any(c.__class__.__name__ == "PieChart" for c in st._charts), "")

print(f"\n{passed}/{passed + failed} 通过")
raise SystemExit(1 if failed else 0)