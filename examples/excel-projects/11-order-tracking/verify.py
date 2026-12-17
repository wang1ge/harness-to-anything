"""校验 11-order-tracking 产出：KPI、状态汇总、条件格式、筛选、图表。"""

from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
BOOK = DATA / "orders-raw.xlsx"

expected = json.loads((DATA / "expected.json").read_text(encoding="utf-8"))
wb = load_workbook(BOOK, data_only=True)
ws = wb["跟踪"]

passed = failed = 0


def check(label: str, ok: bool, detail: str = ""):
    global passed, failed
    if ok:
        passed += 1
    else:
        failed += 1
        print(f"FAIL {label}  {detail}")


check("订单总数", ws["A3"].value == expected["rows"], f"{ws['A3'].value!r} vs {expected['rows']}")
check("逾期单数", ws["B3"].value == expected["lateCount"], f"{ws['B3'].value!r} vs {expected['lateCount']}")
check("逾期金额", abs((ws["C3"].value or 0) - expected["lateAmount"]) < 0.01, f"{ws['C3'].value!r} vs {expected['lateAmount']}")
check("总金额", abs((ws["D3"].value or 0) - expected["totalAmount"]) < 0.01, f"{ws['D3'].value!r} vs {expected['totalAmount']}")

for idx, status in enumerate(["已签收", "运输中", "已发货", "异常"]):
    row = 6 + idx
    check(f"状态 {status}", ws.cell(row=row, column=10).value == status and
          ws.cell(row=row, column=11).value == expected["byStatus"][status],
          f"{ws.cell(row=row, column=11).value!r} vs {expected['byStatus'][status]}")

# H 列公式与逾期天数（抽查前 10 行：手工按同一规则算）
from datetime import date, datetime

today = date.today()
raw = wb["订单"]
ok_rows = 0
for r in range(2, 12):
    order = raw.cell(row=r, column=1).value
    eta = raw.cell(row=r, column=4).value
    actual = raw.cell(row=r, column=5).value
    status = raw.cell(row=r, column=6).value
    eta_date = eta.date() if isinstance(eta, datetime) else eta
    if status == "已签收":
        want = max(0, (actual.date() - eta_date).days) if actual else 0
    else:
        want = max(0, (today - eta_date).days)
    got = ws.cell(row=r + 5, column=8).value
    if got == want:
        ok_rows += 1
check("逾期天数列（抽查 10 行）", ok_rows == 10, f"{ok_rows}/10")
formulas = load_workbook(BOOK, data_only=False)["跟踪"]
check("H 列是公式", str(formulas["H7"].value or "").startswith("=IF("), repr(formulas["H7"].value))

check("图表 2 张", len(ws._charts) == 2, str(len(ws._charts)))
rules = sum(len(cf.rules) for cf in ws.conditional_formatting)
check("条件格式 3 条", rules >= 3, str(rules))
check("自动筛选", ws.auto_filter.ref is not None and "A6:H106" in str(ws.auto_filter.ref), str(ws.auto_filter.ref))
print(f"\n{passed}/{passed + failed} 通过")
raise SystemExit(1 if failed else 0)