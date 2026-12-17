"""校验 08-survey 产出：回读数值、透视、图表、条件格式。"""

from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
BOOK = DATA / "survey-raw.xlsx"

expected = json.loads((DATA / "expected.json").read_text(encoding="utf-8"))
wb = load_workbook(BOOK, data_only=True)
ws = wb["分析"]

passed = failed = 0


def check(label: str, ok: bool, detail: str = ""):
    global passed, failed
    if ok:
        passed += 1
    else:
        failed += 1
        print(f"FAIL {label}  {detail}")


check("问卷数", ws["B3"].value == expected["rows"], f"{ws['B3'].value!r} vs {expected['rows']}")
check("平均满意度", abs((ws["D3"].value or 0) - expected["avgScore"]) < 0.01, f"{ws['D3'].value!r} vs {expected['avgScore']}")
check("平均远程天数", abs((ws["B4"].value or 0) - expected["avgRemote"]) < 0.01, f"{ws['B4'].value!r} vs {expected['avgRemote']}")
check("推荐率", abs((ws["D4"].value or 0) - expected["recommendRate"]) < 0.001, f"{ws['D4'].value!r} vs {expected['recommendRate']}")

check("部门透视表头", ws["A6"].value == "行标签" and "满意度" in str(ws["B6"].value), f"{ws['A6'].value!r}/{ws['B6'].value!r}")
dept_row = {}
for r in range(7, 12):
    label = str(ws.cell(row=r, column=1).value or "")
    dept_row[label] = ws.cell(row=r, column=2).value
for dept, stat in expected["deptStats"].items():
    value = dept_row.get(dept)
    check(f"{dept} 平均满意度", value is not None and abs(value - stat["avg"]) < 0.01, f"{value!r} vs {stat['avg']}")
check("部门透视共 5 行", len([d for d in dept_row if d]) == 5, str(list(dept_row)))

check("推荐分布表头", ws["D6"].value == "行标签" and "工号" in str(ws["E6"].value), f"{ws['D6'].value!r}/{ws['E6'].value!r}")
rec_row = {}
for r in range(7, 10):
    label = str(ws.cell(row=r, column=4).value or "")
    rec_row[label] = ws.cell(row=r, column=5).value
check("推荐 Y", rec_row.get("Y") == expected["recommend"]["Y"], f"{rec_row.get('Y')!r} vs {expected['recommend']['Y']}")
check("推荐 N", rec_row.get("N") == expected["recommend"]["N"], f"{rec_row.get('N')!r} vs {expected['recommend']['N']}")

for idx, n in enumerate(range(1, 6)):
    row = 6 + idx
    check(f"分布 {n} 分", ws.cell(row=row, column=11).value == expected["dist"][str(n)],
          f"{ws.cell(row=row, column=11).value!r} vs {expected['dist'][str(n)]}")

check("图表 3 张", len(ws._charts) == 3, str(len(ws._charts)))
check("条件格式", len(wb["问卷"].conditional_formatting) >= 1, str(len(wb["问卷"].conditional_formatting)))
check("冻结窗格", ws.freeze_panes == "A2", str(ws.freeze_panes))
print(f"\n{passed}/{passed + failed} 通过")
raise SystemExit(1 if failed else 0)