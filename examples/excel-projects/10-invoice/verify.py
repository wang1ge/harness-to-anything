# -*- coding: utf-8 -*-
"""校验项目⑩发票产物：明细 / 合计 / 合并 / 下拉 / PDF。"""
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
BOOK = BASE / "artifacts" / "invoice-solution.xlsx"
PDF = BASE / "artifacts" / "invoice-INV-2024-001.pdf"
EXP = json.loads((BASE / "data" / "expected.json").read_text(encoding="utf-8"))

if not BOOK.exists():
    sys.exit(f"缺少产物 {BOOK}")
if not PDF.exists():
    sys.exit(f"缺少产物 {PDF}")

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


ws = wb["发票"]
first = EXP["first"]

check("发票号默认 001", ws["B2"].value == first["no"], str(ws["B2"].value))
check("客户 VLOOKUP", ws["B3"].value == first["customer"], str(ws["B3"].value))
check("日期 VLOOKUP", str(ws["B4"].value)[:10] == "2024-03-01", str(ws["B4"].value))

rows = [[ws.cell(row=r, column=c).value for c in range(1, 6)] for r in range(7, 17)]
check("明细 10 行都有品名", all(r[1] for r in rows), str([r[1] for r in rows].count(None)))
check("金额 = 数量 × 单价", all(abs((r[4] or 0) - (r[2] or 0) * (r[3] or 0)) < 1e-6 for r in rows))

check("小计", abs((ws["E19"].value or 0) - first["subtotal"]) < 0.01, str(ws["E19"].value))
check("税额 13%", abs((ws["E20"].value or 0) - first["tax"]) < 0.01, str(ws["E20"].value))
check("价税合计", abs((ws["E21"].value or 0) - first["total"]) < 0.01, str(ws["E21"].value))

check("标题已合并", "A1:E1" in {str(m) for m in ws.merged_cells.ranges})
check("下拉列表存在", len(ws.data_validations.dataValidation) >= 1)

pdf = PDF.read_bytes()
check("PDF 是合法文件", pdf.startswith(b"%PDF-") and pdf.rstrip().endswith(b"%%EOF") and len(pdf) > 20000, f"{len(pdf)}B")

print(f"\n{passed}/{passed + failed} 通过")
raise SystemExit(1 if failed else 0)