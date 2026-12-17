# -*- coding: utf-8 -*-
"""校验项目⑤动态图表产物。"""
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
BOOK = BASE / "artifacts" / "dynamic-solution.xlsx"
EXP = json.loads((BASE / "data" / "expected.json").read_text(encoding="utf-8"))

if not BOOK.exists():
    sys.exit(f"缺少产物 {BOOK}")

wb = load_workbook(BOOK, data_only=False)
passed = failed = 0


def check(name, ok, got=""):
    global passed, failed
    if ok:
        passed += 1
        print(f"[PASS] {name}")
    else:
        failed += 1
        print(f"[FAIL] {name}  →  {got}")


board = wb["看板"]
data = wb["数据"]
check("数据 100 行 × 3 列", data.max_row == 101 and data.max_column == 3, f"{data.max_row}x{data.max_column}")
check("看板 B2 默认值", board["B2"].value == 12, str(board["B2"].value))

dv = None
for v in board.data_validations.dataValidation:
    if "B2" in str(v.sqref):
        dv = v
options = []
if dv is not None and dv.type == "list" and dv.formula1:
    options = [s.strip('"') for s in dv.formula1.split(",")]
check("B2 是下拉框（销售额/利润）", options == ["销售额", "利润"], str(options))

check("辅助区表头", board["A5"].value == "周次" and board["B5"].value == "指标值",
      f"{board['A5'].value}/{board['B5'].value}")
check("辅助区 100 行", board.max_row >= 105, str(board.max_row))
check("A6 引用周次", str(board["A6"].value).replace(" ", "") == "=数据!A2", repr(board["A6"].value))
check("B6 按 B2 切换指标", "IF($B$2" in str(board["B6"].value) and "数据!B2" in str(board["B6"].value), repr(board["B6"].value))

charts = board._charts
check("折线图 1 张", len(charts) == 1, str(len(charts)))
if charts:
    fr = charts[0].series[0].val.numRef.f if charts[0].series and charts[0].series[0].val.numRef else ""
    check("图表数值区 B6:B105", "B6:B105" in str(fr).replace("$", ""), str(fr))
    cr = ""
    s0 = charts[0].series[0] if charts[0].series else None
    if s0 is not None and s0.cat is not None:
        cr = (s0.cat.numRef.f if s0.cat.numRef else "") or (s0.cat.strRef.f if s0.cat.strRef else "")
    check("图表分类区 A6:A105", "A6:A105" in str(cr).replace("$", ""), str(cr))
    check("图表类型折线", charts[0].__class__.__name__.startswith("Line"), charts[0].__class__.__name__)

print(f"\n{passed}/{passed + failed} 通过")
raise SystemExit(1 if failed else 0)