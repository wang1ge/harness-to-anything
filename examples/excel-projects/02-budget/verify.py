#!/usr/bin/env python3
"""校验 02-budget 的产物：公式算出的值与 expected.json 一致，图表和条件格式落盘。"""
import json
import sys
import zipfile
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
ARTIFACT = HERE / "artifacts" / "budget-solution.xlsx"
EXPECTED = HERE / "data" / "expected.json"

CATEGORIES = ["餐饮", "交通", "住房", "娱乐", "购物", "医疗", "教育", "其他"]
failures = []


def check(name, want, got, tol=0.02):
    ok = abs(float(want) - float(got)) <= tol
    print(f"{'PASS' if ok else 'FAIL'}  {name}: want={want} got={got}")
    if not ok:
        failures.append(name)


def main():
    expected = json.loads(EXPECTED.read_text(encoding="utf-8"))
    wb = load_workbook(ARTIFACT, data_only=True)
    ws = wb["汇总"]

    for i, category in enumerate(CATEGORIES):
        check(f"类别 {category}", expected["by_category"][category], ws.cell(row=2 + i, column=2).value)

    check("总收入", expected["income_total"], ws["B11"].value)
    check("总支出", expected["expense_total"], ws["B12"].value)
    check("结余", expected["net"], ws["B13"].value)

    for i in range(12):
        month = f"2026-{i + 1:02d}"
        check(f"月份 {month}", expected["by_month"][month], ws.cell(row=2 + i, column=5).value)

    with zipfile.ZipFile(ARTIFACT) as z:
        charts = [
            n
            for n in z.namelist()
            if n.startswith("xl/charts/chart") and n.endswith(".xml")
        ]
        print(f"{'PASS' if len(charts) >= 2 else 'FAIL'}  图表数量: {len(charts)} (期望 >=2)")
        if len(charts) < 2:
            failures.append("charts")

    rules = sum(len(ws.conditional_formatting) for _ in ws.conditional_formatting)
    print(f"{'PASS' if rules >= 1 else 'FAIL'}  条件格式规则数: {rules} (期望 >=1)")
    if rules < 1:
        failures.append("condformat")

    print()
    if failures:
        print(f"校验失败：{len(failures)} 项 -> {failures}")
        return 1
    print("全部校验通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())