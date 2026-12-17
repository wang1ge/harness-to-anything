"""项目① 验收：把产物里的看板数字与 expected.json 逐项比对。"""
import json
import sys
import zipfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
ARTIFACT = ROOT / "artifacts" / "churn-dashboard.xlsx"
EXPECTED = json.loads((ROOT / "data" / "expected.json").read_text(encoding="utf-8"))

failures = []


def check(label, got, want, tol=1e-6):
    ok = got is not None and abs(float(got) - float(want)) <= tol
    print(f"{'PASS' if ok else 'FAIL'}  {label}: want={want} got={got}")
    if not ok:
        failures.append(label)


wb = load_workbook(ARTIFACT, data_only=True)
ws = wb["看板"]
data = wb["数据"]

# 地区表
for i, (region, v) in enumerate(EXPECTED["byRegion"].items(), start=2):
    check(f"地区 {region} 客户数", ws.cell(i, 2).value, v["customers"])
    check(f"地区 {region} 流失数", ws.cell(i, 3).value, v["churned"])
    check(f"地区 {region} 流失率", ws.cell(i, 4).value, v["churnRate"])
    check(f"地区 {region} 平均月费", ws.cell(i, 5).value, v["avgFee"], tol=0.01)

# 套餐表
for i, (plan, v) in enumerate(EXPECTED["byPlan"].items(), start=2):
    check(f"套餐 {plan} 流失率", ws.cell(i, 8).value, v["churnRate"])

# KPI
check("总客户", ws["K1"].value, EXPECTED["total"])
check("流失客户", ws["K2"].value, EXPECTED["churned"])
check("总流失率", ws["K3"].value, EXPECTED["churnRate"])

# 透视表 / 图表 / 筛选 / 冻结
with zipfile.ZipFile(ARTIFACT) as z:
    names = z.namelist()
    pivots = [n for n in names if n.startswith("xl/pivotTables/pivotTable") and n.endswith(".xml")]
    charts = [n for n in names if n.startswith("xl/charts/chart") and n.endswith(".xml")]
    print(f"{'PASS' if pivots else 'FAIL'}  透视表: {len(pivots)} 个")
    if not pivots:
        failures.append("pivot")
    print(f"{'PASS' if len(charts) >= 2 else 'FAIL'}  图表: {len(charts)} 个（期望 >=2）")
    if len(charts) < 2:
        failures.append("charts")

auto = data.auto_filter.ref
print(f"{'PASS' if auto == 'A1:G101' else 'FAIL'}  数据表自动筛选: {auto}")
if auto != "A1:G101":
    failures.append("autofilter")

panes = ws.freeze_panes
print(f"{'PASS' if panes == 'A2' else 'FAIL'}  看板冻结窗格: {panes}")
if panes != "A2":
    failures.append("freeze")

rules = list(ws.conditional_formatting)
print(f"{'PASS' if rules else 'FAIL'}  条件格式规则: {len(rules)} 组")
if not rules:
    failures.append("condformat")

if failures:
    print(f"\n校验失败：{len(failures)} 项 -> {failures}")
    sys.exit(1)
print("\n全部校验通过")