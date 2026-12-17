"""校验项目 06 库存管理仪表板。需要 Excel 已保存过（有缓存值）。"""
import json, sys
from pathlib import Path
from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
BOOK = HERE / "data" / "inventory-raw.xlsx"
EXP = json.loads((HERE / "data" / "expected.json").read_text(encoding="utf-8"))
fails = []

def check(name, want, got, tol=0.01):
    if isinstance(want, (int, float)) and isinstance(got, (int, float)):
        ok = abs(float(want) - float(got)) <= tol
    else:
        ok = want == got
    print(("PASS " if ok else "FAIL ") + f"{name}: want={want!r} got={got!r}")
    if not ok:
        fails.append(name)

book = load_workbook(BOOK, data_only=True)
ws = book["看板"]
check("商品总数", EXP["total"], ws["A3"].value)
check("需补货", EXP["needReorder"], ws["A4"].value)
check("偏低", EXP["low"], ws["A5"].value)
check("正常", EXP["normal"], ws["A6"].value)
check("库存总值", EXP["totalValue"], ws["A7"].value)
for i, (cat, d) in enumerate(EXP["byCategory"].items()):
    row = 3 + i
    check(f"分类 {cat} 名称", cat, ws.cell(row, 7).value)
    check(f"分类 {cat} 商品数", d["count"], ws.cell(row, 8).value)
    check(f"分类 {cat} 金额", d["value"], ws.cell(row, 9).value)
for i, name in enumerate(["补货", "偏低", "正常"]):
    check(f"状态 {name}", EXP[{"补货": "needReorder", "偏低": "low", "正常": "normal"}[name]], ws.cell(3 + i, 12).value)
check("查询商品ID", EXP["lookupId"], ws["H9"].value)
check("查询名称", EXP["lookupName"], ws["H10"].value)
check("查询供应商", EXP["lookupSupplier"], ws["H11"].value)
check("查询库存", EXP["lookupStock"], ws["H12"].value)
check("查询单价", EXP["lookupPrice"], ws["H13"].value)

data = book["数据"]
check("数据表自动筛选", "A1:I101", str(data.auto_filter.ref))
check("数据表冻结", "A2", data.freeze_panes)
check("看板冻结", "A2", ws.freeze_panes)
check("条件格式条数", 2, sum(len(r.rules) for r in data.conditional_formatting))
raw = load_workbook(BOOK)
check("状态公式存在", True, str(raw["数据"]["H2"].value).startswith("="))

charts = list(Path(str(BOOK).replace(".xlsx", "")).parent.glob("*"))  # 无意义占位，下面用 zip 数
import zipfile
with zipfile.ZipFile(BOOK) as z:
    cs = [n for n in z.namelist() if n.startswith("xl/charts/chart") and n.endswith(".xml")]
check("图表数", 2, len(cs))

print()
print("全部通过" if not fails else f"{len(fails)} 项失败: {fails}")
sys.exit(0 if not fails else 1)
