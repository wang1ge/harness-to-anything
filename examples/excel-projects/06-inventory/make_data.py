"""生成项目 06 库存管理仪表板的 100 行数据。

用法: python make_data.py
输出: data/inventory-raw.xlsx, data/expected.json, recipes/06-inventory.json
"""
import json, random
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
RECIPE = HERE / "recipes"
CATS = ["电子配件", "办公用品", "家居日用", "户外运动", "食品饮料"]
SUPPLIERS = [f"供应商{chr(65+i)}" for i in range(10)]
SHELF = {"电子配件": 180, "办公用品": 120, "家居日用": 90, "户外运动": 150, "食品饮料": 60}
HDR = ["商品ID", "商品名称", "分类", "供应商", "库存", "补货点", "单价", "状态", "库存金额"]


def status(r):
    return "补货" if r["stock"] <= r["reorder"] else ("偏低" if r["stock"] <= round(r["reorder"] * 1.5) else "正常")


def main():
    rng = random.Random(20261209)
    rows = []
    for i in range(1, 101):
        cat = CATS[(i - 1) % 5]
        price = round(rng.uniform(5, 500), 2)
        reorder = rng.choice([10, 15, 20, 25, 30, 40, 50, 60, 80])
        kind = "补货" if i % 6 == 1 else ("偏低" if i % 7 == 2 else "正常")
        if kind == "补货":
            stock = rng.randint(0, reorder)
        elif kind == "偏低":
            stock = reorder + rng.randint(1, max(1, reorder // 2))
        else:
            stock = reorder + rng.randint(max(1, reorder // 2) + 1, SHELF[cat] + reorder)
        rows.append({"id": f"P{i:04d}", "name": f"{cat}商品{i:03d}", "cat": cat,
                     "supplier": SUPPLIERS[(i * 3) % 10], "stock": stock,
                     "reorder": reorder, "price": price})

    wb = Workbook()
    ws = wb.active
    ws.title = "数据"
    ws.append(HDR)
    for i, r in enumerate(rows, start=2):
        ws.append([r["id"], r["name"], r["cat"], r["supplier"], r["stock"], r["reorder"], r["price"], None, None])
        ws.cell(i, 8).value = f'=IF(E{i}<=F{i},"补货",IF(E{i}<=F{i}*1.5,"偏低","正常"))'
        ws.cell(i, 9).value = f"=E{i}*G{i}"
    for c in range(1, 10):
        ws.cell(1, c).font = Font(bold=True)
        ws.column_dimensions[get_column_letter(c)].width = 14
    DATA.mkdir(exist_ok=True)
    wb.save(DATA / "inventory-raw.xlsx")

    from collections import Counter, defaultdict
    st = Counter(status(r) for r in rows)
    total = sum(r["stock"] * r["price"] for r in rows)
    cat_val = defaultdict(float)
    cat_cnt = Counter()
    for r in rows:
        cat_val[r["cat"]] += r["stock"] * r["price"]
        cat_cnt[r["cat"]] += 1
    q = rows[41]
    exp = {
        "total": 100, "needReorder": st["补货"], "low": st["偏低"], "normal": st["正常"],
        "totalValue": round(total, 2),
        "byCategory": {c: {"count": cat_cnt[c], "value": round(cat_val[c], 2)} for c in CATS},
        "lookupId": q["id"], "lookupName": q["name"], "lookupSupplier": q["supplier"],
        "lookupStock": q["stock"], "lookupPrice": q["price"],
    }
    (DATA / "expected.json").write_text(json.dumps(exp, ensure_ascii=False, indent=2), encoding="utf-8")

    book = str(DATA / "inventory-raw.xlsx").replace("\\", "/")

    def op(_opname, **a):
        return {"op": _opname, "args": a}

    def wr(rng_, vals, typ="value"):
        return op("excel.write", range=rng_, values=vals, type=typ)

    ops = [
        op("excel.open", path=book),
        op("excel.sheet", action="add", name="看板"),
        op("excel.sheet", action="select", name="看板"),
        wr("A1", [["库存管理仪表板"]]),
        wr("A2:F2", [["商品总数", "需补货", "偏低", "正常", "库存总值", "平均单价"]]),
        wr("A3:A8", [["=COUNTA(数据!A2:A101)"], ["=COUNTIF(数据!H2:H101,\"补货\")"],
                     ["=COUNTIF(数据!H2:H101,\"偏低\")"], ["=COUNTIF(数据!H2:H101,\"正常\")"],
                     ["=SUM(数据!I2:I101)"], ["=AVERAGE(数据!G2:G101)"]]),
        wr("G2:I2", [["分类", "商品数", "库存金额"]]),
    ]
    for i, c in enumerate(CATS):
        row = 3 + i
        ops.append(wr(f"G{row}", [[c]]))
        ops.append(wr(f"H{row}", [[f'=COUNTIF(数据!C2:C101,"{c}")']]))
        ops.append(wr(f"I{row}", [[f'=SUMIF(数据!C2:C101,"{c}",数据!I2:I101)']]))
    ops += [
        wr("K2:L2", [["状态", "数量"]]),
        wr("K3:K5", [["补货"], ["偏低"], ["正常"]]),
        wr("L3:L5", [["=COUNTIF(数据!H2:H101,\"补货\")"], ["=COUNTIF(数据!H2:H101,\"偏低\")"], ["=COUNTIF(数据!H2:H101,\"正常\")"]]),
        wr("G9", [["输入商品ID"]]), wr("H9", [[q["id"]]]),
        wr("G10", [["商品名称"]]), wr("H10", [["=IFERROR(XLOOKUP($H$9,数据!A2:A101,数据!B2:B101),\"未找到\")"]]),
        wr("G11", [["供应商"]]),   wr("H11", [["=IFERROR(XLOOKUP($H$9,数据!A2:A101,数据!D2:D101),\"未找到\")"]]),
        wr("G12", [["库存"]]),     wr("H12", [["=IFERROR(XLOOKUP($H$9,数据!A2:A101,数据!E2:E101),\"未找到\")"]]),
        wr("G13", [["单价"]]),     wr("H13", [["=IFERROR(XLOOKUP($H$9,数据!A2:A101,数据!G2:G101),\"未找到\")"]]),
        op("excel.format", range="A1", bold=True, size=16),
        op("excel.format", range="A2:F2", bold=True, fill="#1F4E78", color="#FFFFFF"),
        op("excel.format", range="G2:I2,K2:L2", bold=True, fill="#D9E1F2"),
        op("excel.format", range="A3:A8", size=12, bold=True),
        op("excel.format", range="E3", number_format="#,##0.00"),
        op("excel.format", range="I3:I7", number_format="#,##0.00"),
        op("excel.format", range="H13", number_format="#,##0.00"),
        op("excel.format", range="G9", bold=True, fill="#FFF2CC"),
        op("excel.condformat", sheet="数据", range="H2:H101", rule="formula", formula='=$H2="补货"',
           fill="#F8CBAD", color="#9C0006", bold=True),
        op("excel.condformat", sheet="数据", range="H2:H101", rule="formula", formula='=$H2="偏低"',
           fill="#FFE699", color="#7F6000"),
        op("excel.filter", sheet="数据", range="A1:I101", field=8, criteria="补货"),
        op("excel.freeze", sheet="数据", cell="A2"),
        op("excel.freeze", sheet="看板", cell="A2"),
        op("excel.width", auto=True),
        op("excel.chart", sheet="看板", range="G2:I7", at="G15", type="column", title="各分类库存金额"),
        op("excel.chart", sheet="看板", range="K2:L5", at="G31", type="pie", title="库存状态分布"),
        op("excel.calc"),
        op("excel.save"),
    ]
    RECIPE.mkdir(exist_ok=True)
    (RECIPE / "06-inventory.json").write_text(json.dumps({"purpose": "库存管理仪表板：KPI + 分类汇总 + 状态预警 + XLOOKUP 查询 + 图表", "ops": ops},
                                                         ensure_ascii=False, indent=2), encoding="utf-8")
    print("rows:", len(rows), "status:", dict(st), "totalValue:", exp["totalValue"], "ops:", len(ops))


if __name__ == "__main__":
    main()
