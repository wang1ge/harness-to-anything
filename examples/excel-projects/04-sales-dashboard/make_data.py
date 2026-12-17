"""项目④销售仪表板：生成数据、expected.json 与 recipe。

销售流水 100 行：Q1 2024，4 区域 × 4 产品 × 5 销售员。
看板用公式做 KPI 与月度趋势，透视表做区域×产品矩阵，配三张图表：
柱状（区域×产品，来自透视表）、折线（月度趋势）、饼（产品占比）。
"""
import json
import random
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

random.seed(20240115)
HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
DATA.mkdir(parents=True, exist_ok=True)

REGIONS = ["华东", "华南", "华北", "西南"]
PRODUCTS = ["办公用品", "数码配件", "生活家居", "文教耗材"]
SELLERS = [f"销售{chr(65 + i)}" for i in range(5)]
BASE = 2600

rows = []
start = date(2024, 1, 1)
for i in range(100):
    region = REGIONS[i % 4]
    product = PRODUCTS[(i // 4) % 4]
    seller = SELLERS[i % 5]
    d = start + timedelta(days=(i * 91) // 100)  # 均匀铺满 Q1
    amount = round(BASE * random.uniform(0.55, 1.9), 2)
    rows.append([d, region, product, seller, amount])
rows.sort(key=lambda r: r[0])

wb = Workbook()
ws = wb.active
ws.title = "数据"
ws.append(["日期", "区域", "产品", "销售员", "销售额"])
for r in rows:
    ws.append(r)
wb.save(DATA / "sales-raw.xlsx")

total = round(sum(r[4] for r in rows), 2)
by_region = defaultdict(float)
by_product = defaultdict(float)
by_month = defaultdict(float)
for d, region, product, _seller, amt in rows:
    by_region[region] += amt
    by_product[product] += amt
    by_month[d.strftime("%Y-%m")] += amt

expected = {
    "orders": len(rows),
    "total": total,
    "avg": round(total / len(rows), 2),
    "byRegion": {k: round(v, 2) for k, v in sorted(by_region.items())},
    "byProduct": {k: round(v, 2) for k, v in sorted(by_product.items())},
    "byMonth": {k: round(v, 2) for k, v in sorted(by_month.items())},
}


def _op(_opname, **args):
    return {"op": _opname, "args": args}


op = _op



PIVOT_AT = "D5"
ops = [
    op("excel.open", path=str(DATA / "sales-raw.xlsx").replace("\\", "/")),
    op("excel.sheet", action="add", name="看板"),
    op("excel.sheet", action="select", name="看板"),
    op("excel.write", range="A1", values=[["Q1 销售看板"]]),
    # KPI
    op("excel.write", range="A2:C2", values=[["总销售额", "订单数", "平均单额"]]),
    op("excel.write", range="K4", values=[["产品销售额占比"]]),
    op("excel.write", range="A3", values=[["=SUM(数据!E2:E101)"]]),
    op("excel.write", range="B3", values=[["=COUNTA(数据!A2:A101)"]]),
    op("excel.write", range="C3", values=[["=ROUND(A3/B3,2)"]]),
    # 月度趋势数据
    op("excel.write", range="A5:B5", values=[["月份", "销售额"]]),
    op("excel.write", range="A6:A8", values=[["1月"], ["2月"], ["3月"]]),
    op("excel.write", range="B6", values=[["=SUMIFS(数据!E2:E101,数据!A2:A101,\">=2024-01-01\",数据!A2:A101,\"<2024-02-01\")"]]),
    op("excel.write", range="B7", values=[["=SUMIFS(数据!E2:E101,数据!A2:A101,\">=2024-02-01\",数据!A2:A101,\"<2024-03-01\")"]]),
    op("excel.write", range="B8", values=[["=SUMIFS(数据!E2:E101,数据!A2:A101,\">=2024-03-01\",数据!A2:A101,\"<2024-04-01\")"]]),
    # 区域×产品透视表（占用 D5:I9）
    op("excel.pivot", source="数据!A1:E101", at=PIVOT_AT, rows=["区域"], cols=["产品"], values="销售额", agg="sum", name="区域产品"),
    op("excel.write", range="D3", values=[["区域 × 产品销售额"]]),
    # 产品占比数据（K 列，避开透视表）
    op("excel.write", range="K5:L5", values=[["产品", "销售额"]]),
    op("excel.write", range="K6:K9", values=[["办公用品"], ["数码配件"], ["生活家居"], ["文教耗材"]]),
    op("excel.write", range="L6:L9", values=[["=SUMIF(数据!C2:C101,K6,数据!E2:E101)"],
                                             ["=SUMIF(数据!C2:C101,K7,数据!E2:E101)"],
                                             ["=SUMIF(数据!C2:C101,K8,数据!E2:E101)"],
                                             ["=SUMIF(数据!C2:C101,K9,数据!E2:E101)"]]),
    # 图表
    op("excel.chart", name="月度趋势", type="line", range="A5:B8", at="A10", title="月度销售额趋势", byColumns=True),
    op("excel.chart", name="区域产品", type="column", range="D5:I9", at="A32", title="各区域产品销售"),
    op("excel.chart", name="产品占比", type="pie", range="K5:L9", at="K11", title="产品销售额占比", byColumns=True),
    # 格式
    op("excel.format", range="A1", bold=True, size=16, color="#1F4E78"),
    op("excel.format", range="A2:C2", bold=True),
    op("excel.format", range="K4", bold=True, size=12),
    op("excel.format", range="D3", bold=True, size=12),
    op("excel.format", range="A5:B5", bold=True),
    op("excel.format", range="K5:L5", bold=True),
    op("excel.format", range="A3:C3", number_format="#,##0.00"),
    op("excel.format", range="B6:B8", number_format="#,##0.00"),
    op("excel.format", range="L6:L9", number_format="#,##0.00"),
    _op("excel.width", autofit=False, widths={"A": 22, "B": 14, "C": 12, "D": 16, "E": 14, "F": 13, "G": 13, "H": 13, "I": 13, "K": 14, "L": 14}),
    op("excel.freeze", sheet="看板", cell="A2"),
    op("excel.calc"),
    op("excel.save"),
]

recipe = {"purpose": "Datacamp 项目④销售仪表板：透视表 + 三图 + KPI", "ops": ops}
(HERE / "recipes" / "04-sales-dashboard.json").write_text(
    json.dumps(recipe, ensure_ascii=False, indent=2), encoding="utf-8")
(DATA / "expected.json").write_text(json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")
print("rows:", len(rows), "total:", total, "ops:", len(ops))
print("byRegion:", expected["byRegion"])
print("byMonth:", expected["byMonth"])