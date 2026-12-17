"""Datacamp 项目④销售仪表板：校验产物。

用法：
  py verify.py                # 校验当前产物
  py verify.py --output x.xlsx
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
OUT = HERE / "data" / "sales-raw.xlsx"

checks: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    checks.append((name, bool(ok), detail))


def close(a, b, tol=0.01) -> bool:
    try:
        return abs(float(a) - float(b)) <= tol
    except (TypeError, ValueError):
        return False


def main() -> int:
    global OUT
    if "--output" in sys.argv:
        OUT = Path(sys.argv[sys.argv.index("--output") + 1])

    expected = json.loads((HERE / "data" / "expected.json").read_text(encoding="utf-8"))
    wb = load_workbook(OUT, data_only=True)

    check("输出文件存在", OUT.exists(), str(OUT))
    check("数据表存在", "数据" in wb.sheetnames)
    check("看板工作表存在", "看板" in wb.sheetnames)
    data = wb["数据"]
    db = wb["看板"]

    check("数据表 101 行 5 列", data.max_row == 101 and data.max_column == 5,
          f"{data.max_row}x{data.max_column}")

    check("看板标题", db["A1"].value == "Q1 销售看板", str(db["A1"].value))
    headers = [db.cell(row=2, column=c).value for c in (1, 2, 3)]
    check("KPI 表头", headers == ["总销售额", "订单数", "平均单额"], str(headers))
    check("总销售额", close(db["A3"].value, expected["total"]), f"{db['A3'].value} vs {expected['total']}")
    check("订单数", close(db["B3"].value, expected["orders"]), f"{db['B3'].value}")
    check("平均单额", close(db["C3"].value, expected["avg"]), f"{db['C3'].value} vs {expected['avg']}")

    # 月度趋势
    months_ok = True
    for i, (month, value) in enumerate(expected["byMonth"].items()):
        row = 6 + i
        label = db.cell(row=row, column=1).value
        amount = db.cell(row=row, column=2).value
        if label != month.replace("2024-", "").lstrip("0") + "月" and label != f"{int(month.split('-')[1])}月":
            months_ok = False
        if not close(amount, value):
            months_ok = False
    check("月度趋势 3 行数值", months_ok, str([[db.cell(row=r, column=1).value, db.cell(row=r, column=2).value] for r in range(6, 9)]))

    # 透视表：D5 透视表标题，第 6 行是表头（D6 行标签，E6:H6 产品，I6 总计），D7:D10 区域
    pivot_title = db["D5"].value
    products = [db.cell(row=6, column=c).value for c in range(5, 9)]
    check("透视表标题", bool(pivot_title) and "销售额" in str(pivot_title), str(pivot_title))
    check("透视表表头", db["D6"].value == "行标签", str(db["D6"].value))
    check("透视表产品列头", set(products) == set(expected["byProduct"]), str(products))

    row_totals: dict[str, float] = {}
    col_totals = {str(p): 0.0 for p in products}
    for r in range(7, 11):
        region = db.cell(row=r, column=4).value
        if not region:
            continue
        s = 0.0
        for c in range(5, 9):
            product = str(db.cell(row=6, column=c).value)
            v = db.cell(row=r, column=c).value or 0
            s += float(v)
            col_totals[product] = col_totals.get(product, 0.0) + float(v)
        row_totals[str(region)] = s
    check("透视表区域行数 4", len(row_totals) == 4, str(list(row_totals)))
    check("透视表各区域合计", all(close(row_totals.get(k), v) for k, v in expected["byRegion"].items()),
          f"row_totals={ {k: round(v, 2) for k, v in row_totals.items()} } expected={expected['byRegion']}")
    check("透视表各产品合计", all(close(col_totals[k], v) for k, v in expected["byProduct"].items()),
          f"col_totals={ {k: round(v, 2) for k, v in col_totals.items()} }")

    # 产品占比表 K5:L9
    check("产品占比表头", [db["K5"].value, db["L5"].value] == ["产品", "销售额"])
    prod_table: dict[str, float] = {}
    for r in range(6, 10):
        name = db.cell(row=r, column=11).value
        if name:
            prod_table[str(name)] = float(db.cell(row=r, column=12).value or 0)
    check("产品占比数值", set(prod_table) == set(expected["byProduct"])
          and all(close(prod_table[k], v) for k, v in expected["byProduct"].items()),
          str({k: round(v, 2) for k, v in prod_table.items()}))

    check("图表 ≥ 3 个", len(db._charts) >= 3, f"{len(db._charts)}")
    check("冻结首行", db.freeze_panes == "A2", str(db.freeze_panes))
    check("B6 金额格式", db["B6"].number_format == "#,##0.00", db["B6"].number_format)
    check("A1 标题加粗", bool(db["A1"].font.b), "")
    check("数据表首行标题", [data.cell(row=1, column=c).value for c in range(1, 6)] == ["日期", "区域", "产品", "销售员", "销售额"],
          str([data.cell(row=1, column=c).value for c in range(1, 6)]))
    try:
        check("透视表已命名", "区域产品" in [pt.name for pt in db._pivots], str([pt.name for pt in db._pivots]))
    except AttributeError:
        check("透视表已命名", False, "openpyxl 不支持 _pivots")

    failed = [c for c in checks if not c[1]]
    for name, ok, detail in checks:
        print(("PASS " if ok else "FAIL ") + name + (("  — " + detail) if detail and not ok else ""))
    print(f"\n{len(checks) - len(failed)}/{len(checks)} 项通过")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())