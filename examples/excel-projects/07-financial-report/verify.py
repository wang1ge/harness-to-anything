"""Datacamp 项目⑦财务报表：校验产物。

用法：
  py verify.py                # 校验 data/ledger-raw.xlsx
  py verify.py --output x.xlsx
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
OUT = HERE / "data" / "ledger-raw.xlsx"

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
    check("工作表 数据/损益表", all(s in wb.sheetnames for s in ("数据", "损益表")), str(wb.sheetnames))

    data = wb["数据"]
    check("数据表 101 行 5 列", data.max_row == expected["rows"] + 1 and data.max_column == 5,
          f"{data.max_row}x{data.max_column}")

    rep = wb["损益表"]
    check("标题", rep["A1"].value == "2024 年度损益表", str(rep["A1"].value))
    check("表头合计列", rep["N3"].value == "合计", str(rep["N3"].value))
    labels = [rep.cell(row=r, column=1).value for r in range(4, 10)]
    check("行标签", labels == ["收入", "成本", "毛利", "费用", "净利", "净利率"], str(labels))

    months = [f"2024-{m:02d}" for m in range(1, 13)]
    ok_rev = ok_cost = ok_profit = True
    for i, month in enumerate(months):
        col = 2 + i
        exp = expected["byMonth"][month]
        ok_rev &= close(rep.cell(row=4, column=col).value, exp["收入"])
        ok_cost &= close(rep.cell(row=5, column=col).value, exp["成本"])
        num = (rep.cell(row=4, column=col).value or 0) - (rep.cell(row=5, column=col).value or 0) - (rep.cell(row=7, column=col).value or 0)
        ok_profit &= close(rep.cell(row=8, column=col).value, num)
    check("12 个月收入", ok_rev)
    check("12 个月成本", ok_cost)
    check("12 个月净利=收入-成本-费用", ok_profit)
    check("收入合计 N4", close(rep["N4"].value, expected["totalRevenue"]), f"{rep['N4'].value}")
    check("成本合计 N5", close(rep["N5"].value, expected["totalCost"]), f"{rep['N5'].value}")
    check("费用合计 N7", close(rep["N7"].value, expected["totalExpense"]), f"{rep['N7'].value}")
    check("净利合计 N8", close(rep["N8"].value, expected["totalProfit"]), f"{rep['N8'].value}")
    check("净利率 N9", close(rep["N9"].value, expected["margin"], 1e-6), f"{rep['N9'].value} vs {expected['margin']}")
    check("净利率百分比格式", rep["N9"].number_format == "0.0%", rep["N9"].number_format)

    check("汇总 总收入", close(rep["B13"].value, expected["totalRevenue"]), f"{rep['B13'].value}")
    check("汇总 总成本", close(rep["B14"].value, expected["totalCost"]), f"{rep['B14'].value}")
    check("汇总 总费用", close(rep["B15"].value, expected["totalExpense"]), f"{rep['B15'].value}")
    check("汇总 净利润", close(rep["B16"].value, expected["totalProfit"]), f"{rep['B16'].value}")
    check("汇总 净利率", close(rep["B17"].value, expected["margin"], 1e-6), f"{rep['B17'].value}")
    check("图表 1 张", len(rep._charts) == 1, f"{len(rep._charts)}")
    check("边框", rep["A3"].border.left.style == "thin" and rep["N9"].border.bottom.style == "thin",
          f"{rep['A3'].border.left.style}/{rep['N9'].border.bottom.style}")

    failed = [c for c in checks if not c[1]]
    for name, ok, detail in checks:
        print(("PASS " if ok else "FAIL ") + name + (("  — " + detail) if detail and not ok else ""))
    print(f"\n{len(checks) - len(failed)}/{len(checks)} 项通过")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())