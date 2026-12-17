"""Datacamp 项目⑨数据清理：校验产物。

用法：
  py verify.py                # 校验 data/orders-raw.xlsx
  py verify.py --output x.xlsx
"""

from __future__ import annotations

import json
import sys
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
OUT = HERE / "data" / "orders-raw.xlsx"

checks: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    checks.append((name, bool(ok), detail))


def close(a, b, tol=0.01) -> bool:
    try:
        return abs(float(a) - float(b)) <= tol
    except (TypeError, ValueError):
        return False


def as_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    return None


def main() -> int:
    global OUT
    if "--output" in sys.argv:
        OUT = Path(sys.argv[sys.argv.index("--output") + 1])

    expected = json.loads((HERE / "data" / "expected.json").read_text(encoding="utf-8"))
    wb = load_workbook(OUT, data_only=True)
    check("输出文件存在", OUT.exists(), str(OUT))
    check("工作表 原始/清洗/汇总", all(s in wb.sheetnames for s in ("原始", "清洗", "汇总")), str(wb.sheetnames))

    raw = wb["原始"]
    check("原始表去重后行数", raw.max_row == expected["unique"] + 1, f"{raw.max_row} vs {expected['unique'] + 1}")
    ids = [raw.cell(row=r, column=1).value for r in range(2, raw.max_row + 1)]
    check("订单号无重复", len(set(ids)) == len(ids), f"{len(ids)} 行，{len(set(ids))} 个不同订单号")

    clean = wb["清洗"]
    last = expected["unique"] + 1
    check("清洗表行数", clean.max_row == last, f"{clean.max_row} vs {last}")
    headers = [clean.cell(row=1, column=c).value for c in range(1, 8)]
    check("清洗表头", headers == ["订单号", "客户名", "邮箱", "下单日期", "金额", "校验", "地区"], str(headers))

    first = expected["first"]
    check("客户名 PROPER", clean["B2"].value == first["name"], f"{clean['B2'].value!r} vs {first['name']!r}")
    check("邮箱小写", clean["C2"].value == first["email"], f"{clean['C2'].value!r} vs {first['email']!r}")
    check("首行日期", as_date(clean["D2"].value) == date.fromisoformat(first["date"]), str(clean["D2"].value))
    check("首行金额", close(clean["E2"].value, first["amount"]), f"{clean['E2'].value} vs {first['amount']}")

    bad = 0
    ok = 0
    for r in range(2, last + 1):
        status = clean.cell(row=r, column=6).value
        if status == "OK":
            ok += 1
        elif status == "待核对":
            bad += 1
        if status == "OK":
            if not as_date(clean.cell(row=r, column=4).value):
                bad += 100  # 标记数据不一致
            if not close(clean.cell(row=r, column=5).value, clean.cell(row=r, column=5).value):
                bad += 100
    check("校验状态分布", ok == expected["ok"] and bad == expected["bad_dates"], f"OK={ok} 待核对={bad}")

    dates = [as_date(clean.cell(row=r, column=4).value) for r in range(2, last + 1)]
    check("有效日期行数", sum(1 for d in dates if d) == expected["unique"] - expected["bad_dates"])

    regions = [clean.cell(row=r, column=7).value for r in range(2, last + 1)]
    check("地区无空格", all(r == r.strip() for r in regions if r), "")
    totals_by_region: dict[str, float] = {}
    for r in range(2, last + 1):
        region = clean.cell(row=r, column=7).value
        amount = clean.cell(row=r, column=5).value or 0
        totals_by_region[region] = totals_by_region.get(region, 0.0) + float(amount)
    check("清洗后分区合计", all(close(totals_by_region.get(k), v) for k, v in expected["byRegion"].items()),
          f"{ {k: round(v, 2) for k, v in totals_by_region.items()} }")

    summary = wb["汇总"]
    check("汇总标题", summary["A1"].value == "订单数据汇总", str(summary["A1"].value))
    check("汇总 OK 计数", close(summary["E4"].value, expected["ok"]), f"{summary['E4'].value}")
    check("汇总待核对计数", close(summary["E5"].value, expected["bad_dates"]), f"{summary['E5'].value}")
    check("汇总总金额", close(summary["E6"].value, expected["total"]), f"{summary['E6'].value} vs {expected['total']}")
    check("汇总分区金额", all(close(summary.cell(row=4 + i, column=2).value, expected["byRegion"][k])
                              for i, k in enumerate(expected["byRegion"])),
          str([summary.cell(row=r, column=2).value for r in range(4, 9)]))
    check("图表 ≥ 1", len(summary._charts) >= 1, f"{len(summary._charts)}")
    check("清洗表冻结首行", clean.freeze_panes == "A2", str(clean.freeze_panes))
    check("条件格式", len(clean.conditional_formatting) >= 1, f"{len(clean.conditional_formatting)}")

    failed = [c for c in checks if not c[1]]
    for name, ok_, detail in checks:
        print(("PASS " if ok_ else "FAIL ") + name + (("  — " + detail) if detail and not ok_ else ""))
    print(f"\n{len(checks) - len(failed)}/{len(checks)} 项通过")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())