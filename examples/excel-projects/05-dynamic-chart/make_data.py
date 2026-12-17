# -*- coding: utf-8 -*-
"""生成「动态图表」原始数据：100 周销售数据 + 看板参数。

图表数据源用 OFFSET 定义名称「窗口」，窗口大小由看板 B2 的下拉框决定。
"""
import json
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

random.seed(2026)
BASE = Path(__file__).resolve().parent
weeks = []


def week_label(i):
    return f"W{i:02d}"


for i in range(1, 101):
    season = 1 + 0.35 * abs(((i % 52) / 52.0) - 0.5) * 2   # 年初年末高、年中低
    sales = round(1200 * season * random.uniform(0.85, 1.15), 2)
    profit = round(sales * random.uniform(0.12, 0.32), 2)
    weeks.append([week_label(i), sales, profit])

wb = Workbook()
ws = wb.active
ws.title = "数据"
ws.append(["周次", "销售额", "利润"])
for w in weeks:
    ws.append(w)
for col, width in {"A": 10, "B": 12, "C": 12}.items():
    ws.column_dimensions[col].width = width
for c in ws[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="DDEBF7")

board = wb.create_sheet("看板")
board["A1"] = "动态图表：最近 N 周"
board["A1"].font = Font(bold=True, size=14)
board["A2"] = "窗口（周）"
board["B2"] = 12
board["B2"].fill = PatternFill("solid", fgColor="FFF2CC")
board["A4"] = "改 B2 下拉框，图表在销售额/利润之间切换（A5:B105 是图表专用辅助区）。"
board["A5"] = "周次"
board["B5"] = "指标值"
for c in ("A5", "B5"):
    board[c].font = Font(bold=True)
    board[c].fill = PatternFill("solid", fgColor="DDEBF7")

expected = {
    "weeks": 100,
    "totalSales": round(sum(w[1] for w in weeks), 2),
    "totalProfit": round(sum(w[2] for w in weeks), 2),
    "last": weeks[-1],
}
(BASE / "data" / "expected.json").write_text(
    json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")
wb.save(BASE / "data" / "dynamic-raw.xlsx")
print("rows:", len(weeks), "totalSales:", expected["totalSales"])