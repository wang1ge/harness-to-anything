# -*- coding: utf-8 -*-
"""项目⑩ 发票生成器：10 张发票 × 10 行明细 = 100 行。"""
import datetime as dt
import json
import random
from pathlib import Path

from openpyxl import Workbook

random.seed(1212)
BASE = Path(__file__).resolve().parent

CUSTOMERS = ["星河贸易", "云帆科技", "青禾食品", "锐达物流", "恒远建材",
             "晨光文具", "海川机械", "沐阳设计", "天成电子", "嘉禾农业"]
ITEMS = [("A4 复印纸 70g", 22.5), ("中性笔 0.5mm", 1.8), ("文件夹 A4", 3.2),
         ("激光碳粉盒", 189.0), ("USB 扩展坞", 79.0), ("无线键鼠套装", 129.0),
         ("办公桌垫", 45.0), ("订书机", 18.5), ("标签纸 100 张", 12.0), ("白板笔", 6.5)]

rows = []
inv_no = 1
for _ in range(10):
    no = f"INV-2024-{inv_no:03d}"
    day = dt.date(2024, 3, 1) + dt.timedelta(days=(inv_no - 1) * 6)
    customer = CUSTOMERS[inv_no - 1]
    for seq in range(1, 11):
        name, price = ITEMS[(inv_no + seq) % 10]
        qty = random.randint(1, 30)
        rows.append([no, day, customer, name, qty, price, 0.13, f"{no}|{seq}"])
    inv_no += 1

wb = Workbook()
ws = wb.active
ws.title = "数据"
ws.append(["发票号", "开票日期", "客户", "品名", "数量", "单价", "税率", "明细键"])
for r in rows:
    ws.append(r)

for row in ws.iter_rows(min_row=2, max_row=101, max_col=8):
    row[1].number_format = "yyyy-mm-dd"
    row[5].number_format = "0.00"

ws.column_dimensions["A"].width = 14
ws.column_dimensions["B"].width = 12
ws.column_dimensions["C"].width = 12
ws.column_dimensions["D"].width = 20
wb.save(BASE / "data" / "invoice-raw.xlsx")

totals = {}
for no in {r[0] for r in rows}:
    sub = sum(r[4] * r[5] for r in rows if r[0] == no)
    totals[no] = round(sub, 2)

expected = {
    "invoices": 10,
    "lines": 100,
    "numbers": sorted(totals),
    "subtotals": totals,
    "taxRate": 0.13,
    "first": {"no": "INV-2024-001", "customer": CUSTOMERS[0],
              "subtotal": totals["INV-2024-001"],
              "tax": round(totals["INV-2024-001"] * 0.13, 2),
              "total": round(totals["INV-2024-001"] * 1.13, 2)},
}
(BASE / "data" / "expected.json").write_text(
    json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")
print("rows:", len(rows), "first subtotal:", totals["INV-2024-001"])