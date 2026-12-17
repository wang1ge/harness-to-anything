# -*- coding: utf-8 -*-
"""生成「运费计算器」原始数据：订单 + 毛重/体积/运输方式。

毛重 kg、尺寸 cm，体积重按 长×宽×高/6000 折算；运费规则在 Excel 里用公式实现。
"""
import json
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

random.seed(2026)

def xround(x):
    """Excel ROUND 语义（四舍五入，非银行家舍入）。"""
    import math
    return math.floor(x * 100 + 0.5) / 100

BASE = Path(__file__).resolve().parent

CITIES = ["北京", "上海", "广州", "深圳", "杭州", "成都", "武汉", "西安", "南京", "重庆"]
METHODS = ["标准快递", "顺丰特快", "普通物流", "同城当日"]
PACKS = ["纸箱", "木箱", "编织袋"]
ORDERS = 100

rows = []
for i in range(ORDERS):
    order = f"SO{20240001 + i}"
    city = CITIES[i % len(CITIES)]
    method = METHODS[i % len(METHODS)]
    L, W, H = random.randint(20, 80), random.randint(15, 60), random.randint(10, 50)
    gross = round(L * W * H / 6000 * random.uniform(0.5, 1.2), 2)
    pack = PACKS[i % len(PACKS)]
    insurance = random.choice([0, 0, 0, 2000, 5000, 10000])
    rows.append([order, city, method, pack, L, W, H, gross, insurance])

wb = Workbook()
ws = wb.active
ws.title = "运费"
ws.append(["订单号", "目的地", "运输方式", "包装", "长cm", "宽cm", "高cm", "毛重kg", "保价金额"])
for r in rows:
    ws.append(r)
for col, width in {"A": 11, "B": 9, "C": 11, "D": 8, "E": 8, "F": 8, "G": 8, "H": 9, "I": 10}.items():
    ws.column_dimensions[col].width = width
for c in ws[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="DDEBF7")

# 运费参数表
param = wb.create_sheet("运费参数")
param.append(["运输方式", "首重kg", "首重费", "续重单价/kg", "时效承诺"])
rates = {
    "标准快递": (1, 8.0, 2.0, "48 小时内"),
    "顺丰特快": (1, 23.0, 5.0, "24 小时内"),
    "普通物流": (2, 12.0, 1.5, "3-5 天"),
    "同城当日": (1, 12.0, 3.0, "当日达"),
}
for name, (base_w, base_fee, extra, eta) in rates.items():
    param.append([name, base_w, base_fee, extra, eta])
for col, width in {"A": 12, "B": 8, "C": 9, "D": 14, "E": 12}.items():
    param.column_dimensions[col].width = width
for c in param[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="DDEBF7")

# 结果表头（公式由 recipe 写入）
ws2 = wb.create_sheet("运费结果")
ws2.append(["订单号", "目的地", "运输方式", "计费重量kg", "运费", "保价费", "总费用", "时效"])
for col, width in {"A": 11, "B": 9, "C": 11, "D": 12, "E": 9, "F": 9, "G": 9, "H": 10}.items():
    ws2.column_dimensions[col].width = width
for c in ws2[1]:
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="FCE4D6")

# 统计区表头
ws3 = wb.create_sheet("统计")
ws3["A1"] = "各运输方式"
ws3["A2"] = "运输方式"
ws3["B2"] = "单数"
ws3["C2"] = "总费用"
ws3["D2"] = "客单价"
for c in ["A1", "A2", "B2", "C2", "D2"]:
    ws3[c].font = Font(bold=True)
ws3["F1"] = "包装占比"
ws3["F2"] = "包装"
ws3["G2"] = "单数"
ws3["H2"] = "总费用"
for c in ["F1", "F2", "G2", "H2"]:
    ws3[c].font = Font(bold=True)

# 期望值
vol_w = [xround(r[4] * r[5] * r[6] / 6000) for r in rows]
charge_w = [xround(max(r[7], v)) for r, v in zip(rows, vol_w)]
fees = []
for r, cw in zip(rows, charge_w):
    bw, bf, ex, _ = rates[r[2]]
    fee = bf if cw <= bw else xround(bf + (cw - bw) * ex)
    ins = xround(r[8] * 0.003)
    fees.append(xround(fee + ins))
by_method = {}
by_pack = {}
for r, fee, cw in zip(rows, fees, charge_w):
    d = by_method.setdefault(r[2], {"count": 0, "amount": 0.0})
    d["count"] += 1
    d["amount"] = xround(d["amount"] + fee)
    p = by_pack.setdefault(r[3], {"count": 0, "amount": 0.0})
    p["count"] += 1
    p["amount"] = xround(p["amount"] + fee)
expected = {
    "rows": ORDERS,
    "chargeWeight": charge_w,
    "fees": fees,
    "totalFee": xround(sum(fees)),
    "avgFee": xround(sum(fees) / ORDERS),
    "byMethod": by_method,
    "byPack": by_pack,
}
(BASE / "data" / "expected.json").write_text(
    json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")
wb.save(BASE / "data" / "shipping-raw.xlsx")
print("rows:", ORDERS, "totalFee:", expected["totalFee"], "avg:", expected["avgFee"])