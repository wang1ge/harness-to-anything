"""项目① 客户流失分析：生成 100 行订阅客户数据 + 期望值。

列：客户ID / 地区 / 套餐 / 月费 / 签约日期 / 取消日期 / 状态
"""
import json
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
DATA.mkdir(exist_ok=True)

random.seed(20260910)

REGIONS = ["华东", "华南", "华北", "西南", "东北"]
PLANS = {"基础版": 99, "专业版": 299, "旗舰版": 599}

rows = []
cid = 0
for i in range(100):
    cid += 1
    region = REGIONS[i % len(REGIONS)]
    plan = "基础版" if i % 9 < 4 else ("专业版" if i % 9 < 8 else "旗舰版")
    fee = PLANS[plan]
    sign = date(2023, 1, 1) + timedelta(days=random.randint(0, 900))
    churned = random.random() < 0.30
    cancel = None
    if churned:
        cancel = sign + timedelta(days=random.randint(60, 700))
        if cancel > date(2026, 12, 31):
            cancel = date(2026, 12, 31)
    rows.append(
        {
            "客户ID": f"C{cid:04d}",
            "地区": region,
            "套餐": plan,
            "月费": float(fee),
            "签约日期": sign,
            "取消日期": cancel,
            "状态": "已流失" if churned else "活跃",
        }
    )

# 期望值（从生成的数据直接算，保证与台账一致）
def agg(key):
    out = {}
    for r in rows:
        k = r[key]
        d = out.setdefault(k, {"customers": 0, "churned": 0, "fees": 0.0})
        d["customers"] += 1
        d["fees"] += r["月费"]
        if r["状态"] == "已流失":
            d["churned"] += 1
    for d in out.values():
        d["churnRate"] = round(d["churned"] / d["customers"], 6)
        d["avgFee"] = round(d["fees"] / d["customers"], 2)
        del d["fees"]
    return out

total = len(rows)
churned = sum(1 for r in rows if r["状态"] == "已流失")
expected = {
    "total": total,
    "churned": churned,
    "churnRate": round(churned / total, 6),
    "mrr": round(sum(r["月费"] for r in rows if r["状态"] == "活跃"), 2),
    "byRegion": agg("地区"),
    "byPlan": agg("套餐"),
    "pivotCounts": {
        region: {
            "活跃": sum(1 for r in rows if r["地区"] == region and r["状态"] == "活跃"),
            "已流失": sum(1 for r in rows if r["地区"] == region and r["状态"] == "已流失"),
        }
        for region in REGIONS
    },
}

# 工作簿
wb = Workbook()
ws = wb.active
ws.title = "数据"
headers = ["客户ID", "地区", "套餐", "月费", "签约日期", "取消日期", "状态"]
ws.append(headers)
for r in rows:
    ws.append(
        [
            r["客户ID"],
            r["地区"],
            r["套餐"],
            r["月费"],
            r["签约日期"],
            r["取消日期"],
            r["状态"],
        ]
    )

head_fill = PatternFill("solid", fgColor="DDEBF7")
for cell in ws[1]:
    cell.font = Font(bold=True)
    cell.fill = head_fill
    cell.alignment = Alignment(horizontal="center")

for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    row[3].number_format = "#,##0.00"
    row[4].number_format = "yyyy-mm-dd"
    row[5].number_format = "yyyy-mm-dd"

widths = [10, 8, 10, 10, 12, 12, 10]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = "A2"

wb.save(DATA / "churn-raw.xlsx")
(DATA / "expected.json").write_text(
    json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8"
)
print(
    f"churn-raw.xlsx: {total} 行，流失 {churned}（{expected['churnRate']:.1%}），"
    f"MRR {expected['mrr']:.2f}"
)
for region, v in expected["byRegion"].items():
    print(f"  {region}: {v['customers']} 户 / 流失 {v['churned']} / {v['churnRate']:.1%}")