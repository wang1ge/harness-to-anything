#!/usr/bin/env python3
"""生成项目②「个人预算跟踪器」的确定性数据集。

产物（data/ 下）：
  transactions.csv   可直接被 excel.open 读取的原始流水
  budget-raw.xlsx    同内容工作簿（日期为真日期类型）
  expected.json      按类别/月份的汇总真值，供端到端测试比对

固定随机种子，任何人跑都得到同一份数据。
"""
import json
import random
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"

random.seed(20260909)

EXPENSE_CATEGORIES = [
    ("餐饮", 25),
    ("交通", 15),
    ("住房", 12),
    ("娱乐", 10),
    ("购物", 15),
    ("医疗", 5),
    ("教育", 10),
    ("其他", 8),
]
# 88 条支出 + 12 条月薪 = 100 行
EXPENSE_ROWS = 88
INCOME_ROWS = 12

DESCRIPTIONS = {
    "餐饮": ["午饭", "晚饭", "咖啡", "外卖", "聚餐", "早餐"],
    "交通": ["地铁", "公交", "打车", "加油", "停车费"],
    "住房": ["房租", "水电费", "物业费", "宽带"],
    "娱乐": ["电影", "游戏", "演出票", "会员订阅"],
    "购物": ["日常用品", "衣服", "数码配件", "超市采购"],
    "医疗": ["门诊", "药品", "体检"],
    "教育": ["网课", "书籍", "培训"],
    "其他": ["红包", "捐赠", "杂物"],
}
CATEGORY_AMOUNT = {
    "餐饮": (15, 120),
    "交通": (2, 60),
    "住房": (300, 2600),
    "娱乐": (30, 200),
    "购物": (20, 500),
    "医疗": (20, 600),
    "教育": (50, 400),
    "其他": (10, 300),
}

start = date(2026, 1, 1)
end = date(2026, 12, 31)
span = (end - start).days


def random_date() -> date:
    return start + timedelta(days=random.randint(0, span))


rows = []
for category, weight in EXPENSE_CATEGORIES:
    count = round(EXPENSE_ROWS * weight / sum(w for _, w in EXPENSE_CATEGORIES))
    for _ in range(count):
        lo, hi = CATEGORY_AMOUNT[category]
        amount = round(random.uniform(lo, hi), 2)
        rows.append(
            {
                "日期": random_date(),
                "类别": category,
                "描述": random.choice(DESCRIPTIONS[category]),
                "金额": amount,
                "类型": "支出",
            }
        )

# 凑满 92 条（四舍五入可能差 1 条）
while sum(1 for r in rows if r["类型"] == "支出") < EXPENSE_ROWS:
    category = random.choice([c for c, _ in EXPENSE_CATEGORIES])
    lo, hi = CATEGORY_AMOUNT[category]
    rows.append(
        {
            "日期": random_date(),
            "类别": category,
            "描述": random.choice(DESCRIPTIONS[category]),
            "金额": round(random.uniform(lo, hi), 2),
            "类型": "支出",
        }
    )
rows = [r for r in rows if r["类型"] == "支出"][:EXPENSE_ROWS]

for month in range(1, 13):
    rows.append(
        {
            "日期": date(2026, month, 5),
            "类别": "收入",
            "描述": f"{month}月工资",
            "金额": 12000.0,
            "类型": "收入",
        }
    )

rows.sort(key=lambda r: (r["日期"], r["类别"]))

# ---------- 真值 ----------
by_category = defaultdict(float)
by_month = defaultdict(float)
income_total = 0.0
expense_total = 0.0
for r in rows:
    amount = r["金额"]
    if r["类型"] == "收入":
        income_total += amount
        by_month[f"{r['日期'].year}-{r['日期'].month:02d}"] += 0.0
    else:
        expense_total += amount
        by_category[r["类别"]] += amount
        by_month[f"{r['日期'].year}-{r['日期'].month:02d}"] += amount

expected = {
    "rows": len(rows),
    "income_total": round(income_total, 2),
    "expense_total": round(expense_total, 2),
    "net": round(income_total - expense_total, 2),
    "by_category": {k: round(v, 2) for k, v in sorted(by_category.items())},
    "by_month": {k: round(v, 2) for k, v in sorted(by_month.items())},
    "max_expense": round(max(r["金额"] for r in rows if r["类型"] == "支出"), 2),
}

DATA.mkdir(parents=True, exist_ok=True)

# ---------- CSV ----------
header = ["日期", "类别", "描述", "金额", "类型"]
with (DATA / "transactions.csv").open("w", encoding="utf-8-sig", newline="") as f:
    f.write(",".join(header) + "\n")
    for r in rows:
        f.write(
            f'{r["日期"].isoformat()},{r["类别"]},{r["描述"]},{r["金额"]:.2f},{r["类型"]}\n'
        )

# ---------- XLSX ----------
wb = Workbook()
ws = wb.active
ws.title = "流水"
ws.append(header)
for c in ws[1]:
    c.font = Font(bold=True)
for r in rows:
    ws.append(
        [r["日期"], r["类别"], r["描述"], r["金额"], r["类型"]]
    )
for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
    for c in row:
        c.number_format = "yyyy-mm-dd"
for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
    for c in row:
        c.number_format = "#,##0.00"
ws.column_dimensions["A"].width = 12
ws.column_dimensions["B"].width = 10
ws.column_dimensions["C"].width = 18
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 8
ws.freeze_panes = "A2"
wb.save(DATA / "budget-raw.xlsx")

(DATA / "expected.json").write_text(
    json.dumps(expected, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
)
print(json.dumps(expected, ensure_ascii=False, indent=2))