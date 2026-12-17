# -*- coding: utf-8 -*-
"""项目⑤ 动态图表：OFFSET 定义名称 + 下拉框切换窗口 + 折线图。"""
import json
from pathlib import Path

BASE = Path(__file__).resolve().parent


def op(_name, **args):
    return {"op": f"excel.{_name}", "args": args}


OPS = [
    op("open", path=str((BASE / "data" / "dynamic-raw.xlsx").as_posix())),
    # 下拉框：销售额 / 利润
    op("validation", sheet="看板", range="B2", list=["销售额", "利润"]),
    # 图表辅助区（A5:B105）：A 列引用周次，B 列按 B2 用 IF 切换指标
    op("write", sheet="看板", range="A6:A105", values=[[f"=数据!A{i}"] for i in range(2, 102)]),
    op("write", sheet="看板", range="B6:B105", values=[[f'=IF($B$2="销售额",数据!B{i},数据!C{i})'] for i in range(2, 102)]),
    op("chart", sheet="看板", name="指标趋势", type="line", range="A5:B105", at="D5",
       title="100 周趋势（下拉框切换 销售额/利润）"),
    op("format", sheet="看板", range="A2", bold=True),
    op("width", sheet="看板", autofit=False, widths={"A": 12, "B": 12, "C": 12, "D": 12}),
    op("save", path=str((BASE / "artifacts" / "dynamic-solution.xlsx").as_posix()), overwrite=True),
]

(BASE / "recipes" / "05-dynamic-chart.json").write_text(
    json.dumps({"purpose": "动态图表：下拉框 + OFFSET 命名区域 + 折线图", "ops": OPS},
               ensure_ascii=False, indent=2),
    encoding="utf-8")
print("ops:", len(OPS))