# -*- coding: utf-8 -*-
"""项目③ 运费计算器：体积重 + 续重公式 + 统计 + 图表。"""
import json
from pathlib import Path

BASE = Path(__file__).resolve().parent


def op(_name, **args):
    return {"op": f"excel.{_name}", "args": args}


ops = [
    op("open", path=str((BASE / "data" / "shipping-raw.xlsx").as_posix())),
    # 运费结果：逐行公式
    op("write", sheet="运费结果", range="A2:A101", values=[[f"=运费!A{i}"] for i in range(2, 102)]),
    op("write", sheet="运费结果", range="B2:B101", values=[[f"=运费!B{i}"] for i in range(2, 102)]),
    op("write", sheet="运费结果", range="C2:C101", values=[[f"=运费!C{i}"] for i in range(2, 102)]),
    op("write", sheet="运费结果", range="D2:D101", values=[[f"=ROUND(MAX(运费!H{i},运费!E{i}*运费!F{i}*运费!G{i}/6000),2)"] for i in range(2, 102)]),
    op("write", sheet="运费结果", range="E2:E101", values=[[
        f'=IF(D{i}<=VLOOKUP(C{i},运费参数!A:B,2,FALSE),VLOOKUP(C{i},运费参数!A:C,3,FALSE),'
        f'VLOOKUP(C{i},运费参数!A:C,3,FALSE)+(D{i}-VLOOKUP(C{i},运费参数!A:B,2,FALSE))*VLOOKUP(C{i},运费参数!A:D,4,FALSE))'
    ] for i in range(2, 102)]),
    op("write", sheet="运费结果", range="F2:F101", values=[[f"=ROUND(运费!I{i}*0.003,2)"] for i in range(2, 102)]),
    op("write", sheet="运费结果", range="G2:G101", values=[[f"=ROUND(E{i}+F{i},2)"] for i in range(2, 102)]),
    op("write", sheet="运费结果", range="H2:H101", values=[[f"=VLOOKUP(C{i},运费参数!A:E,5,FALSE)"] for i in range(2, 102)]),
    op("format", sheet="运费结果", range="D2:D101", number_format="#,##0.00"),
    op("format", sheet="运费结果", range="E2:F101", number_format="¥#,##0.00"),
    op("format", sheet="运费结果", range="G2:G101", number_format="¥#,##0.00", bold=True),
    # 统计
    op("write", sheet="统计", range="A3:A6", values=[["标准快递"], ["顺丰特快"], ["普通物流"], ["同城当日"]]),
    op("write", sheet="统计", range="B3:B6", values=[[f"=COUNTIF(运费结果!C2:C101,A{i})"] for i in range(3, 7)]),
    op("write", sheet="统计", range="C3:C6", values=[[f"=ROUND(SUMIF(运费结果!C2:C101,A{i},运费结果!G2:G101),2)"] for i in range(3, 7)]),
    op("write", sheet="统计", range="D3:D6", values=[[f"=ROUND(C{i}/B{i},2)"] for i in range(3, 7)]),
    op("write", sheet="统计", range="F3:F5", values=[["纸箱"], ["木箱"], ["编织袋"]]),
    op("write", sheet="统计", range="G3:G5", values=[[f"=COUNTIF(运费!D2:D101,F{i})"] for i in range(3, 6)]),
    op("write", sheet="统计", range="H3:H5", values=[[f"=ROUND(SUMIF(运费结果!D2:D101,F{i},运费结果!G2:G101),2)"] for i in range(3, 6)]),
    op("format", sheet="统计", range="B2:B6", number_format="#,##0"),
    op("format", sheet="统计", range="C2:D6", number_format="¥#,##0.00"),
    op("format", sheet="统计", range="G2:H5", number_format="¥#,##0.00"),
    op("write", sheet="统计", range="A8", values=[["运费构成：各运输方式与包装方式"]]),
    op("format", sheet="统计", range="A8", bold=True, size=12),
    op("chart", sheet="统计", name="运输方式对比", type="column", range="A2:C6", at="A10", title="各运输方式单数与总费用"),
    op("chart", sheet="统计", name="包装费用", type="pie", range="F2:G5", at="F10", title="包装方式占比", byColumns=True),
    op("width", sheet="统计", autofit=False, widths={"A": 14, "B": 8, "C": 14, "D": 10, "F": 12, "G": 8, "H": 14}),
    op("width", sheet="运费结果", autofit=False, widths={"A": 12, "B": 9, "C": 12, "D": 12, "E": 11, "F": 10, "G": 11, "H": 10}),
    op("save", path=str((BASE / "artifacts" / "shipping-solution.xlsx").as_posix()), overwrite=True),
]

(BASE / "recipes" / "03-shipping-cost.json").write_text(
    json.dumps({"purpose": "运费计算器：体积重/续重/保价/统计/图表", "ops": ops}, ensure_ascii=False, indent=2),
    encoding="utf-8")
print("ops:", len(ops))