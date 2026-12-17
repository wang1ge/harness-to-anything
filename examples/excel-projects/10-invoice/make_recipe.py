# -*- coding: utf-8 -*-
"""项目⑩ 发票生成器：下拉选发票号 → INDEX/MATCH 自动取 10 行明细 → 合计/税/总额 → 导出 PDF。"""
import json
from pathlib import Path

BASE = Path(__file__).resolve().parent
LEGAL = ["INV-2024-001", "INV-2024-002", "INV-2024-003", "INV-2024-004", "INV-2024-005",
         "INV-2024-006", "INV-2024-007", "INV-2024-008", "INV-2024-009", "INV-2024-010"]

ops = [
    {"op": "excel.open", "args": {"path": str((BASE / "data" / "invoice-raw.xlsx").as_posix())}},
    {"op": "excel.sheet", "args": {"action": "add", "name": "发票"}},
    {"op": "excel.merge", "args": {"sheet": "发票", "range": "A1:E1", "center": True}},
    {"op": "excel.write", "args": {"sheet": "发票", "range": "A1", "values": [["销 售 发 票"]]}},
    {"op": "excel.format", "args": {"sheet": "发票", "range": "A1", "bold": True, "size": 20, "color": "#1F4E78"}},
    # 抬头信息
    {"op": "excel.write", "args": {"sheet": "发票", "range": "A3", "values": [["客户："]]}},
    {"op": "excel.write", "args": {"sheet": "发票", "range": "A4", "values": [["开票日期："]]}},
    {"op": "excel.write", "args": {"sheet": "发票", "range": "B2", "values": [["INV-2024-001"]]}},
    {"op": "excel.write", "args": {"sheet": "发票", "range": "B3",
        "values": [["=VLOOKUP($B$2,数据!$A$2:$C$101,3,0)"]]}},
    {"op": "excel.write", "args": {"sheet": "发票", "range": "B4",
        "values": [["=VLOOKUP($B$2,数据!$A$2:$C$101,2,0)"]]}},
    {"op": "excel.format", "args": {"sheet": "发票", "range": "B4", "number_format": "yyyy-mm-dd"}},
    {"op": "excel.validation", "args": {"sheet": "发票", "range": "B2", "list": LEGAL}},
    # 明细表头
    {"op": "excel.write", "args": {"sheet": "发票", "range": "A6:E6",
        "values": [["序号", "品名", "数量", "单价", "金额"]]}},
    {"op": "excel.format", "args": {"sheet": "发票", "range": "A6:E6", "bold": True}},
    # 10 行明细：按「发票号|序号」键做精确 INDEX/MATCH
    {"op": "excel.write", "args": {"sheet": "发票", "range": "A7:A16",
        "values": [[i] for i in range(1, 11)]}},
    {"op": "excel.write", "args": {"sheet": "发票", "range": "B7:B16",
        "values": [[f'=IFERROR(INDEX(数据!$D$2:$D$101,MATCH($B$2&"|"&$A{i},数据!$H$2:$H$101,0)),"")']
                   for i in range(7, 17)]}},
    {"op": "excel.write", "args": {"sheet": "发票", "range": "C7:C16",
        "values": [[f'=IFERROR(INDEX(数据!$E$2:$E$101,MATCH($B$2&"|"&$A{i},数据!$H$2:$H$101,0)),"")']
                   for i in range(7, 17)]}},
    {"op": "excel.write", "args": {"sheet": "发票", "range": "D7:D16",
        "values": [[f'=IFERROR(INDEX(数据!$F$2:$F$101,MATCH($B$2&"|"&$A{i},数据!$H$2:$H$101,0)),"")']
                   for i in range(7, 17)]}},
    {"op": "excel.write", "args": {"sheet": "发票", "range": "E7:E16",
        "values": [[f'=IFERROR(C{i}*D{i},"")'] for i in range(7, 17)]}},
    # 合计
    {"op": "excel.write", "args": {"sheet": "发票", "range": "D19:D21",
        "values": [["小计"], ["税额（13%）"], ["价税合计"]]}},
    {"op": "excel.write", "args": {"sheet": "发票", "range": "E19:E21",
        "values": [["=SUM(E7:E16)"], ["=ROUND(E19*0.13,2)"], ["=E19+E20"]]}},
    {"op": "excel.format", "args": {"sheet": "发票", "range": "D19:D21", "bold": True}},
    {"op": "excel.format", "args": {"sheet": "发票", "range": "E19:E21", "bold": True}},
    # 边框 + 数字格式
    {"op": "excel.format", "args": {"sheet": "发票", "range": "A6:E16",
        "border": "thin", "number_format": "#,##0.00"}},
    {"op": "excel.format", "args": {"sheet": "发票", "range": "A7:A16", "number_format": "0"}},
    {"op": "excel.format", "args": {"sheet": "发票", "range": "C7:C16", "number_format": "0"}},
    {"op": "excel.format", "args": {"sheet": "发票", "range": "D7:E21", "number_format": "#,##0.00"}},
    {"op": "excel.format", "args": {"sheet": "发票", "range": "A3:B3", "bold": True}},
    {"op": "excel.width", "args": {"sheet": "发票", "autofit": False,
        "widths": {"A": 6, "B": 24, "C": 8, "D": 11, "E": 12}}},
    {"op": "excel.calc", "args": {"full": True}},
    {"op": "excel.save", "args": {"path": str((BASE / "artifacts" / "invoice-solution.xlsx").as_posix()), "overwrite": True}},
    {"op": "excel.export_pdf", "args": {"sheet": "发票", "path": str((BASE / "artifacts" / "invoice-INV-2024-001.pdf").as_posix()), "engine": "excel"}},
]

(BASE / "recipes" / "10-invoice.json").write_text(
    json.dumps({"purpose": "发票生成器：下拉选择发票号 + INDEX/MATCH 明细 + 税合计 + PDF", "ops": ops},
               ensure_ascii=False, indent=2), encoding="utf-8")
print("ops:", len(ops))