# -*- coding: utf-8 -*-
"""给 Excel/Word/PPT 的 pack.json 补 params 声明（一次性元数据迁移，可重复运行）。

用法: python scripts/pack-params.py
规则:
- 只插 params 块、其余字节原样保留——diff 里只有新增行。
- 参数名必须与适配器里 args.Str/Int/Bool 实际读取的键一致。
"""
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

OP_HEADER = re.compile(r'^    "([^"]+)": \{\s*$')
DESC_LINE = re.compile(r'^      "desc": ')

EXCEL = {
    "open": {
        "path": "工作簿路径，必填",
        "create": "true=文件不存在时新建空白簿",
        "read_only": "true=只读打开",
        "allow_dirty": "true=接管有未保存改动的簿",
    },
    "read": {"range": "区域，如 A1:C10（必填）", "sheet": "工作表名，缺省活动表", "book": "工作簿名/路径，缺省活动簿"},
    "write": {
        "range": "区域，如 A1:C10（必填）",
        "values": "二维数组，行优先；字符串以 = 开头会被当公式",
        "sheet": "工作表名，缺省活动表",
        "book": "工作簿名/路径，缺省活动簿",
    },
    "com": {"steps": '成员链，如 [{"get":"ActiveSheet"},{"get":"Range","args":["A1"]},{"get":"Value2"}]；末步可 call/set'},
    "sort": {
        "range": "要排序的区域（必填）",
        "by": "排序列：列字母/列名，缺省 A",
        "desc": "true=降序",
        "header": "true=首行是表头（默认 true）",
        "allow_formula": "true=允许对含公式的区域排序（会把公式拍平成值）",
        "sheet": "工作表名，缺省活动表",
        "book": "工作簿名/路径，缺省活动簿",
    },
    "dedupe": {
        "range": "区域（必填）",
        "keys": '去重依据列，如 "A,B"（列字母，相对区域左边界；必填）',
        "header": "true=首行是表头（默认 true）",
        "sheet": "工作表名，缺省活动表",
        "book": "工作簿名/路径，缺省活动簿",
    },
    "sheet": {
        "action": "add|select|rename|delete|list，缺省 add",
        "name": "工作表名（add/rename/delete 用）",
        "book": "工作簿名/路径，缺省活动簿",
    },
    "calc": {
        "range": "可选：只重算该区域；缺省重算整簿",
        "sheet": "工作表名，缺省活动表",
        "book": "工作簿名/路径，缺省活动簿",
    },
    "format": {
        "range": "区域（必填）",
        "bold": "true/false",
        "italic": "true/false",
        "size": "字号（磅）",
        "color": "字体色 RRGGBB",
        "bg": "填充色 RRGGBB",
        "number_format": "数字格式，如 0.00 / #,##0.00",
        "wrap": "true=自动换行",
        "align": '对齐，如 "center" 或 "center,bottom"',
        "border": "边框线型，如 thin / medium",
        "sheet": "工作表名，缺省活动表",
        "book": "工作簿名/路径，缺省活动簿",
    },
    "condformat": {
        "range": "区域（必填）",
        "rule": "greater|less|between|formula 等，缺省 greater",
        "operator": "比较运算符（between 等规则用）",
        "formula": "rule=formula 时的判断公式（必填）",
        "color": "命中后的填充色 RRGGBB",
        "clear": "true=清空该区域的条件格式",
        "sheet": "工作表名，缺省活动表",
        "book": "工作簿名/路径，缺省活动簿",
    },
    "chart": {
        "range": "数据区域（必填）",
        "type": "column|bar|line|pie|scatter 等",
        "at": "左上角锚点，缺省 H2",
        "width": "宽（像素，默认 420）",
        "height": "高（像素，默认 280）",
        "sheet": "工作表名，缺省活动表",
        "book": "工作簿名/路径，缺省活动簿",
    },
    "width": {
        "widths": '列宽表：{"A":12,"B":20}',
        "autofit": "true=按内容自动列宽（默认 true）",
        "sheet": "工作表名，缺省活动表",
        "book": "工作簿名/路径，缺省活动簿",
    },
    "freeze": {"cell": "冻结到此格左上，如 B2；A1=取消冻结", "sheet": "工作表名，缺省活动表"},
    "pivot": {
        "source": "源区域，可带表名（数据!A1:G101）（必填）",
        "rows": "行字段（用表头文字）",
        "cols": "列字段",
        "values": "值字段；可 [{field,agg}]",
        "name": "新透视表名",
        "at": "放置位置，缺省 J1",
        "sheet": "放置透视表的工作表，缺省活动表",
    },
    "filter": {
        "range": "区域，缺省 A1",
        "field": "筛选列序号（1=区域第一列，必填）",
        "criteria": '筛选条件，如 ">100"（必填）',
        "operator": "xlAnd|xlOr 等",
        "clear": "true=清除筛选",
        "sheet": "工作表名，缺省活动表",
    },
    "name": {
        "action": "define|delete|list，缺省 define",
        "name": "定义名",
        "refers_to": "引用，如 =Sheet1!$A$1:$B$2",
        "scope": "book|sheet",
        "sheet": "工作表名（scope=sheet 用）",
        "book": "工作簿名/路径，缺省活动簿",
    },
    "validation": {
        "range": "区域（必填）",
        "type": "list|whole|decimal|date|textLength",
        "source": 'list 的取值："甲,乙,丙" 或区域',
        "operator": "between|equal|greater 等",
        "formula1": "下限或值",
        "formula2": "上限",
        "show_input": "true=显示输入提示",
        "input_title": "输入提示标题",
        "input_message": "输入提示内容",
        "show_error": "true=显示错误提示",
        "error_title": "错误提示标题",
        "error_message": "错误提示内容",
        "no_dropdown": "true=隐藏下拉箭头",
        "sheet": "工作表名，缺省活动表",
    },
    "merge": {"range": "区域（必填）", "across": "true=按行合并", "center": "true=合并后居中"},
    "comment": {
        "cell": "单元格/区域，缺省 A1",
        "action": "add|delete，缺省 add",
        "text": "批注文本（add 必填）",
        "sheet": "工作表名，缺省活动表",
    },
    "hyperlink": {
        "cell": "单元格/区域，缺省 A1",
        "address": "链接地址（必填）",
        "text": "显示文本，缺省同地址",
        "sheet": "工作表名，缺省活动表",
    },
    "picture": {
        "path": "图片路径（必填）",
        "at": "左上角锚点，缺省 A1",
        "width": "宽（像素，可选）",
        "height": "高（像素，可选）",
        "sheet": "工作表名，缺省活动表",
    },
    "print": {
        "print_area": "打印区域，如 A1:F20",
        "orientation": "portrait|landscape",
        "paper": "纸张，如 A4",
        "zoom": "缩放百分比",
        "fit_to_width": "true=按宽度缩放到一页",
        "fit_to_height": "true=按高度缩放到一页",
        "title_rows": "重复标题行，如 1:1",
        "center": "true=水平居中",
        "center_vertically": "true=垂直居中",
        "sheet": "工作表名，缺省活动表",
    },
    "save": {"path": "另存路径；缺省保存原文件", "overwrite": "true=允许覆盖", "book": "工作簿名/路径，缺省活动簿"},
    "export_pdf": {
        "path": "输出 PDF 路径（必填）",
        "scope": "sheet|book，缺省 sheet",
        "engine": "auto|excel|libreoffice，缺省 auto",
        "overwrite": "true=允许覆盖",
        "book": "工作簿名/路径，缺省活动簿",
    },
}

WORD = {
    "open": {"path": "文档路径（必填）", "create": "true=不存在则新建"},
    "write": {"text": "要插入的文本（必填）", "at": "start|end，缺省 end"},
    "find": {"text": "要查找的文本（必填）", "case": "true=区分大小写"},
    "replace": {
        "find": "查找文本（必填）",
        "replace": "替换文本（必填）",
        "all": "true=全部替换（默认 true）",
        "case": "true=区分大小写",
    },
    "export": {"path": "输出 PDF 路径（必填）"},
    "save": {"path": "另存路径；缺省保存原文件"},
}

PPT = {
    "open": {"path": "演示文稿路径（必填）", "create": "true=不存在则新建"},
    "read": {"slide": "页码，从 1 起；缺省全部"},
    "add_slide": {
        "layout": "title|title_content|blank，缺省 title_content",
        "title": "标题",
        "body": "正文",
        "index": "插入位置，缺省末尾",
    },
    "delete_slide": {"index": "页号，从 1 起（必填）"},
    "fill": {
        "slide": "页号，从 1 起（必填）",
        "placeholder": "占位符序号/名，如 1 或 title",
        "text": "要写入的文本（必填）",
    },
    "export": {"out": "输出 PDF 路径（必填）", "overwrite": "true=允许覆盖"},
    "save": {"path": "另存路径；缺省保存原文件"},
}

MAP = {
    ROOT / "src" / "Hta.Excel" / "pack.json": EXCEL,
    ROOT / "src" / "Hta.Word" / "pack.json": WORD,
    ROOT / "src" / "Hta.Ppt" / "pack.json": PPT,
}


def render_params(params: dict) -> list[str]:
    """把 params 渲染成 pack.json 里 6 空格缩进的文本行（插在 desc 之后）。"""
    body = json.dumps(params, ensure_ascii=False, indent=2).splitlines()
    lines = ['      "params": {']
    for item in body[1:-1]:
        lines.append('        ' + item.strip())
    lines.append('      },')
    return lines


def op_name_of(line: str):
    m = OP_HEADER.match(line)
    return m.group(1) if m else None


def apply_surgical(path: Path, mapping: dict) -> int:
    """只插入 params 块，其余字节原样保留——diff 里只有新增行。"""
    lines = path.read_text(encoding="utf-8").splitlines(keepends=True)
    out = []
    current = None
    inserted = 0
    for line in lines:
        name = op_name_of(line)
        if name:
            current = name
        out.append(line)
        if current in mapping and DESC_LINE.match(line):
            if not out[-1].rstrip().endswith(","):
                out[-1] = out[-1].rstrip() + ",\n"
            out.extend(item + "\n" for item in render_params(mapping[current]))
            inserted += 1
            current = None
    text = "".join(out)
    json.loads(text)  # 保险：写回前必须仍是合法 JSON
    path.write_text(text, encoding="utf-8")
    return inserted


def main() -> int:
    total = 0
    for path, mapping in MAP.items():
        changed = apply_surgical(path, mapping)
        total += changed
        print(f"{path.relative_to(ROOT)}: 插入 params {changed} 个")
    print(f"合计 {total} 个 op")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())