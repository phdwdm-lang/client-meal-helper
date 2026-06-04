#!/usr/bin/env python3
"""Utilities for reading and writing the WorkBuddy Excel workbook."""

from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

USER_SHEET = "用户档案"
ORDER_SHEET = "订单流水"
MEAL_SHEET = "每日标准餐"
SUMMARY_SHEET = "配餐计划汇总表"


class FriendlyError(RuntimeError):
    """用户友好的错误 (区别于底层 IO/ValueError).

    主要用于:
    - WPS 锁文件: 告诉用户"请先关 WPS 再试", 而不是裸 PermissionError
    - 其他可读性更好的错误场景 (后续可扩展)

    调用方可以 try/except FriendlyError 给客户更友好的提示.
    """

# 2.0: 用户档案 sheet 列定义.
# 9 必填 (用户编号, 用户姓名, 午餐目标热量kcal, 晚餐目标热量kcal,
#       午餐配送地址, 晚餐配送地址, 午餐配送时间, 晚餐配送时间, 联系电话)
# + 9 非必填 (身材数据 + 忌口 + 每日可摄入热量kcal + 备注).
# 必填校验在 manage_user_archive.py 里; 校验失败时 AI 反问客户拿值, 不反推.
USER_COLUMNS = [
    "用户编号",
    "用户姓名",
    "性别",
    "年龄",
    "身高cm",
    "体重kg",
    "BMI",
    "体脂率%",
    "忌口",
    "每日可摄入热量kcal",
    "午餐目标热量kcal",
    "晚餐目标热量kcal",
    "午餐配送地址",
    "晚餐配送地址",
    "午餐配送时间",
    "晚餐配送时间",
    "联系电话",
    "备注",
]

# 2.0: 订单流水 sheet 列定义. 一餐一行 (不再用 | 分隔餐次).
# 订单编号 ORD-YYYYMMDD-U001-L/D 是唯一主键, 改单不重新生成.
# 配送地址/配送时间/联系电话 默认从用户档案带, 客户可单次覆盖.
ORDER_COLUMNS = [
    "订单编号",
    "订餐日期",
    "用户编号",
    "用户姓名",
    "订餐餐次",
    "本餐目标热量kcal",
    "配送地址",
    "配送时间",
    "联系电话",
    "用户备注",
]

MEAL_COLUMNS = [
    "日期",
    "餐次",
    "标准餐名称",
    "标准餐热量kcal",
    "食物名称",
    "食物类别",
    "标准重量g",
    "每100g热量kcal",
    "每100g蛋白质g",
    "每100g脂肪g",
    "每100g碳水化合物g",
    "备注",
]

MAIN_SUMMARY_TEMPLATE_ROWS = [
    ["配餐计划汇总表"],
    ["日期", "", "餐次", "", "标准餐名称", "", "标准餐热量kcal", "", "订餐人数", ""],
    [],
    ["一、配餐总量表"],
    ["食物名称", "食物类别", "标准重量g", "总重量g", "每100g热量kcal", "每100g蛋白质g", "每100g脂肪g", "每100g碳水化合物g", "备注"],
    ["", "", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", "", ""],
    [],
    ["二、用户饮食计划表"],
    [
        "用户编号",
        "用户姓名",
        "联系电话",
        "配送地址",
        "配送时间",
        "每日可摄入热量kcal",
        "本餐目标热量kcal",
        "本餐套餐热量kcal",
        "食物一",
        "食物一份量g",
        "食物一热量kcal",
        "本餐总重量g",
        "蛋白质g",
        "脂肪g",
        "碳水化合物g",
        "用户备注",
    ],
    ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
]

FIELD_ALIASES = {
    "用户姓名": ["姓名", "客户姓名", "订餐人"],
    "联系电话": ["手机号", "手机号码", "电话"],
    "配送地址": ["地址", "送餐地址", "收货地址"],
    "配送时间": ["送达时间", "送餐时间", "配送时段"],
    "用户备注": ["客户备注", "饮食备注"],
    "订餐餐次": ["订餐时段", "午晚餐"],
}

NS = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL_NS = {"rel": "http://schemas.openxmlformats.org/package/2006/relationships"}


def normalize_header(value: object) -> str:
    text = "" if value is None else str(value)
    text = text.replace("\u3000", " ")
    return re.sub(r"\s+", "", text).strip()


def canonical_map(columns: list[str]) -> dict[str, str]:
    mapping: dict[str, str] = {}
    for column in columns:
        mapping[normalize_header(column)] = column
        for alias in FIELD_ALIASES.get(column, []):
            mapping[normalize_header(alias)] = column
    return mapping


def col_index(cell_ref: str) -> int:
    letters = re.match(r"^[A-Z]+", cell_ref)
    if not letters:
        return 0
    value = 0
    for char in letters.group(0):
        value = value * 26 + ord(char) - ord("A") + 1
    return value - 1


def col_name(index: int) -> str:
    name = ""
    while index:
        index, rem = divmod(index - 1, 26)
        name = chr(65 + rem) + name
    return name


def escape_xml(value: object) -> str:
    text = "" if value is None else str(value)
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    values: list[str] = []
    for si in root.findall("main:si", NS):
        parts = [node.text or "" for node in si.findall(".//main:t", NS)]
        values.append("".join(parts))
    return values


def sheet_targets(zf: zipfile.ZipFile) -> dict[str, str]:
    workbook = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in rels.findall("rel:Relationship", REL_NS)
        if rel.attrib.get("Type", "").endswith("/worksheet")
    }
    targets: dict[str, str] = {}
    for sheet in workbook.findall("main:sheets/main:sheet", NS):
        name = sheet.attrib["name"]
        rid = sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
        target = rid_to_target[rid]
        targets[name] = "xl/" + target.lstrip("/")
    return targets


def cell_text(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return "".join(t.text or "" for t in cell.findall(".//main:t", NS))
    value = cell.find("main:v", NS)
    if value is None or value.text is None:
        return ""
    if cell_type == "s":
        try:
            return shared_strings[int(value.text)]
        except (ValueError, IndexError):
            return ""
    return value.text


def read_sheet_rows(zf: zipfile.ZipFile, target: str, shared_strings: list[str]) -> list[list[str]]:
    root = ET.fromstring(zf.read(target))
    rows: list[list[str]] = []
    for row in root.findall("main:sheetData/main:row", NS):
        values: list[str] = []
        for cell in row.findall("main:c", NS):
            idx = col_index(cell.attrib.get("r", "A1"))
            while len(values) <= idx:
                values.append("")
            values[idx] = cell_text(cell, shared_strings)
        while values and values[-1] == "":
            values.pop()
        rows.append(values)
    return rows


def row_to_dicts(rows: list[list[str]], columns: list[str], sheet_name: str) -> tuple[list[dict[str, str]], list[str]]:
    warnings: list[str] = []
    if not rows:
        raise ValueError(f"{sheet_name} missing header row")
    header = rows[0]
    lookup = canonical_map(columns)
    index_by_column: dict[str, int] = {}
    unknown_headers: list[str] = []
    for idx, value in enumerate(header):
        normalized = normalize_header(value)
        if not normalized:
            continue
        if normalized in lookup:
            index_by_column[lookup[normalized]] = idx
        else:
            unknown_headers.append(str(value))
    missing = [column for column in columns if column not in index_by_column]
    if missing:
        raise ValueError(f"{sheet_name} missing required headers: {', '.join(missing)}")
    if unknown_headers:
        warnings.append(f"{sheet_name} has unsupported headers in first-version structure: {', '.join(unknown_headers)}")

    data: list[dict[str, str]] = []
    for raw in rows[1:]:
        if not any(str(value).strip() for value in raw):
            continue
        row: dict[str, str] = {}
        for column in columns:
            idx = index_by_column[column]
            row[column] = str(raw[idx]).strip() if idx < len(raw) else ""
        data.append(row)
    return data, warnings


def read_business_workbook(path: Path) -> tuple[dict[str, Any], list[str]]:
    if not path.exists():
        raise ValueError(f"Missing workbook file: {path}")
    warnings: list[str] = []
    with zipfile.ZipFile(path) as zf:
        targets = sheet_targets(zf)
        # Main workbook carries three long-lived business sheets (2.0):
        # 用户档案 / 订单流水 / 每日标准餐. Per-day summary templates live in
        # MAIN_SUMMARY_TEMPLATE_ROWS, not as a base sheet inside the main workbook.
        for name in [USER_SHEET, ORDER_SHEET, MEAL_SHEET]:
            if name not in targets:
                raise ValueError(f"配餐工作表.xlsx missing sheet: {name}")
        shared_strings = read_shared_strings(zf)
        user_rows, user_warnings = row_to_dicts(read_sheet_rows(zf, targets[USER_SHEET], shared_strings), USER_COLUMNS, USER_SHEET)
        order_rows, order_warnings = row_to_dicts(read_sheet_rows(zf, targets[ORDER_SHEET], shared_strings), ORDER_COLUMNS, ORDER_SHEET)
        meal_rows, meal_warnings = row_to_dicts(read_sheet_rows(zf, targets[MEAL_SHEET], shared_strings), MEAL_COLUMNS, MEAL_SHEET)
        warnings.extend(user_warnings)
        warnings.extend(order_warnings)
        warnings.extend(meal_warnings)
    return {"表格名称": "配餐工作表", "sheets": {USER_SHEET: user_rows, ORDER_SHEET: order_rows, MEAL_SHEET: meal_rows}, "meta": {}}, warnings


def rows_from_dicts(rows: list[dict[str, Any]], columns: list[str]) -> list[list[object]]:
    return [columns, *[[row.get(column, "") for column in columns] for row in rows]]


def main_workbook_rows(workbook: dict[str, Any], generated_sheets: list[tuple[str, list[list[object]]]] | None = None) -> list[tuple[str, list[list[object]]]]:
    """Build sheet rows for the main 配餐工作表.xlsx.

    The main workbook carries three long-lived business sheets (2.0):
    用户档案 / 订单流水 / 每日标准餐. The 配餐计划汇总表 base template
    lives only as MAIN_SUMMARY_TEMPLATE_ROWS in this module, used by the
    generator when writing day-level summary workbooks. Per-day generated
    sheets are appended to a *separate* 汇总表/yyyy-MM/ file, not into the
    main workbook.
    """
    sheets = workbook["sheets"]
    rows = [
        (USER_SHEET, rows_from_dicts(sheets.get(USER_SHEET, []), USER_COLUMNS)),
        (ORDER_SHEET, rows_from_dicts(sheets.get(ORDER_SHEET, []), ORDER_COLUMNS)),
        (MEAL_SHEET, rows_from_dicts(sheets.get(MEAL_SHEET, []), MEAL_COLUMNS)),
    ]
    if generated_sheets:
        rows.extend(generated_sheets)
    return rows


def main_workbook_col_widths(sheet_name: str, max_cols: int) -> list[int]:
    widths_by_sheet = {
        # 2.0 用户档案 (18 列): 用户编号, 用户姓名, 性别, 年龄, 身高cm, 体重kg,
        # BMI, 体脂率%, 忌口, 每日可摄入热量kcal, 午餐目标热量kcal,
        # 晚餐目标热量kcal, 午餐配送地址, 晚餐配送地址, 午餐配送时间,
        # 晚餐配送时间, 联系电话, 备注
        USER_SHEET: [10, 12, 8, 8, 10, 10, 8, 10, 16, 18, 18, 18, 32, 32, 16, 16, 14, 30],
        # 2.0 订单流水 (10 列): 订单编号, 订餐日期, 用户编号, 用户姓名,
        # 订餐餐次, 本餐目标热量kcal, 配送地址, 配送时间, 联系电话, 用户备注
        ORDER_SHEET: [24, 14, 10, 12, 10, 18, 32, 16, 14, 28],
        MEAL_SHEET: [12, 10, 18, 16, 18, 12, 12, 16, 16, 14, 18, 30],
        SUMMARY_SHEET: [12, 10, 18, 16, 12, 10, 12, 14, 32, 16, 18, 18, 18, 16, 16, 16],
    }
    widths = widths_by_sheet.get(sheet_name, [14, 14, 18, 16, 14, 14, 16, 16, 28, 16, 18, 18, 18, 14, 12, 12, 16, 22])
    return widths + [14] * max(max_cols - len(widths), 0)


def input_header_style(sheet_name: str, value: str) -> int:
    if sheet_name == USER_SHEET:
        if value in {"性别", "年龄", "身高cm", "体重kg", "BMI", "体脂率%"}:
            return 6
        if value in {"忌口", "备注"}:
            return 5
        return 4
    if sheet_name == ORDER_SHEET:
        # 2.0 订单流水的备注列用黄色 header (5), 其他用浅色 (4)
        if value == "用户备注":
            return 5
        return 4
    if sheet_name == MEAL_SHEET:
        if value == "食物类别":
            return 6
        if value == "备注":
            return 5
        return 4
    return 4


def cell_style(sheet_name: str, row_idx: int, row: list[object], col_idx: int) -> int:
    first = str(row[0]) if row else ""
    value = str(row[col_idx - 1]) if col_idx <= len(row) else ""
    if first == "配餐计划汇总表":
        return 1
    if first == "一、配餐总量表":
        return 2
    if first == "二、用户饮食计划表":
        return 3
    if sheet_name in {USER_SHEET, ORDER_SHEET, MEAL_SHEET} and row_idx == 1:
        return input_header_style(sheet_name, value)
    if value in {"用户备注", "备注"}:
        return 5
    # Row 5 of the SUMMARY_SHEET template is the 配餐总量表 header (食物名称...).
    # Match by first-cell content rather than by hard row index — a data row
    # whose first cell happens to be at row 5 (e.g. U004 in 配餐工作表.xlsx)
    # must NOT pick up the header style.
    if first == "食物名称" or (row_idx > 1 and any(str(item).startswith("食物一") for item in row)):
        return 4
    if row_idx == 1:
        return 4
    return 0


def row_height(sheet_name: str, row: list[object], row_idx: int) -> int:
    first = str(row[0]) if row else ""
    if first == "配餐计划汇总表":
        return 38
    if sheet_name in {USER_SHEET, ORDER_SHEET, MEAL_SHEET} and row_idx == 1:
        return 42
    if first in {"一、配餐总量表", "二、用户饮食计划表"}:
        return 36
    if not any(str(item) for item in row):
        return 18
    if any(str(item).startswith("食物一") for item in row) or first in {"食物名称", "用户编号", "用户姓名"}:
        return 50
    return 42


def sheet_xml(sheet_name: str, rows: list[list[object]], hidden_cols: list[tuple[int, int]] | None = None) -> str:
    max_cols = max((len(r) for r in rows), default=1)
    widths = main_workbook_col_widths(sheet_name, max_cols)
    hidden_set = _hidden_set_from_ranges(hidden_cols, max_cols)

    # Pre-scan: identify user-table data rows and the food-group column
    # ranges so we can color each food group distinctly. 8 base columns +
    # trailing 5 are outside the food group area; the food groups span
    # col 9..(8+6*max_food_groups) and 6 cols per group.
    user_table_rows: set[int] = set()
    food_col_to_group: dict[int, int] = {}
    for i, row in enumerate(rows):
        if row and len(row) > 1 and row[0] == "用户编号" and "用户姓名" in row:
            for j in range(i + 1, len(rows)):
                if rows[j] and rows[j][0]:
                    user_table_rows.add(j + 1)
            for g in range(1, 7):  # 1..6 food groups
                base_col = 8 + 6 * (g - 1) + 1
                for c in range(base_col, base_col + 6):
                    food_col_to_group[c] = g
            break

    cols_parts: list[str] = []
    for idx, width in enumerate(widths, 1):
        is_hidden = idx in hidden_set
        cols_parts.append(
            f'<col min="{idx}" max="{idx}" width="{width}" customWidth="1"'
            + (' hidden="1"' if is_hidden else '')
            + '/>'
        )
    cols = "".join(cols_parts)
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        f'<dimension ref="A1:{col_name(max_cols)}{max(len(rows), 1)}"/>',
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>',
        f"<cols>{cols}</cols>",
        "<sheetData>",
    ]
    for row_idx, row in enumerate(rows, 1):
        cells = []
        for col_idx, value in enumerate(row, 1):
            ref = f"{col_name(col_idx)}{row_idx}"
            if row_idx in user_table_rows and col_idx in food_col_to_group:
                style = 6 + food_col_to_group[col_idx]  # styles 7..12
            else:
                style = cell_style(sheet_name, row_idx, row, col_idx)
            style_attr = f' s="{style}"' if style else ""
            # Formula support: a value that is a string starting with `=` is
            # written as an Excel formula. The cached value (the result of the
            # formula) is written alongside so WPS/Excel can display it before
            # recomputing.
            if isinstance(value, str) and value.startswith("="):
                formula_body = escape_xml(value[1:])
                cached = escape_xml(_formula_cached_display(value))
                cells.append(
                    f'<c r="{ref}"{style_attr}><f>{formula_body}</f><v>{cached}</v></c>'
                )
            else:
                cells.append(f'<c r="{ref}"{style_attr} t="inlineStr"><is><t>{escape_xml(value)}</t></is></c>')
        parts.append(f'<row r="{row_idx}" ht="{row_height(sheet_name, row, row_idx)}" customHeight="1">{"".join(cells)}</row>')
    parts.append("</sheetData></worksheet>")
    return "".join(parts)


def _hidden_set_from_ranges(ranges: list[tuple[int, int]] | None, max_cols: int) -> set[int]:
    out: set[int] = set()
    if not ranges:
        return out
    for start, end in ranges:
        s = max(1, min(start, max_cols))
        e = max(1, min(end, max_cols))
        for c in range(s, e + 1):
            out.add(c)
    return out


def _formula_cached_display(value: object) -> str:
    """Best-effort cached value for a formula string. We don't actually
    evaluate formulas — for `=SUM(...)` and `=A1+B1` patterns this is used
    only as a display fallback before the spreadsheet engine recomputes."""
    return "0"


def write_xlsx(path: Path, sheets: list[tuple[str, list[list[object]]]], hidden_cols_per_sheet: dict[str, list[tuple[int, int]]] | None = None) -> None:
    content_types = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    for idx in range(1, len(sheets) + 1):
        content_types.append(f'<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    content_types.append("</Types>")

    workbook_sheets = "".join(f'<sheet name="{escape_xml(name)}" sheetId="{idx}" r:id="rId{idx}"/>' for idx, (name, _) in enumerate(sheets, 1))
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{workbook_sheets}</sheets></workbook>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook_rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for idx in range(1, len(sheets) + 1):
        workbook_rels.append(f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>')
    workbook_rels.append(f'<Relationship Id="rId{len(sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    workbook_rels.append("</Relationships>")
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="3">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="14"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font>'
        '</fonts>'
        '<fills count="14">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        # 2: title bg, 3: 一、配餐总量表, 4: 二、用户饮食计划表, 5: yellow, 6: pink, 7: gray
        '<fill><patternFill patternType="solid"><fgColor rgb="FFB7DEE8"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFCE4D6"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFD9EAD3"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFE599"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF4CCCC"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFD9D9D9"/><bgColor indexed="64"/></patternFill></fill>'
        # 8-13: six food group colors (low-saturation, distinguishable)
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF8E8DC"/><bgColor indexed="64"/></patternFill></fill>'  # 食物一 米色
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE8F0E0"/><bgColor indexed="64"/></patternFill></fill>'  # 食物二 绿
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE0EBF5"/><bgColor indexed="64"/></patternFill></fill>'  # 食物三 蓝
        '<fill><patternFill patternType="solid"><fgColor rgb="FFEEE5F0"/><bgColor indexed="64"/></patternFill></fill>'  # 食物四 紫
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFAF0D8"/><bgColor indexed="64"/></patternFill></fill>'  # 食物五 黄
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE5F0EB"/><bgColor indexed="64"/></patternFill></fill>'  # 食物六 青
        '</fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="13">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        # 1: title row
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        # 2: 一、配餐总量表
        '<xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        # 3: 二、用户饮食计划表
        '<xf numFmtId="0" fontId="2" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        # 4: yellow header
        '<xf numFmtId="0" fontId="2" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        # 5: pink header
        '<xf numFmtId="0" fontId="2" fillId="6" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        # 6: gray header
        '<xf numFmtId="0" fontId="2" fillId="7" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        # 7-12: six food group colors (low-saturation)
        '<xf numFmtId="0" fontId="0" fillId="8" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="9" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="10" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="11" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="12" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="13" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '</cellXfs>'
        "</styleSheet>"
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    # 2.2 起: WPS 锁文件友好提示. WPS / Excel 打开 xlsx 时会创建 `~${filename}` 锁文件.
    # 写文件前检测锁文件存在 → raise FriendlyError 告诉用户先关 WPS, 避免 PermissionError 难懂.
    lock_path = path.with_name(f"~${path.name}")
    if lock_path.exists():
        raise FriendlyError(
            f"WPS 还在打开 {path.name}, 请先关 WPS 再试. "
            f"锁文件路径: {lock_path}"
        )
    temp_path = path.with_name(f".{path.name}.tmp")
    hidden_lookup = hidden_cols_per_sheet or {}
    with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "".join(content_types))
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", "".join(workbook_rels))
        zf.writestr("xl/styles.xml", styles)
        for idx, (sheet_name, rows) in enumerate(sheets, 1):
            hc = hidden_lookup.get(sheet_name)
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", sheet_xml(sheet_name, rows, hidden_cols=hc))
    temp_path.replace(path)


def inspect_workbook(path: Path) -> dict[str, Any]:
    workbook, warnings = read_business_workbook(path)
    return {
        "workbook": str(path),
        "sheets": {
            USER_SHEET: {"rows": len(workbook["sheets"][USER_SHEET]), "requiredHeaders": USER_COLUMNS},
            ORDER_SHEET: {"rows": len(workbook["sheets"][ORDER_SHEET]), "requiredHeaders": ORDER_COLUMNS},
            MEAL_SHEET: {"rows": len(workbook["sheets"][MEAL_SHEET]), "requiredHeaders": MEAL_COLUMNS},
        },
        "summaryTemplate": {
            "source": "MAIN_SUMMARY_TEMPLATE_ROWS (in-code constant)",
            "note": "Base template lives in code, not as a sheet inside 配餐工作表.xlsx",
        },
        "warnings": warnings,
        "errors": [],
    }


def dump_json(data: dict[str, Any]) -> str:
    return json.dumps(data, ensure_ascii=False, indent=2)
