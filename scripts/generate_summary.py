#!/usr/bin/env python3
"""Generate (or update in-place) a per-day 汇总表 workbook.

Output layout:

  <workspace>/汇总表/yyyy-MM/YYYY-MM-DD_汇总表.xlsx

The workbook contains one sheet per ordered meal slot on the target date,
named ``YYYY-MM-DD 午餐`` and/or ``YYYY-MM-DD 晚餐``.

Behaviour:
  * If the target file does not exist, it is created from the current
    main-workbook state (full content for the requested slot(s)).
  * If the target file already exists, each slot sheet is diffed against
    the current main-workbook state and updated in place:
      - rows with new ``用户编号`` are appended
      - rows whose ``用户编号`` no longer orders that slot are removed
      - rows whose computed values changed have their cells updated
      - all rows are re-sorted by ``用户编号`` ascending on every run
  * Use ``--dry-run`` to print the structured diff to stdout without
    writing any file.

The script is intentionally pure CLI: it does not talk to Mavis. Mavis
reads the diff and presents it to the customer for confirmation.
"""

from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Any

from generate_meal_outputs import (
    build_foods,
    build_user_meals,
    chinese_number,
    col_name,
    detect_slots,
    format_date,
    load_workbook,
    normalize_rows,
    require_columns,
)
from meal_workbook_excel import (
    MEAL_SHEET,
    ORDER_COLUMNS,
    ORDER_SHEET,
    read_sheet_rows,
    read_shared_strings,
    sheet_targets,
    write_xlsx,
)

DEFAULT_WORKSPACE = "配餐工作区"
WORKBOOK_FILE = "配餐工作表.xlsx"
SUMMARY_DIR = "汇总表"

# Required fields Mavis checks before generating 汇总表 / 标签表. 2.0: 数据源是
# 订单流水 (10 列). create-order 自己做 9 必填全 ok 才能录订单的前置检查, 所以
# 这里只列骨架 (不 raise on missing columns).
REQUIRED_ORDER = [
    "订单编号",
    "订餐日期",
    "用户编号",
    "用户姓名",
    "订餐餐次",
    "本餐目标热量kcal",
    "配送地址",
    "配送时间",
    "联系电话",
]

# Summary data row columns. Per food we keep 6 columns:
#   食物X, 食物X份量g, 食物X热量kcal, 食物X蛋白质g, 食物X脂肪g, 食物X碳水g
# The base per-100g values live in the 配餐总量表 at the top of the same
# sheet (9 columns: 食物名称, 食物类别, 标准重量g, 总重量g, 每100g热量kcal,
# 每100g蛋白质g, 每100g脂肪g, 每100g碳水化合物g, 备注). Per-food derived
# columns are Excel formulas: =VLOOKUP(食物X, $A:$I, <col>, FALSE) * 份量g/100
# so the customer only edits 份量g and everything refreshes.
#
# 2.0: 删掉 1.0 时代的 "每日可摄入热量kcal" 列 (订单行没这字段, 避免冗余).
# 这字段是参考值, 写在用户档案 sheet, 不需要重复进汇总表.
SUMMARY_DATA_BASE = [
    "用户编号",
    "用户姓名",
    "联系电话",
    "配送地址",
    "配送时间",
    "本餐目标热量kcal",
    "本餐套餐热量kcal",
]
SUMMARY_DATA_TRAILING = [
    "本餐总重量g",
    "蛋白质g",
    "脂肪g",
    "碳水化合物g",
    "用户备注",
]
# Column index in 配餐总量表 ($A:$I) for each macro.
SUMMARY_NUTRIENT_COL = {"calories": 5, "protein": 6, "fat": 7, "carbs": 8}


def food_group_columns(n: str) -> list[str]:
    """Return the 6 column names for food group N (e.g. '一')."""
    return [
        f"食物{n}",
        f"食物{n}份量g",
        f"食物{n}热量kcal",
        f"食物{n}蛋白质g",
        f"食物{n}脂肪g",
        f"食物{n}碳水g",
    ]


def resolve_path(workspace: Path, path: str | Path) -> Path:
    parsed = Path(path).expanduser()
    return parsed if parsed.is_absolute() else workspace / parsed


def summary_data_columns(max_foods: int) -> list[str]:
    columns = SUMMARY_DATA_BASE[:]
    for idx in range(1, max_foods + 1):
        n = chinese_number(idx)
        columns.extend(food_group_columns(n))
    columns.extend(SUMMARY_DATA_TRAILING)
    return columns


def user_meal_to_data_row(user_meal, max_foods: int) -> dict[str, Any]:
    """Convert a UserMeal into a flat data row dict.

    Per food we write 6 columns: 名称 (static), 份量g (static, customer-
    editable), and 4 derived cells (placeholders — replaced by Excel
    formulas in `apply_user_table_formulas`).
    """
    order = user_meal.order
    row: dict[str, Any] = {
        "用户编号": order.get("用户编号", ""),
        "用户姓名": order.get("用户姓名", ""),
        "联系电话": order.get("联系电话", ""),
        "配送地址": order.get("配送地址", ""),
        "配送时间": order.get("配送时间", ""),
        "本餐目标热量kcal": round(user_meal.target_calories),
        # Aggregate cells (placeholders; filled in by apply_user_table_formulas)
        "本餐套餐热量kcal": "",
        "本餐总重量g": "",
        "蛋白质g": "",
        "脂肪g": "",
        "碳水化合物g": "",
        "用户备注": order.get("用户备注", ""),
    }
    for idx in range(1, max_foods + 1):
        n = chinese_number(idx)
        cols = food_group_columns(n)
        if idx <= len(user_meal.foods):
            actual = user_meal.foods[idx - 1]
            row[cols[0]] = actual["食物名称"]   # 食物X
            row[cols[1]] = actual["最终分量g"]  # 食物X份量g
            row[cols[2]] = ""                  # 食物X热量kcal (formula)
            row[cols[3]] = ""                  # 食物X蛋白质g (formula)
            row[cols[4]] = ""                  # 食物X脂肪g (formula)
            row[cols[5]] = ""                  # 食物X碳水g (formula)
        else:
            for col in cols:
                row[col] = ""
    return row


def summary_sheet_rows_from_data(
    target_date: str,
    slot: str,
    meal_name: str,
    standard_calories: float,
    foods: list[Any],
    user_meals: list[Any],
) -> list[list[object]]:
    """Build the full two-section rows for one slot sheet. The 配餐总量表
    is informational; the 用户饮食计划表 puts per-100g base values next
    to the editable 份量g so formulas can derive every downstream value."""
    food_totals: dict[str, int] = defaultdict(int)
    for um in user_meals:
        for actual in um.foods:
            food_totals[str(actual["食物名称"])] += int(actual["最终分量g"])

    # User-table food column list uses the new 10-column layout.
    food_columns: list[str] = []
    for idx in range(1, len(foods) + 1):
        food_columns.extend(food_group_columns(chinese_number(idx)))

    rows: list[list[object]] = [
        ["配餐计划汇总表"],
        ["日期", target_date, "餐次", slot, "标准餐名称", meal_name, "标准餐热量kcal", round(standard_calories), "订餐人数", len(user_meals)],
        [],
        ["一、配餐总量表"],
        ["食物名称", "食物类别", "标准重量g", "总重量g", "每100g热量kcal", "每100g蛋白质g", "每100g脂肪g", "每100g碳水化合物g", "备注"],
    ]
    for food in foods:
        rows.append([
            food.name,
            food.category,
            round(food.standard_weight),
            food_totals[food.name],
            food.calories_per_100g,
            food.protein_per_100g,
            food.fat_per_100g,
            food.carbs_per_100g,
            food.note,
        ])
    rows.extend([[], ["二、用户饮食计划表"]])
    rows.append([
        "用户编号",
        "用户姓名",
        "联系电话",
        "配送地址",
        "配送时间",
        "本餐目标热量kcal",
        "本餐套餐热量kcal",
        *food_columns,
        "本餐总重量g",
        "蛋白质g",
        "脂肪g",
        "碳水化合物g",
        "用户备注",
    ])
    user_table_header_idx = len(rows) - 1
    for um in user_meals:
        food_values: list[object] = []
        for actual in um.foods:
            food_values.extend([
                actual["食物名称"],
                actual["最终分量g"],
                # 4 derived cells (placeholders; replaced by formula)
                "", "", "", "",
            ])
        order = um.order
        rows.append([
            order["用户编号"],
            order["用户姓名"],
            order.get("联系电话", ""),
            order.get("配送地址", ""),
            order.get("配送时间", ""),
            round(um.target_calories),
            # placeholder for 本餐套餐热量kcal — replaced by formula
            "",
            *food_values,
            # placeholders for the four trailing aggregate cells
            "", "", "", "",
            order.get("用户备注", ""),
        ])

    apply_user_table_formulas(rows, food_groups=len(foods))
    return rows


def read_existing_summary_sheets(path: Path) -> dict[str, list[list[str]]]:
    """Read a summary workbook. Returns {sheet_name: [raw rows...]}.

    Each row is a list of strings in the same column order as the template.
    """
    import zipfile
    from xml.etree import ElementTree as ET
    with zipfile.ZipFile(path) as zf:
        ss = read_shared_strings(zf)
        targets = sheet_targets(zf)
        out: dict[str, list[list[str]]] = {}
        for name, target in targets.items():
            out[name] = read_sheet_rows(zf, target, ss)
    return out


def extract_data_rows_from_sheet(raw_rows: list[list[str]], max_foods: int) -> list[dict[str, str]]:
    """Convert raw sheet rows into a list of data-row dicts keyed by column name.

    Skips title/info/total-table/header rows. The user table starts after
    the "二、用户饮食计划表" row. We pick the first row that has data in all
    of the base columns (用户编号, 用户姓名, ...) and treat it as the header.
    """
    columns = summary_data_columns(max_foods)
    # find header row
    header_idx = None
    for i, row in enumerate(raw_rows):
        if row and row[0] == "用户编号" and "用户姓名" in row:
            header_idx = i
            break
    if header_idx is None:
        return []
    out: list[dict[str, str]] = []
    for row in raw_rows[header_idx + 1:]:
        if not row or not row[0]:
            continue
        out.append({columns[i]: (row[i] if i < len(row) else "") for i in range(len(columns))})
    return out


def compute_diff(existing_rows: list[dict[str, str]], new_rows: list[dict[str, str]]) -> dict[str, Any]:
    """Compute a per-slot diff: {add: [...], remove: [user_ids], modify: [...]}.

    Formula cells (per-food 热量/蛋白质/脂肪/碳水 + 5 row aggregates) are
    written with an empty string placeholder by user_meal_to_data_row and
    replaced by an Excel formula in apply_user_table_formulas. The existing
    xlsx stores the formula's cached display value (usually "0" before the
    spreadsheet engine recomputes). Comparing old "0" vs new "" produces a
    false-positive modify. Skip that case explicitly so dry-run only surfaces
    real customer-driven changes.
    """
    existing_by_id = {r.get("用户编号", ""): r for r in existing_rows if r.get("用户编号")}
    new_by_id = {r.get("用户编号", ""): r for r in new_rows if r.get("用户编号")}

    add: list[dict[str, str]] = []
    modify: list[dict[str, Any]] = []
    for uid, new_row in new_by_id.items():
        if uid not in existing_by_id:
            add.append(new_row)
        else:
            old_row = existing_by_id[uid]
            changes: dict[str, dict[str, str]] = {}
            for key, new_val in new_row.items():
                old_val = str(old_row.get(key, "") or "")
                new_str = str(new_val)
                if new_str == old_val:
                    continue
                # Suppress false-positive formula-cached-vs-placeholder diffs.
                if new_str == "" and old_val == "0":
                    continue
                changes[key] = {"old": old_val, "new": new_str}
            if changes:
                modify.append({"用户编号": uid, "用户姓名": new_row.get("用户姓名", ""), "changes": changes})

    remove: list[str] = []
    for uid in existing_by_id:
        if uid not in new_by_id:
            remove.append(uid)

    return {"add": add, "remove": remove, "modify": modify}


def merge_data_rows(existing_rows: list[dict[str, str]], diff: dict[str, Any]) -> list[dict[str, str]]:
    """Apply diff on top of existing_rows; sort by 用户编号 ascending."""
    by_id: dict[str, dict[str, str]] = {r.get("用户编号", ""): r for r in existing_rows if r.get("用户编号")}
    for uid in diff.get("remove", []):
        by_id.pop(uid, None)
    for mod in diff.get("modify", []):
        uid = mod["用户编号"]
        if uid in by_id:
            for key, change in mod["changes"].items():
                by_id[uid][key] = change["new"]
    for new_row in diff.get("add", []):
        uid = new_row.get("用户编号", "")
        if uid:
            by_id[uid] = new_row
    return sorted(by_id.values(), key=lambda r: str(r.get("用户编号", "")))


def apply_user_table_formulas(rows: list[list[object]], food_groups: int = 6) -> None:
    """Mutate ``rows`` in place: replace per-cell calculation slots with Excel
    formulas. The customer's only editable cell is 食物X份量g; everything
    else is derived.

    Layout (per food, 6 columns):
      食物X (static)  食物X份量g (static, customer-editable)
      食物X热量kcal = =VLOOKUP(食物X, $A:$I, 5, FALSE) * 份量g / 100
      食物X蛋白质g = =VLOOKUP(..., 6, ...) * 份量g / 100
      食物X脂肪g   = =VLOOKUP(..., 7, ...) * 份量g / 100
      食物X碳水g   = =VLOOKUP(..., 8, ...) * 份量g / 100

    The 配餐总量表 at the top of the same sheet is the single source of
    per-100g base values — no redundancy in the user table.

    Row-level aggregates:
      本餐套餐热量kcal = SUM 各食物热量列
      本餐总重量g     = SUM 各食物份量列
      蛋白质g         = SUM 各食物蛋白质列
      脂肪g           = SUM 各食物脂肪列
      碳水化合物g     = SUM 各食物碳水列
    """
    header_idx = None
    for i, row in enumerate(rows):
        if row and row[0] == "用户编号" and "用户姓名" in row:
            header_idx = i
            break
    if header_idx is None:
        return

    header = rows[header_idx]
    header_index = {cell: idx for idx, cell in enumerate(header)}

    # Per food group, gather the column letters for 名称, 份量, and the 4
    # derived cells.
    food_slots: list[dict[str, str | int]] = []
    for g in range(1, food_groups + 1):
        n = chinese_number(g)
        cols = food_group_columns(n)
        slot: dict[str, str | int] = {}
        for field, label in [
            ("name", cols[0]),       # 食物X
            ("weight", cols[1]),     # 食物X份量g
            ("cal", cols[2]),        # 食物X热量kcal
            ("protein", cols[3]),    # 食物X蛋白质g
            ("fat", cols[4]),        # 食物X脂肪g
            ("carbs", cols[5]),      # 食物X碳水g
        ]:
            if label in header_index:
                idx = header_index[label]
                slot[field] = col_name(idx + 1)
                if field in ("cal", "protein", "fat", "carbs"):
                    slot[f"{field}_idx"] = idx
        food_slots.append(slot)

    aggregate_cols: dict[str, int] = {}
    for name, key in [
        ("meal_calories", "本餐套餐热量kcal"),
        ("total_weight", "本餐总重量g"),
        ("protein", "蛋白质g"),
        ("fat", "脂肪g"),
        ("carbs", "碳水化合物g"),
    ]:
        if key in header_index:
            aggregate_cols[name] = header_index[key]

    if not food_slots or not aggregate_cols:
        return

    for offset, row in enumerate(rows[header_idx + 1:]):
        if not row or not row[0]:
            continue
        actual_row_num = header_idx + 1 + offset + 1  # 1-based
        for slot in food_slots:
            name_col = slot.get("name")
            weight_col = slot.get("weight")
            if not (isinstance(name_col, str) and isinstance(weight_col, str)):
                continue
            for derived_key, vlookup_col in [
                ("cal", SUMMARY_NUTRIENT_COL["calories"]),      # 5
                ("protein", SUMMARY_NUTRIENT_COL["protein"]),  # 6
                ("fat", SUMMARY_NUTRIENT_COL["fat"]),          # 7
                ("carbs", SUMMARY_NUTRIENT_COL["carbs"]),      # 8
            ]:
                target_idx = slot.get(f"{derived_key}_idx")
                if not isinstance(target_idx, int):
                    continue
                if len(row) > target_idx:
                    row[target_idx] = (
                        f"=VLOOKUP({name_col}{actual_row_num},"
                        f"$A:$I,{vlookup_col},FALSE)"
                        f"*{weight_col}{actual_row_num}/100"
                    )

        # Row-level aggregates: SUM across food groups' derived cells.
        cal_letters = [s["cal"] for s in food_slots if isinstance(s.get("cal"), str)]
        weight_letters = [s["weight"] for s in food_slots if isinstance(s.get("weight"), str)]
        protein_letters = [s["protein"] for s in food_slots if isinstance(s.get("protein"), str)]
        fat_letters = [s["fat"] for s in food_slots if isinstance(s.get("fat"), str)]
        carbs_letters = [s["carbs"] for s in food_slots if isinstance(s.get("carbs"), str)]

        for name, letters in [
            ("meal_calories", cal_letters),
            ("total_weight", weight_letters),
            ("protein", protein_letters),
            ("fat", fat_letters),
            ("carbs", carbs_letters),
        ]:
            if name in aggregate_cols and letters:
                col = aggregate_cols[name]
                if len(row) > col:
                    row[col] = "=" + "+".join(f"{L}{actual_row_num}" for L in letters)


def build_slot_payload(
    target_date: str,
    slot: str,
    meal_name: str,
    standard_calories: float,
    foods: list[Any],
    user_meals: list[Any],
    existing_raw_rows: list[list[str]] | None,
) -> tuple[list[list[object]], list[dict[str, str]], list[tuple[int, int]]]:
    """Build the final sheet rows (with header + data), the ordered data rows,
    and the columns to hide. Hidden columns are the 配餐总量表's
    每100g* / 备注 columns (5 cols starting at column 5 of the header).
    """
    max_foods = len(foods)
    new_data_rows = [user_meal_to_data_row(um, max_foods) for um in user_meals]
    if existing_raw_rows is None:
        # new file path: build full template with real header values
        rows = summary_sheet_rows_from_data(
            target_date, slot, meal_name, standard_calories, foods, user_meals
        )
        hidden_cols = hidden_cols_for_rows(rows)
        return rows, sorted(new_data_rows, key=lambda r: str(r.get("用户编号", ""))), hidden_cols
    # in-place path: take existing data, compute diff, merge, re-render only data section
    existing_data = extract_data_rows_from_sheet(existing_raw_rows, max_foods)
    diff = compute_diff(existing_data, new_data_rows)
    merged = merge_data_rows(existing_data, diff)

    # Rebuild the sheet rows from a snapshot: keep top + total-table section from existing;
    # replace the data section.
    header_idx = None
    for i, row in enumerate(existing_raw_rows):
        if row and row[0] == "用户编号" and "用户姓名" in row:
            header_idx = i
            break
    rows: list[list[object]] = []
    if header_idx is not None:
        rows.extend(existing_raw_rows[:header_idx + 1])
    else:
        rows = summary_sheet_rows_from_data(
            target_date, slot, meal_name, standard_calories, foods, user_meals
        )
        # drop the auto-generated data rows since we will append our own
        rows = rows[: _find_data_section_start(rows)]
    for data_row in merged:
        rows.append([data_row.get(col, "") for col in summary_data_columns(max_foods)])
    # Re-apply formulas to the freshly-written data rows (column positions
    # follow the original header, which is preserved from the existing file).
    apply_user_table_formulas(rows, food_groups=max_foods)
    hidden_cols = hidden_cols_for_rows(rows)
    return rows, merged, hidden_cols


def hidden_cols_for_rows(rows: list[list[object]]) -> list[tuple[int, int]]:
    """Identify columns to hide.

    Only the 用户饮食计划表 per-food detailed 营养 cells (蛋白质g/脂肪g/碳水g)
    are hidden — the customer keeps the 配餐总量表 visible so they can see
    the base per-100g data alongside the standard weight. For each food
    group in the user table, the trailing 3 of its 6 columns (蛋白质/脂肪/碳水)
    are folded; the leading 3 (名称, 份量, 热量) stay visible.

    Returns 1-based inclusive ranges.
    """
    out: list[tuple[int, int]] = []
    for row in rows:
        if not row:
            continue
        if row[0] == "用户编号" and "用户姓名" in row:
            food_groups = sum(
                1 for cell in row if isinstance(cell, str) and cell.endswith("热量kcal") and cell.startswith("食物")
            )
            for g in range(1, food_groups + 1):
                base_col = 8 + 6 * (g - 1) + 1  # 1-based
                hide_start = base_col + 3
                hide_end = base_col + 5
                out.append((hide_start, hide_end))
    return out


def _find_data_section_start(rows: list[list[object]]) -> int:
    """Find the index right after the user-table header row, so we can append data rows."""
    for i, row in enumerate(rows):
        if row and row[0] == "用户编号" and "用户姓名" in row:
            return i + 1
    return len(rows)


def generate_summary(
    workspace: Path,
    target_date: str,
    meal_slots: list[str] | None,
    dry_run: bool,
) -> dict[str, Any]:
    """Entry point. Returns a structured result dict for Mavis / tests."""
    workbook_path = resolve_path(workspace, WORKBOOK_FILE)
    main = load_workbook(workbook_path)
    # Normalize with FULL column set (ORDER_COLUMNS) so optional fields like
    # 用户备注 are preserved through the diff. REQUIRED_ORDER is used only
    # for blocking validation, not for filtering rows.
    orders = normalize_rows(main["sheets"][ORDER_SHEET], ORDER_COLUMNS)
    require_columns(main["sheets"][ORDER_SHEET], REQUIRED_ORDER, ORDER_SHEET)

    if meal_slots:
        slots = [s.strip() for s in meal_slots if s.strip()]
    else:
        slots = detect_slots(orders, target_date)
    if not slots:
        raise ValueError(f"未找到 {target_date} 的订餐数据;请先用 create-order 录入 (manage_orders.py)")

    year_month = "-".join(target_date.split("-")[:2])
    summary_dir = workspace / SUMMARY_DIR / year_month
    summary_path = summary_dir / f"{target_date}_汇总表.xlsx"

    existing_mode = "create"
    existing_sheets: dict[str, list[list[str]]] = {}
    if summary_path.exists():
        existing_mode = "in_place"
        existing_sheets = read_existing_summary_sheets(summary_path)

    warnings: list[str] = []
    slot_results: list[dict[str, Any]] = []
    sheet_payloads: list[tuple[str, list[list[object]]]] = []
    summary_hidden_cols: dict[str, list[tuple[int, int]]] = {}
    total_max_foods = 0

    for slot in slots:
        meal_name, standard_calories, foods = build_foods(main["sheets"][MEAL_SHEET], target_date, slot)
        total_max_foods = max(total_max_foods, len(foods))

        user_meals, slot_warnings = build_user_meals(orders, foods, target_date, slot)
        warnings.extend(slot_warnings)
        if not user_meals:
            warnings.append(f"{target_date} {slot} 没有订餐用户;跳过")
            continue

        sheet_name = f"{target_date} {slot}"
        existing_raw = existing_sheets.get(sheet_name)
        rows, merged, hidden_cols = build_slot_payload(target_date, slot, meal_name, standard_calories, foods, user_meals, existing_raw)
        if hidden_cols:
            summary_hidden_cols[sheet_name] = hidden_cols

        if existing_raw is not None:
            # Compute diff vs existing for the dry-run output
            max_foods = len(foods)
            new_data_rows = [user_meal_to_data_row(um, max_foods) for um in user_meals]
            existing_data = extract_data_rows_from_sheet(existing_raw, max_foods)
            diff = compute_diff(existing_data, new_data_rows)
            slot_results.append({
                "sheet": sheet_name,
                "标准餐名称": meal_name,
                "标准餐热量kcal": round(standard_calories),
                "订餐人数": len(user_meals),
                "add_count": len(diff["add"]),
                "remove_count": len(diff["remove"]),
                "modify_count": len(diff["modify"]),
                "diff": diff,
            })
        else:
            slot_results.append({
                "sheet": sheet_name,
                "标准餐名称": meal_name,
                "标准餐热量kcal": round(standard_calories),
                "订餐人数": len(user_meals),
                "action": "create",
            })

        sheet_payloads.append((sheet_name, rows))

    if not sheet_payloads:
        raise ValueError("没有可写入的餐次数据")

    if dry_run:
        return {
            "mode": "dry_run",
            "summary_path": str(summary_path),
            "existing_mode": existing_mode,
            "slots": slot_results,
            "warnings": warnings,
        }

    summary_dir.mkdir(parents=True, exist_ok=True)
    write_xlsx(summary_path, sheet_payloads, hidden_cols_per_sheet=summary_hidden_cols)
    return {
        "mode": "write",
        "summary_path": str(summary_path),
        "existing_mode": existing_mode,
        "slots": slot_results,
        "warnings": warnings,
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="生成或更新某天的汇总表（首次生成会创建，后续 in-place 增删改）"
    )
    parser.add_argument("--workspace", default=None,
                        help="工作区路径（不传则用 init 时记住的）")
    parser.add_argument("--target-date", dest="target_date", default=date.today().isoformat(),
                        help="目标日期，如 2026-05-26；不传默认今天")
    parser.add_argument("--meal-slots", dest="meal_slots",
                        help="只处理某些餐次，如 '午餐' 或 '午餐,晚餐'；不传则按主簿实际有数据的餐次")
    parser.add_argument("--dry-run", dest="dry_run", action="store_true",
                        help="只打印会改什么（不实际写文件），让 AI 给客户预览")
    args = parser.parse_args(argv)

    from workspace_state import resolve_workspace
    args.workspace = str(resolve_workspace(args.workspace))

    workspace = Path(args.workspace).expanduser()
    result = generate_summary(
        workspace=workspace,
        target_date=format_date(args.target_date),
        meal_slots=[s.strip() for s in (args.meal_slots or "").split(",") if s.strip()] or None,
        dry_run=args.dry_run,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
