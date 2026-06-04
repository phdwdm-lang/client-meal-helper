#!/usr/bin/env python3
"""Manage WorkBuddy meal data in one local Excel workbook."""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from meal_workbook_excel import MEAL_COLUMNS
from meal_workbook_excel import MEAL_SHEET
from meal_workbook_excel import ORDER_COLUMNS
from meal_workbook_excel import ORDER_SHEET
from meal_workbook_excel import SUMMARY_SHEET
from meal_workbook_excel import USER_COLUMNS
from meal_workbook_excel import USER_SHEET
from meal_workbook_excel import main_workbook_rows
from meal_workbook_excel import read_business_workbook
from meal_workbook_excel import write_xlsx

WORKBOOK_FILE = "配餐工作表.xlsx"
DEFAULT_WORKSPACE = "配餐工作区"


def resolve_path(workspace: Path, path: str | Path) -> Path:
    parsed = Path(path).expanduser()
    return parsed if parsed.is_absolute() else workspace / parsed


def workbook_path(args: argparse.Namespace) -> Path:
    # Use expanduser() so ~ paths work, but do NOT resolve() — the user may
    # have given a symlinked path that resolve() would rewrite to the real
    # target, which would not match the path stored in state.json on next run.
    return resolve_path(Path(args.workspace).expanduser(), args.workbook)


def empty_workbook() -> dict[str, Any]:
    # Main workbook carries three long-lived business sheets (2.0):
    # 用户档案 / 订单流水 / 每日标准餐.
    # Per-day summary workbooks live in 汇总表/年-月/ as separate files.
    return {
        "表格名称": "配餐工作表",
        "sheets": {
            USER_SHEET: [],
            ORDER_SHEET: [],
            MEAL_SHEET: [],
        },
        "meta": {},
    }


def load_workbook(path: Path) -> dict[str, Any]:
    data, warnings = read_business_workbook(path)
    if warnings:
        print("Warnings:")
        for warning in warnings:
            print(f"- {warning}")
    return data


def save_workbook(path: Path, data: dict[str, Any]) -> None:
    write_xlsx(path, main_workbook_rows(data))


def ordered_row(row: dict[str, Any], columns: list[str]) -> dict[str, str]:
    # Don't use `or ""` here — 0.0 is falsy and would clobber legitimate
    # numeric-zero values (e.g. 鸡胸肉 has 每100g碳水化合物g=0.0). Only treat
    # None and missing keys as empty.
    out: dict[str, str] = {}
    for column in columns:
        value = row.get(column)
        out[column] = "" if value is None else str(value).strip()
    return out


def print_rows(rows: list[dict[str, Any]], columns: list[str]) -> None:
    if not rows:
        print("No rows.")
        return
    for idx, row in enumerate(rows, start=1):
        print(f"[{idx}]")
        for column in columns:
            print(f"{column}: {row.get(column, '')}")


def parse_float(value: Any, field: str, positive: bool = False) -> float:
    try:
        parsed = float(value)
    except (TypeError, ValueError):
        raise ValueError(f"{field} must be numeric, got {value!r}") from None
    if positive and parsed <= 0:
        raise ValueError(f"{field} must be positive, got {value!r}")
    return parsed


# Required fields for an order row to be eligible for 汇总表 generation.
# Mavis consults this list to prompt the customer for missing fields.
REQUIRED_ORDER_FIELDS = [
    "日期",
    "用户编号",
    "用户姓名",
    "是否订餐",
    "订餐餐次",
    "每日可摄入热量kcal",
    "午餐目标热量kcal",
    "晚餐目标热量kcal",
    "联系电话",
    "配送地址",
    "配送时间",
]

# Static fields that upsert-order can silently inherit from the user's most-recent
# historical row. Dynamic fields (target calories, 是否订餐, 订餐餐次) are NEVER
# inherited — they must come from the customer this turn.
STATIC_AUTO_FILL_FIELDS = (
    "性别", "年龄", "身高cm", "体重kg", "BMI", "体脂率%",
    "联系电话", "配送地址", "配送时间",
)

# Required fields for a standard-meal food row.
REQUIRED_MEAL_FIELDS = [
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
]

POSITIVE_NUMERIC_ORDER_FIELDS = [
    "每日可摄入热量kcal",
    "午餐目标热量kcal",
    "晚餐目标热量kcal",
]

POSITIVE_NUMERIC_MEAL_FIELDS = [
    "标准餐热量kcal",
    "标准重量g",
    "每100g热量kcal",
]


def validate_required_fields(row: dict[str, Any], required: list[str]) -> list[str]:
    """Return list of required fields whose value is empty/missing in the row."""
    return [field for field in required if not str(row.get(field, "") or "").strip()]


def validate_positive_numeric(row: dict[str, Any], fields: list[str]) -> list[tuple[str, str]]:
    """Return (field, value) for fields that are present but not positive numeric."""
    bad: list[tuple[str, str]] = []
    for field in fields:
        raw = str(row.get(field, "") or "").strip()
        if not raw:
            continue
        try:
            if float(raw) <= 0:
                bad.append((field, raw))
        except (TypeError, ValueError):
            bad.append((field, raw))
    return bad


def normalize_slot_list(value: str) -> set[str]:
    """Split 订餐餐次 by | 、 , ， / into a set of slot names."""
    if not value:
        return set()
    parts = re.split(r"[|、，,/]", str(value))
    return {p.strip() for p in parts if p.strip()}


def merge_slot_list(existing: str, add_slots: set[str], remove_slots: set[str] | None = None) -> str:
    """Add/remove slots in a 订餐餐次 cell, preserving normalized | separator."""
    current = normalize_slot_list(existing)
    current.update(add_slots)
    if remove_slots:
        current -= remove_slots
    return "|".join(sorted(current))


def get_required_order_fields_for_row(row: dict[str, str]) -> list[str]:
    """Return the effective required-field list for an order row, given context.

    Rules (extend the static REQUIRED_ORDER_FIELDS):
    - 是否订餐=否: 订餐餐次 / 配送时间 / 3 个目标热量 都不强制
    - 是否订餐=是 但 订餐餐次不含"午餐": 午餐目标热量kcal 不强制
    - 是否订餐=是 但 订餐餐次不含"晚餐": 晚餐目标热量kcal 不强制

    Used by both upsert-order (line ~332) and validate (line ~203) so the
    two stay in sync.
    """
    required = list(REQUIRED_ORDER_FIELDS)
    if str(row.get("是否订餐", "")).strip() == "否":
        return [
            f for f in required
            if f not in ("订餐餐次", "配送时间",
                         "每日可摄入热量kcal", "午餐目标热量kcal", "晚餐目标热量kcal")
        ]
    slots = normalize_slot_list(row.get("订餐餐次", ""))
    if "午餐" not in slots:
        required = [f for f in required if f != "午餐目标热量kcal"]
    if "晚餐" not in slots:
        required = [f for f in required if f != "晚餐目标热量kcal"]
    return required


def infer_missing_target_kcal(row: dict[str, str]) -> dict[str, str]:
    """Fill in any missing 午餐/晚餐目标热量kcal by deriving from 每日可摄入热量kcal.

    Triggered when the customer has provided 每日可摄入热量 (their total
    daily calorie budget) but left one of the per-slot targets blank. The
    derivation assumes a default breakfast share of 25% of the daily
    budget; the remainder is distributed across the slots the customer
    actually orders (with a 1:1 split when both slots are ordered but
    neither target was supplied).

    Only the unfilled target slots get written — explicit customer values
    are never overwritten. The caller surfaces inferred fields in the
    response so Mavis can tell the customer what was auto-filled.

    Returns a dict of {field: "inferred_value"} for fields that were
    inferred. Empty dict if no inference was possible.
    """
    if str(row.get("是否订餐", "")).strip() != "是":
        return {}
    try:
        daily = float(row.get("每日可摄入热量kcal", "") or 0)
    except (TypeError, ValueError):
        return {}
    if daily <= 0:
        return {}

    slots = normalize_slot_list(row.get("订餐餐次", ""))

    def _num(field: str) -> float | None:
        v = row.get(field, "")
        try:
            return float(v) if v not in (None, "") else None
        except (TypeError, ValueError):
            return None

    lunch = _num("午餐目标热量kcal")
    dinner = _num("晚餐目标热量kcal")
    breakfast_default = round(daily * 0.25, 1)
    remaining = daily - breakfast_default

    inferred: dict[str, str] = {}
    # Case A: both slots ordered, both targets missing → split 50/50.
    if "午餐" in slots and "晚餐" in slots and lunch is None and dinner is None:
        share = round(remaining / 2, 1)
        inferred["午餐目标热量kcal"] = str(share)
        inferred["晚餐目标热量kcal"] = str(share)
    # Case B: lunch ordered + dinner ordered but only lunch is missing.
    elif "午餐" in slots and "晚餐" in slots and lunch is None and dinner is not None:
        inferred["午餐目标热量kcal"] = str(round(remaining - dinner, 1))
    # Case C: lunch ordered + dinner ordered but only dinner is missing.
    elif "午餐" in slots and "晚餐" in slots and dinner is None and lunch is not None:
        inferred["晚餐目标热量kcal"] = str(round(remaining - lunch, 1))
    # Case D: only lunch ordered, lunch target missing.
    elif "午餐" in slots and "晚餐" not in slots and lunch is None:
        inferred["午餐目标热量kcal"] = str(round(remaining, 1))
    # Case E: only dinner ordered, dinner target missing.
    elif "晚餐" in slots and "午餐" not in slots and dinner is None:
        inferred["晚餐目标热量kcal"] = str(round(remaining, 1))
    # Case F: customer only ordered lunch (most common) and gave lunch target
    # — they likely also want a dinner reference value filled in too.
    elif "午餐" in slots and "晚餐" not in slots and lunch is not None and dinner is None:
        inferred["晚餐目标热量kcal"] = str(round(remaining - lunch, 1))
    # Case G: same with dinner only.
    elif "晚餐" in slots and "午餐" not in slots and dinner is not None and lunch is None:
        inferred["午餐目标热量kcal"] = str(round(remaining - dinner, 1))
    return inferred


def fill_static_from_history(rows: list[dict], user_id: str) -> dict[str, str]:
    """Pick the most-recent non-empty value for each STATIC_AUTO_FILL_FIELDS
    from the user's existing rows. Returns an empty dict if no history exists.

    Used by upsert-order so the customer doesn't have to re-state body data /
    address / phone / delivery time on every order.
    """
    if not user_id:
        return {}
    user_rows = [r for r in rows if r.get("用户编号") == user_id and r.get("日期")]
    if not user_rows:
        return {}
    user_rows.sort(key=lambda r: r["日期"], reverse=True)
    filled: dict[str, str] = {}
    for r in user_rows:
        for f in STATIC_AUTO_FILL_FIELDS:
            if f not in filled and r.get(f):
                filled[f] = r[f]
        if len(filled) == len(STATIC_AUTO_FILL_FIELDS):
            break
    return filled


def next_user_id(rows: list[dict[str, str]]) -> str:
    """Allocate the next free 用户编号 (U001, U002, ...).

    Scans existing rows for the largest N such that "U" + 3-digit N is
    already taken; returns U{N+1:03d}. Returns U001 for an empty workbook.
    Numeric suffix is zero-padded to 3 digits but expanded automatically
    if the customer has more than 999 users.
    """
    max_n = 0
    for r in rows:
        uid = str(r.get("用户编号", "")).strip()
        if uid.startswith("U") and uid[1:].isdigit():
            max_n = max(max_n, int(uid[1:]))
    return f"U{max_n + 1:03d}"


def command_init(args: argparse.Namespace) -> int:
    """初始化配餐工作表。

    - 自动记忆工作区路径到 ~/.client-meal-helper/state.json，下次直接用
    - 如果工作簿已存在且没传 --overwrite，什么也不做
    - 新建工作簿时同时创建 汇总表/ 和 标签表/ 子目录（按月分目录会在生成时创建）
    """
    path = workbook_path(args)
    if path.exists() and not args.overwrite:
        print(f"Workbook already exists: {path}")
        return 0
    save_workbook(path, empty_workbook())
    # Remember this workspace so subsequent commands can omit --workspace.
    from workspace_state import remember_workspace
    remember_workspace(path.parent)
    print(f"Initialized workbook: {path}")
    print(f"工作区已记到 ~/.client-meal-helper/state.json，下次命令就不用再指定 --workspace 了。")
    return 0


def command_validate(args: argparse.Namespace) -> int:
    data = load_workbook(workbook_path(args))
    errors: list[str] = []
    warnings: list[str] = []

    for sheet_name, columns in [(ORDER_SHEET, ORDER_COLUMNS), (MEAL_SHEET, MEAL_COLUMNS)]:
        for idx, row in enumerate(data["sheets"][sheet_name], start=1):
            missing = [column for column in columns if column not in row]
            if missing:
                errors.append(f"{sheet_name} row {idx} missing columns: {', '.join(missing)}")

    if args.date:
        # 2.0: 订单流水用 "订餐日期" 列 (不再是 1.0 时代的 "日期"); 2.0 没有
        # "是否订餐" 列, 订单流水中每行本身就是"订了的" — 不再需要额外过滤.
        orders = [row for row in data["sheets"][ORDER_SHEET] if row.get("订餐日期") == args.date]
        if not orders:
            warnings.append(f"No order rows for {args.date}")
        # 2.0: 订单流水的所有行都是有效订单, 不再有 "是否订餐=否" 这种"占位行".
        for row in orders:
            if not row.get("订餐餐次"):
                errors.append(f"{args.date} {row.get('用户姓名', '')} order missing 订餐餐次")
            # 数值校验: 本餐目标热量kcal 必为正数.
            try:
                parse_float(row.get("本餐目标热量kcal"), "本餐目标热量kcal", positive=True)
            except ValueError as exc:
                errors.append(str(exc))
            for field in ["联系电话", "配送地址", "配送时间"]:
                if not row.get(field):
                    warnings.append(f"{args.date} {row.get('用户姓名', '')} missing {field}")

        slots = [args.meal_slot] if args.meal_slot else ["午餐", "晚餐"]
        for slot in slots:
            # 2.0: 每日标准餐 sheet 列名仍用 "日期" (沿用 1.0, 不变).
            matching_meals = [row for row in data["sheets"][MEAL_SHEET] if row.get("日期") == args.date and row.get("餐次") == slot]
            if not matching_meals:
                continue
            names = {row.get("标准餐名称", "") for row in matching_meals}
            calories = {row.get("标准餐热量kcal", "") for row in matching_meals}
            if len(names) != 1:
                errors.append(f"{args.date} {slot} has multiple 标准餐名称")
            if len(calories) != 1:
                errors.append(f"{args.date} {slot} has multiple 标准餐热量kcal")
            for row in matching_meals:
                for field in ["标准餐热量kcal", "标准重量g", "每100g热量kcal"]:
                    try:
                        parse_float(row.get(field), field, positive=True)
                    except ValueError as exc:
                        errors.append(str(exc))
                for field in ["每100g蛋白质g", "每100g脂肪g", "每100g碳水化合物g"]:
                    try:
                        parse_float(row.get(field), field)
                    except ValueError as exc:
                        errors.append(str(exc))

    if errors:
        print("Errors:")
        for error in errors:
            print(f"- {error}")
    if warnings:
        print("Warnings:")
        for warning in warnings:
            print(f"- {warning}")
    if not errors and not warnings:
        print("Validation passed.")
    return 1 if errors else 0


def command_list_orders(args: argparse.Namespace) -> int:
    data = load_workbook(workbook_path(args))
    rows = data["sheets"][ORDER_SHEET]
    if args.date:
        rows = [row for row in rows if row.get("日期") == args.date]
    if args.user_id:
        rows = [row for row in rows if row.get("用户编号") == args.user_id]
    if args.user_name:
        rows = [row for row in rows if row.get("用户姓名") == args.user_name]
    if args.only_ordered:
        rows = [row for row in rows if row.get("是否订餐") == "是"]
    print_rows(rows, ORDER_COLUMNS)
    return 0


def command_upsert_order(args: argparse.Namespace) -> int:
    path = workbook_path(args)
    data = load_workbook(path)
    rows = data["sheets"][ORDER_SHEET]

    # Batch mode: --orders-json is a path to a JSON array of row dicts.
    if args.orders_json:
        batch_path = resolve_path(Path(args.workspace).expanduser(), args.orders_json)
        items = json.loads(batch_path.read_text(encoding="utf-8"))
        if not isinstance(items, list) or not items:
            raise ValueError("--orders-json must be a non-empty JSON array of order rows")
        results = []
        for item in items:
            sub = argparse.Namespace({col: item.get(col) for col in ORDER_COLUMNS})
            sub.workspace = args.workspace
            sub.workbook = args.workbook
            sub.orders_json = None
            sub.skip_validation = args.skip_validation
            res = _upsert_single_order(path, data, sub)
            results.append(res)
        save_workbook(path, data)
        print(json.dumps({"batch": results}, ensure_ascii=False, indent=2))
        return 0

    result = _upsert_single_order(path, data, args)
    save_workbook(path, data)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


def _upsert_single_order(path: Path, data: dict[str, Any], args: argparse.Namespace) -> dict[str, Any]:
    rows = data["sheets"][ORDER_SHEET]
    incoming = {column: getattr(args, column, None) for column in ORDER_COLUMNS}
    incoming = {key: value for key, value in incoming.items() if value is not None}
    if not incoming.get("日期"):
        raise ValueError("--日期 is required")
    if not incoming.get("用户编号") and not incoming.get("用户姓名"):
        raise ValueError(
            "你至少需要告诉 AI 用户编号或者用户姓名，让它知道这是谁的数据。"
        )

    # Auto-allocate 用户编号 when only 用户姓名 was supplied AND there's no
    # existing row for (date, 用户姓名) to update. The customer never has
    # to type U001/U002 — the AI handles it.
    user_id_was_auto_assigned = False
    if not incoming.get("用户编号") and incoming.get("用户姓名"):
        same_date_name_rows = [
            (idx, r) for idx, r in enumerate(rows)
            if r.get("日期") == incoming["日期"] and r.get("用户姓名") == incoming["用户姓名"]
        ]
        if len(same_date_name_rows) == 1:
            # Exactly one existing row matches — reuse its 用户编号
            # so the upsert updates that row instead of creating a duplicate.
            incoming["用户编号"] = same_date_name_rows[0][1].get("用户编号", "")
        elif not same_date_name_rows:
            # No existing row → allocate the next free number.
            incoming["用户编号"] = next_user_id(rows)
            user_id_was_auto_assigned = True
        # else: multiple existing rows for (date, name) is treated as
        # ambiguous and the existing match step below will raise a clear
        # "Multiple matching order rows" error asking for 用户编号.

    # Auto-fill static fields from the user's most recent row. Only fills
    # fields the customer didn't supply this turn; never overwrites an
    # explicit value (so 客户调地址/手机号 不会被历史值盖掉).
    if incoming.get("用户编号"):
        for f, v in fill_static_from_history(rows, incoming["用户编号"]).items():
            incoming.setdefault(f, v)

    match_indexes = []
    for idx, row in enumerate(rows):
        if row.get("日期") != incoming["日期"]:
            continue
        if incoming.get("用户编号") and row.get("用户编号") == incoming["用户编号"]:
            match_indexes.append(idx)
        elif not incoming.get("用户编号") and incoming.get("用户姓名") and row.get("用户姓名") == incoming["用户姓名"]:
            match_indexes.append(idx)
    if len(match_indexes) > 1:
        raise ValueError("Multiple matching order rows; provide 用户编号")

    # Build the post-update row.
    if match_indexes:
        base = ordered_row(rows[match_indexes[0]], ORDER_COLUMNS)
        base.update({key: str(value) for key, value in incoming.items()})
        action = "Updated"
    else:
        base = {column: "" for column in ORDER_COLUMNS}
        base.update({key: str(value) for key, value in incoming.items()})
        action = "Inserted"
    final_row = ordered_row(base, ORDER_COLUMNS)

    # Fill in any missing 午餐/晚餐目标热量 by deriving from 每日可摄入热量kcal
    # so the row has a complete plan even when the customer only orders lunch.
    inferred_targets = infer_missing_target_kcal(final_row)
    for k, v in inferred_targets.items():
        final_row[k] = v

    # Validation (required fields + positive numerics). Skip with --skip-validation
    # for partial updates where missing fields are intentional.
    errors: list[str] = []
    if not getattr(args, "skip_validation", False):
        # Effective required list depends on context (是否订餐 + 订餐餐次);
        # see get_required_order_fields_for_row.
        required = get_required_order_fields_for_row(final_row)
        missing = validate_required_fields(final_row, required)
        for field in missing:
            errors.append(f"必填字段缺失: {field}")
        for field, raw in validate_positive_numeric(final_row, POSITIVE_NUMERIC_ORDER_FIELDS):
            errors.append(f"必须为正数: {field}={raw}")

    if errors:
        return {
            "action": action,
            "用户编号": final_row.get("用户编号", ""),
            "用户姓名": final_row.get("用户姓名", ""),
            "日期": final_row.get("日期", ""),
            "status": "validation_failed",
            "errors": errors,
            "inferred_targets": inferred_targets,
        }

    if match_indexes:
        rows[match_indexes[0]] = final_row
    else:
        rows.append(final_row)
    result = {
        "action": action,
        "用户编号": final_row["用户编号"],
        "用户姓名": final_row["用户姓名"],
        "日期": final_row["日期"],
        "订餐餐次": final_row["订餐餐次"],
        "status": "ok",
    }
    if inferred_targets:
        result["inferred_targets"] = inferred_targets
        result["提示"] = "AI 已根据 每日可摄入热量 + 早餐默认 25% 自动反推未填的目标热量。"
    if user_id_was_auto_assigned:
        result["提示"] = (result.get("提示", "") + f" 用户编号 {incoming['用户编号']} 已自动分配。").strip()
    return result


def command_delete_order(args: argparse.Namespace) -> int:
    path = workbook_path(args)
    data = load_workbook(path)
    rows = data["sheets"][ORDER_SHEET]
    kept = []
    deleted = 0
    for row in rows:
        matches = row.get("日期") == args.日期 and (
            (args.用户编号 and row.get("用户编号") == args.用户编号)
            or (args.用户姓名 and row.get("用户姓名") == args.用户姓名)
        )
        if matches:
            deleted += 1
        else:
            kept.append(row)
    data["sheets"][ORDER_SHEET] = kept
    save_workbook(path, data)
    print(f"Deleted order rows: {deleted}")
    return 0


def command_list_standard_meal(args: argparse.Namespace) -> int:
    data = load_workbook(workbook_path(args))
    rows = [
        row for row in data["sheets"][MEAL_SHEET]
        if row.get("日期") == args.日期 and row.get("餐次") == args.餐次
    ]
    print_rows(rows, MEAL_COLUMNS)
    if rows:
        detail_calories = sum(parse_float(row.get("标准重量g"), "标准重量g", positive=True) * parse_float(row.get("每100g热量kcal"), "每100g热量kcal", positive=True) / 100 for row in rows)
        macro_calories = sum(
            parse_float(row.get("标准重量g"), "标准重量g", positive=True)
            * (
                parse_float(row.get("每100g蛋白质g"), "每100g蛋白质g") * 4
                + parse_float(row.get("每100g脂肪g"), "每100g脂肪g") * 9
                + parse_float(row.get("每100g碳水化合物g"), "每100g碳水化合物g") * 4
            )
            / 100
            for row in rows
        )
        print(f"食物明细反算热量kcal: {detail_calories:.1f}")
        print(f"三大营养素换算热量kcal: {macro_calories:.1f}")
    return 0


def command_replace_standard_meal(args: argparse.Namespace) -> int:
    path = workbook_path(args)
    data = load_workbook(path)
    foods_path = resolve_path(Path(args.workspace).expanduser(), args.foods_json)
    foods = json.loads(foods_path.read_text(encoding="utf-8"))
    if not isinstance(foods, list) or not foods:
        raise ValueError("--foods-json must be a non-empty JSON array")

    # Build the new rows and validate each food row's required fields.
    new_rows: list[dict[str, str]] = []
    validation_errors: list[dict[str, Any]] = []
    for food_idx, food in enumerate(foods, start=1):
        row = {
            "日期": args.日期,
            "餐次": args.餐次,
            "标准餐名称": args.标准餐名称,
            "标准餐热量kcal": str(args.标准餐热量kcal),
            "食物名称": food.get("食物名称", ""),
            "食物类别": food.get("食物类别", ""),
            "标准重量g": str(food.get("标准重量g", "")),
            "每100g热量kcal": str(food.get("每100g热量kcal", "")),
            "每100g蛋白质g": str(food.get("每100g蛋白质g", "")),
            "每100g脂肪g": str(food.get("每100g脂肪g", "")),
            "每100g碳水化合物g": str(food.get("每100g碳水化合物g", "")),
            "备注": food.get("备注", ""),
        }
        ordered = ordered_row(row, MEAL_COLUMNS)
        if not getattr(args, "skip_validation", False):
            missing = validate_required_fields(ordered, REQUIRED_MEAL_FIELDS)
            for field in missing:
                validation_errors.append({"food_index": food_idx, "field": field, "message": f"必填字段缺失: {field}"})
            for field, raw in validate_positive_numeric(ordered, POSITIVE_NUMERIC_MEAL_FIELDS):
                validation_errors.append({"food_index": food_idx, "field": field, "message": f"必须为正数: {field}={raw}"})
        new_rows.append(ordered)

    if validation_errors and not getattr(args, "skip_validation", False):
        print(json.dumps({
            "日期": args.日期,
            "餐次": args.餐次,
            "标准餐名称": args.标准餐名称,
            "status": "validation_failed",
            "errors": validation_errors,
        }, ensure_ascii=False, indent=2))
        return 1

    rows = [
        row for row in data["sheets"][MEAL_SHEET]
        if not (row.get("日期") == args.日期 and row.get("餐次") == args.餐次)
    ]
    rows.extend(new_rows)
    data["sheets"][MEAL_SHEET] = rows
    save_workbook(path, data)
    print(json.dumps({
        "日期": args.日期,
        "餐次": args.餐次,
        "标准餐名称": args.标准餐名称,
        "rows": len(new_rows),
        "status": "ok",
    }, ensure_ascii=False, indent=2))
    return 0


def command_delete_standard_meal(args: argparse.Namespace) -> int:
    path = workbook_path(args)
    data = load_workbook(path)
    rows = data["sheets"][MEAL_SHEET]
    kept = [row for row in rows if not (row.get("日期") == args.日期 and row.get("餐次") == args.餐次)]
    deleted = len(rows) - len(kept)
    data["sheets"][MEAL_SHEET] = kept
    save_workbook(path, data)
    print(f"Deleted standard meal rows: {deleted}")
    return 0


def command_append_meal_slot(args: argparse.Namespace) -> int:
    """Add a meal slot (午餐/晚餐) to an existing order row, without overwriting."""
    path = workbook_path(args)
    data = load_workbook(path)
    rows = data["sheets"][ORDER_SHEET]
    matches = [
        (idx, row) for idx, row in enumerate(rows)
        if row.get("日期") == args.日期
        and (
            (args.用户编号 and row.get("用户编号") == args.用户编号)
            or (args.用户姓名 and row.get("用户姓名") == args.用户姓名)
        )
    ]
    if not matches:
        raise ValueError(f"未找到 {args.日期} 该用户的订餐行; 请先用 upsert-order 创建")
    if len(matches) > 1:
        raise ValueError("多个匹配行; 请提供 --用户编号")
    idx, row = matches[0]
    current_slots = normalize_slot_list(row.get("订餐餐次", ""))
    new_slots = {args.餐次} | current_slots
    new_value = "|".join(sorted(new_slots))
    row = ordered_row(row, ORDER_COLUMNS)
    row["订餐餐次"] = new_value
    if not str(row.get("是否订餐", "")).strip():
        row["是否订餐"] = "是"
    rows[idx] = ordered_row(row, ORDER_COLUMNS)

    # Run full validation when caller did not explicitly opt out. Note: after
    # appending, 是否订餐 may already be "是" or just-set; either way, the
    # standard required-field list applies (订餐餐次 / 配送时间 are now
    # expected to be filled).
    errors: list[str] = []
    if not getattr(args, "skip_validation", False):
        required = list(REQUIRED_ORDER_FIELDS)
        if str(rows[idx].get("是否订餐", "")).strip() == "否":
            required = [f for f in required if f not in ("订餐餐次", "配送时间")]
        missing = validate_required_fields(rows[idx], required)
        for field in missing:
            errors.append(f"必填字段缺失: {field}")
        for field, raw in validate_positive_numeric(rows[idx], POSITIVE_NUMERIC_ORDER_FIELDS):
            errors.append(f"必须为正数: {field}={raw}")
    if errors:
        print(json.dumps({
            "action": "appended",
            "用户编号": rows[idx].get("用户编号", ""),
            "用户姓名": rows[idx].get("用户姓名", ""),
            "日期": rows[idx].get("日期", ""),
            "订餐餐次": new_value,
            "status": "validation_failed",
            "errors": errors,
        }, ensure_ascii=False, indent=2))
        return 1
    save_workbook(path, data)
    print(json.dumps({
        "action": "appended",
        "用户编号": rows[idx]["用户编号"],
        "用户姓名": rows[idx]["用户姓名"],
        "日期": rows[idx]["日期"],
        "订餐餐次": new_value,
        "status": "ok",
    }, ensure_ascii=False, indent=2))
    return 0


def command_remove_meal_slot(args: argparse.Namespace) -> int:
    """Remove a meal slot from an existing order row. If 订餐餐次 becomes empty,
    mark 是否订餐=否 but keep the row (Mavis decides whether to delete it)."""
    path = workbook_path(args)
    data = load_workbook(path)
    rows = data["sheets"][ORDER_SHEET]
    matches = [
        (idx, row) for idx, row in enumerate(rows)
        if row.get("日期") == args.日期
        and (
            (args.用户编号 and row.get("用户编号") == args.用户编号)
            or (args.用户姓名 and row.get("用户姓名") == args.用户姓名)
        )
    ]
    if not matches:
        raise ValueError(f"未找到 {args.日期} 该用户的订餐行")
    if len(matches) > 1:
        raise ValueError("多个匹配行; 请提供 --用户编号")
    idx, row = matches[0]
    current_slots = normalize_slot_list(row.get("订餐餐次", ""))
    if args.餐次 not in current_slots:
        print(json.dumps({
            "action": "noop",
            "用户编号": row.get("用户编号", ""),
            "用户姓名": row.get("用户姓名", ""),
            "日期": row.get("日期", ""),
            "订餐餐次": row.get("订餐餐次", ""),
            "status": "ok",
            "note": f"订餐餐次中没有 {args.餐次}, 无需移除",
        }, ensure_ascii=False, indent=2))
        return 0
    current_slots.discard(args.餐次)
    new_value = "|".join(sorted(current_slots))
    row = ordered_row(row, ORDER_COLUMNS)
    row["订餐餐次"] = new_value
    if not new_value:
        row["是否订餐"] = "否"
    rows[idx] = ordered_row(row, ORDER_COLUMNS)
    save_workbook(path, data)
    print(json.dumps({
        "action": "removed",
        "用户编号": rows[idx]["用户编号"],
        "用户姓名": rows[idx]["用户姓名"],
        "日期": rows[idx]["日期"],
        "订餐餐次": new_value,
        "是否订餐": rows[idx]["是否订餐"],
        "status": "ok",
        "fully_cancelled": not bool(new_value),
    }, ensure_ascii=False, indent=2))
    return 0


# Per-100g nutrient estimates for common food categories. Used by ai-estimate-meal
# when the customer provides food name + weight but no per-100g nutrition. Defaults
# reflect light / steamed / boiled cooking. Mavis may refine these via web search or
# a real nutrition database; the values here are a safe starting point and the
# command always tags the row with 备注="AI估算，待核验".
AI_NUTRIENT_DEFAULTS: dict[str, dict[str, float]] = {
    # staple / 主食
    "米饭":   {"calories": 116, "protein": 2.6, "fat": 0.3, "carbs": 25.6},
    "糙米饭": {"calories": 112, "protein": 2.7, "fat": 0.9, "carbs": 23.5},
    "馒头":   {"calories": 223, "protein": 7.0, "fat": 1.1, "carbs": 47.0},
    "面条":   {"calories": 138, "protein": 4.5, "fat": 0.7, "carbs": 28.5},
    "玉米":   {"calories": 112, "protein": 4.0, "fat": 1.2, "carbs": 22.8},
    "紫薯":   {"calories": 82,  "protein": 1.6, "fat": 0.2, "carbs": 19.0},
    "红薯":   {"calories": 86,  "protein": 1.6, "fat": 0.2, "carbs": 20.1},
    "土豆":   {"calories": 77,  "protein": 2.0, "fat": 0.1, "carbs": 17.0},
    # protein / 蛋白质
    "鸡胸肉": {"calories": 165, "protein": 31.0, "fat": 3.6, "carbs": 0.0},
    "鸡肉":   {"calories": 167, "protein": 25.0, "fat": 7.0, "carbs": 0.0},
    "牛肉":   {"calories": 250, "protein": 26.0, "fat": 17.0, "carbs": 0.0},
    "猪肉":   {"calories": 242, "protein": 17.0, "fat": 20.0, "carbs": 0.0},
    "猪里脊": {"calories": 155, "protein": 20.0, "fat": 8.0, "carbs": 0.0},
    "鱼":     {"calories": 130, "protein": 22.0, "fat": 4.0, "carbs": 0.0},
    "虾":     {"calories": 99,  "protein": 22.0, "fat": 0.7, "carbs": 0.2},
    "鸡蛋":   {"calories": 144, "protein": 12.6, "fat": 9.4, "carbs": 1.4},
    "豆腐":   {"calories": 76,  "protein": 8.0, "fat": 4.0, "carbs": 2.0},
    "豆干":   {"calories": 140, "protein": 16.0, "fat": 7.0, "carbs": 5.0},
    # vegetable / 蔬菜
    "西兰花": {"calories": 34,  "protein": 2.8, "fat": 0.4, "carbs": 6.6},
    "菜花":   {"calories": 25,  "protein": 1.9, "fat": 0.3, "carbs": 5.0},
    "白菜":   {"calories": 16,  "protein": 1.2, "fat": 0.1, "carbs": 3.2},
    "菠菜":   {"calories": 24,  "protein": 2.6, "fat": 0.3, "carbs": 3.6},
    "生菜":   {"calories": 15,  "protein": 1.4, "fat": 0.2, "carbs": 2.9},
    "芹菜":   {"calories": 16,  "protein": 0.7, "fat": 0.2, "carbs": 3.0},
    "黄瓜":   {"calories": 16,  "protein": 0.7, "fat": 0.1, "carbs": 3.6},
    "番茄":   {"calories": 18,  "protein": 0.9, "fat": 0.2, "carbs": 3.9},
    "茄子":   {"calories": 25,  "protein": 1.0, "fat": 0.2, "carbs": 5.9},
    "冬瓜":   {"calories": 12,  "protein": 0.4, "fat": 0.2, "carbs": 2.6},
    "香菇":   {"calories": 22,  "protein": 2.2, "fat": 0.3, "carbs": 5.2},
    "胡萝卜": {"calories": 41,  "protein": 0.9, "fat": 0.2, "carbs": 9.6},
    "青椒":   {"calories": 22,  "protein": 0.9, "fat": 0.2, "carbs": 4.6},
}


def estimate_nutrients(food_name: str) -> dict[str, float] | None:
    """Look up per-100g nutrients for a food name. Returns None if not in the table.

    Caller is expected to ask the user (or web search) for a real number when None.
    """
    if food_name in AI_NUTRIENT_DEFAULTS:
        return dict(AI_NUTRIENT_DEFAULTS[food_name])
    for key, value in AI_NUTRIENT_DEFAULTS.items():
        if food_name in key or key in food_name:
            return dict(value)
    return None


def command_ai_estimate_meal(args: argparse.Namespace) -> int:
    """Estimate per-100g nutrients for a list of foods, then upsert the standard
    meal into the workbook with 备注='AI估算，待核验' on each food row."""
    path = workbook_path(args)
    data = load_workbook(path)
    foods_path = resolve_path(Path(args.workspace).expanduser(), args.foods_json)
    foods = json.loads(foods_path.read_text(encoding="utf-8"))
    if not isinstance(foods, list) or not foods:
        raise ValueError("--foods-json must be a non-empty JSON array of {食物名称, 食物类别, 标准重量g}")

    estimated: list[dict[str, Any]] = []
    unknown: list[str] = []
    detail_calories = 0.0
    for food in foods:
        name = str(food.get("食物名称", "")).strip()
        if not name:
            raise ValueError("每个食物必须包含 食物名称")
        est = estimate_nutrients(name)
        if est is None:
            unknown.append(name)
            continue
        weight = parse_float(food.get("标准重量g", ""), "标准重量g", positive=True)
        detail_calories += weight * est["calories"] / 100
        estimated.append({
            "食物名称": name,
            "食物类别": str(food.get("食物类别", "")).strip() or "其他",
            "标准重量g": str(weight),
            "每100g热量kcal": est["calories"],
            "每100g蛋白质g": est["protein"],
            "每100g脂肪g": est["fat"],
            "每100g碳水化合物g": est["carbs"],
            "备注": "AI估算，待核验",
        })

    if unknown and not getattr(args, "allow_unknown", False):
        print(json.dumps({
            "status": "unknown_foods",
            "unknown": unknown,
            "estimated": estimated,
            "note": "数据库中没有这些食物; 请补充或 --allow-unknown 强制写入(用户已确认)",
        }, ensure_ascii=False, indent=2))
        return 1

    # Append the standard-meal header (date/slot/name/calories) to each food.
    # 如果有 unknown 食物 + --allow-unknown, 为它们写"占位行" (每100g 字段空字符串,
    # 备注 "AI估算, 待核验 + 未知食物"), 让客户后续在 Excel 里手动补值.
    if not estimated and not unknown:
        raise ValueError("没有可写入的食物")

    for unknown_name in unknown:
        # 找用户传的 weight (来自 --foods-json 的同名 entry)
        weight = next((f.get("标准重量g", 0) for f in foods if f.get("食物名称") == unknown_name), 0)
        estimated.append({
            "食物名称": unknown_name,
            "食物类别": next((f.get("食物类别", "") for f in foods if f.get("食物名称") == unknown_name), "其他"),
            "标准重量g": str(weight),
            "每100g热量kcal": "",
            "每100g蛋白质g": "",
            "每100g脂肪g": "",
            "每100g碳水化合物g": "",
            "备注": "AI估算, 待核验 (未知食物, 需补营养要素)",
        })

    standard_calories = round(detail_calories)

    standard_calories = round(detail_calories)
    for food in estimated:
        food["日期"] = args.日期
        food["餐次"] = args.餐次
        food["标准餐名称"] = args.标准餐名称
        food["标准餐热量kcal"] = str(standard_calories)

    # Drop existing rows for the same date+slot, then append the new estimated rows.
    rows = [
        row for row in data["sheets"][MEAL_SHEET]
        if not (row.get("日期") == args.日期 and row.get("餐次") == args.餐次)
    ]
    for food in estimated:
        rows.append(ordered_row(food, MEAL_COLUMNS))
    data["sheets"][MEAL_SHEET] = rows
    save_workbook(path, data)
    print(json.dumps({
        "action": "estimated_and_written",
        "日期": args.日期,
        "餐次": args.餐次,
        "标准餐名称": args.标准餐名称,
        "标准餐热量kcal": standard_calories,
        "rows": len(estimated),
        "unknown": unknown,
        "status": "ok",
    }, ensure_ascii=False, indent=2))
    return 0


def command_list_day_output(args: argparse.Namespace) -> int:
    """List the per-day summary and label files for a given date, if they exist."""
    workspace = Path(args.workspace).expanduser()
    target_date = args.日期
    if not target_date or "-" not in target_date:
        raise ValueError("--日期 (YYYY-MM-DD) is required")
    year_month = "-".join(target_date.split("-")[:2])
    summary_path = workspace / "汇总表" / year_month / f"{target_date}_汇总表.xlsx"
    label_dir = workspace / "标签表" / year_month
    label_paths = sorted(label_dir.glob(f"{target_date}_*_标签表.xlsx")) if label_dir.exists() else []
    result = {
        "日期": target_date,
        "汇总表": {
            "path": str(summary_path),
            "exists": summary_path.exists(),
        },
        "标签表": [
            {"path": str(p), "exists": True, "meal_slot": p.stem.split("_")[1] if "_" in p.stem else None}
            for p in label_paths
        ],
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


def add_common(parser: argparse.ArgumentParser) -> None:
    # default=None so main() can hand off to resolve_workspace(), which prefers
    # the saved state.json path over the relative DEFAULT_WORKSPACE default.
    parser.add_argument("--workspace", default=None,
                        help="工作区路径；不传则用 ~/.client-meal-helper/state.json 里记住的")
    parser.add_argument("--workbook", default=WORKBOOK_FILE)


def add_order_args(parser: argparse.ArgumentParser) -> None:
    for column in ORDER_COLUMNS:
        parser.add_argument(f"--{column}", dest=column)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Manage WorkBuddy data in 配餐工作表.xlsx (2.0)")
    add_common(parser)
    subparsers = parser.add_subparsers(dest="command", required=True)

    init_parser = subparsers.add_parser("init")
    init_parser.add_argument("--overwrite", action="store_true")
    init_parser.set_defaults(func=command_init)

    validate_parser = subparsers.add_parser("validate")
    validate_parser.add_argument("--date")
    validate_parser.add_argument("--meal-slot", dest="meal_slot")
    validate_parser.set_defaults(func=command_validate)

    # 2.0: 1.0 时代的 list-orders / upsert-order / delete-order / append-meal-slot /
    # remove-meal-slot 已废弃 (字段名/订单粒度变了). 订单管理走:
    #   python scripts/manage_orders.py list-orders | create-order | delete-order

    list_meal_parser = subparsers.add_parser("list-standard-meal")
    list_meal_parser.add_argument("--日期", required=True)
    list_meal_parser.add_argument("--餐次", required=True)
    list_meal_parser.set_defaults(func=command_list_standard_meal)

    replace_meal_parser = subparsers.add_parser("replace-standard-meal")
    replace_meal_parser.add_argument("--日期", required=True)
    replace_meal_parser.add_argument("--餐次", required=True)
    replace_meal_parser.add_argument("--标准餐名称", required=True)
    replace_meal_parser.add_argument("--标准餐热量kcal", required=True)
    replace_meal_parser.add_argument("--foods-json", required=True)
    replace_meal_parser.add_argument("--skip-validation", dest="skip_validation", action="store_true")
    replace_meal_parser.set_defaults(func=command_replace_standard_meal)

    delete_meal_parser = subparsers.add_parser("delete-standard-meal")
    delete_meal_parser.add_argument("--日期", required=True)
    delete_meal_parser.add_argument("--餐次", required=True)
    delete_meal_parser.set_defaults(func=command_delete_standard_meal)

    ai_parser = subparsers.add_parser("ai-estimate-meal")
    ai_parser.add_argument("--日期", required=True)
    ai_parser.add_argument("--餐次", required=True)
    ai_parser.add_argument("--标准餐名称", required=True)
    ai_parser.add_argument("--foods-json", dest="foods_json", required=True,
                           help="Path to JSON array of {食物名称, 食物类别, 标准重量g}.")
    ai_parser.add_argument("--allow-unknown", dest="allow_unknown", action="store_true",
                           help="Write even if some foods are not in the local nutrient table.")
    ai_parser.set_defaults(func=command_ai_estimate_meal)

    list_day_parser = subparsers.add_parser("list-day-output")
    list_day_parser.add_argument("--日期", required=True)
    list_day_parser.set_defaults(func=command_list_day_output)

    args = parser.parse_args(argv)
    # Resolve workspace: --workspace CLI flag → state.json default → DEFAULT_WORKSPACE.
    # Saves the user from retyping the path every time after their first init.
    from workspace_state import resolve_workspace
    args.workspace = str(resolve_workspace(args.workspace))
    return args.func(args)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
