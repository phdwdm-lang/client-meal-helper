#!/usr/bin/env python3
"""Generate (or update in-place) per-day 标签表 workbooks.

Output layout:

  <workspace>/标签表/yyyy-MM/YYYY-MM-DD_<餐次>_标签表.xlsx

One file per meal slot on the target date. Each file has a single sheet
``配餐便签打印`` with one row per user meal in the format the Tomato
Label (番茄标签) site expects.

Behaviour mirrors generate_summary:
  * New file path: write full content for the requested slot.
  * In-place path: append new user rows, update changed cells, drop users
    that no longer order that slot. Rows are sorted by 用户编号 ascending.
  * ``--dry-run`` prints a structured diff without writing.
"""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any

from generate_meal_outputs import (
    build_foods,
    build_user_meals,
    detect_slots,
    format_date,
    label_rows,
    load_workbook,
    normalize_rows,
    require_columns,
    write_xlsx,
)
from generate_summary import (
    REQUIRED_ORDER,
    build_slot_payload,
    compute_diff,
    extract_data_rows_from_sheet,
    merge_data_rows,
    read_existing_summary_sheets,
    resolve_path,
    summary_data_columns,
    user_meal_to_data_row,
)
from meal_workbook_excel import MEAL_SHEET, ORDER_COLUMNS, ORDER_SHEET

DEFAULT_WORKSPACE = "配餐工作区"
WORKBOOK_FILE = "配餐工作表.xlsx"
LABEL_DIR = "标签表"
LABEL_SHEET_NAME = "配餐便签打印"


def label_path(workspace: Path, target_date: str, slot: str) -> Path:
    year_month = "-".join(target_date.split("-")[:2])
    return workspace / LABEL_DIR / year_month / f"{target_date}_{slot}_标签表.xlsx"


def user_meal_to_label_row(user_meal) -> list[object]:
    package = "；".join(
        f"{actual['食物名称']}{actual['最终分量g']}g" for actual in user_meal.foods
    )
    # 2.0: 加 1 列"订餐日期" (订单流水有这字段). 其他 6 列不变.
    return [
        user_meal.order["用户姓名"],
        user_meal.meal_calories,
        user_meal.protein,
        user_meal.fat,
        user_meal.carbs,
        package,
        user_meal.order.get("订餐日期", ""),  # 2.0 新增
    ]


def generate_labels(
    workspace: Path,
    target_date: str,
    meal_slots: list[str] | None,
    dry_run: bool,
) -> dict[str, Any]:
    workbook_path = resolve_path(workspace, WORKBOOK_FILE)
    main = load_workbook(workbook_path)
    orders = normalize_rows(main["sheets"][ORDER_SHEET], ORDER_COLUMNS)
    require_columns(main["sheets"][ORDER_SHEET], REQUIRED_ORDER, ORDER_SHEET)

    if meal_slots:
        slots = [s.strip() for s in meal_slots if s.strip()]
    else:
        slots = detect_slots(orders, target_date)
    if not slots:
        raise ValueError(f"未找到 {target_date} 的订餐数据")

    warnings: list[str] = []
    slot_results: list[dict[str, Any]] = []

    for slot in slots:
        try:
            meal_name, standard_calories, foods = build_foods(main["sheets"][MEAL_SHEET], target_date, slot)
        except ValueError as exc:
            warnings.append(str(exc))
            continue
        user_meals, slot_warnings = build_user_meals(orders, foods, target_date, slot)
        warnings.extend(slot_warnings)
        if not user_meals:
            warnings.append(f"{target_date} {slot} 没有订餐用户;跳过")
            continue

        path = label_path(workspace, target_date, slot)
        existing_mode = "create"
        existing_raw: list[list[str]] | None = None
        if path.exists():
            existing_mode = "in_place"
            with zipfile.ZipFile(path) as zf:
                from meal_workbook_excel import read_sheet_rows, read_shared_strings, sheet_targets
                ss = read_shared_strings(zf)
                tgt = sheet_targets(zf)
                if LABEL_SHEET_NAME in tgt:
                    existing_raw = read_sheet_rows(zf, tgt[LABEL_SHEET_NAME], ss)

        new_rows = [user_meal_to_label_row(um) for um in user_meals]
        # diff against existing data rows (existing is a list of list[str]; first row is header)
        if existing_raw is not None:
            existing_data_rows = []
            for row in existing_raw[1:]:
                if not row or not row[0]:
                    continue
                # 2.0: 7 列 (含订餐日期). 兼容老 6 列 (没订餐日期, 老数据迁移过渡期).
                existing_data_rows.append({
                    "用户姓名": row[0],
                    "本餐卡路里量kcal": row[1] if len(row) > 1 else "",
                    "蛋白质g": row[2] if len(row) > 2 else "",
                    "脂肪g": row[3] if len(row) > 3 else "",
                    "碳水化合物g": row[4] if len(row) > 4 else "",
                    "套餐食物": row[5] if len(row) > 5 else "",
                    "订餐日期": row[6] if len(row) > 6 else "",
                })
            new_data_rows = [
                {
                    "用户姓名": r[0],
                    "本餐卡路里量kcal": r[1],
                    "蛋白质g": r[2],
                    "脂肪g": r[3],
                    "碳水化合物g": r[4],
                    "套餐食物": r[5],
                    "订餐日期": r[6],
                } for r in new_rows
            ]
            diff = compute_diff(existing_data_rows, new_data_rows)
            slot_results.append({
                "path": str(path),
                "餐次": slot,
                "标准餐名称": meal_name,
                "订餐人数": len(user_meals),
                "add_count": len(diff["add"]),
                "remove_count": len(diff["remove"]),
                "modify_count": len(diff["modify"]),
                "diff": diff,
            })
        else:
            slot_results.append({
                "path": str(path),
                "餐次": slot,
                "标准餐名称": meal_name,
                "订餐人数": len(user_meals),
                "action": "create",
            })

        if not dry_run:
            path.parent.mkdir(parents=True, exist_ok=True)
            # Sort by user name ascending for stability across in-place edits.
            new_rows_sorted = sorted(new_rows, key=lambda r: str(r[0]))
            # 2.0: 7 列 (含订餐日期)
            payload = [[
                "用户姓名", "本餐卡路里量kcal", "蛋白质g", "脂肪g", "碳水化合物g", "套餐食物", "订餐日期"
            ], *new_rows_sorted]
            write_xlsx(path, [(LABEL_SHEET_NAME, payload)])

    return {
        "mode": "dry_run" if dry_run else "write",
        "slots": slot_results,
        "warnings": warnings,
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds") if not dry_run else None,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="生成或更新某天的标签表（番茄标签网站用的打印模板）"
    )
    parser.add_argument("--workspace", default=None,
                        help="工作区路径（不传则用 init 时记住的）")
    parser.add_argument("--target-date", dest="target_date", default=date.today().isoformat(),
                        help="目标日期，如 2026-05-26；不传默认今天")
    parser.add_argument("--meal-slots", dest="meal_slots",
                        help="只处理某些餐次；不传则按主簿实际有数据的餐次")
    parser.add_argument("--dry-run", dest="dry_run", action="store_true",
                        help="只打印会改什么，不实际写文件")
    from workspace_state import resolve_workspace
    args = parser.parse_args(argv)
    args.workspace = str(resolve_workspace(args.workspace))

    workspace = Path(args.workspace).expanduser()
    result = generate_labels(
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
