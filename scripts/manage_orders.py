#!/usr/bin/env python3
"""Manage the 订单流水 sheet (2.0).

Commands:
  - list-orders    [--订餐日期] [--用户编号] [--餐次]
  - create-order   --订餐日期 <YYYY-MM-DD> --用户编号 <U001> --餐次 <午餐|晚餐> [覆盖字段]
  - delete-order   --订单编号 <ORD-YYYYMMDD-U001-L>

设计点 (跟 1.0 时代不同):
  1. 一餐一行 (不再用 | 分隔餐次). 同一 (订餐日期, 用户编号, 餐次) 唯一,
     重复 create-order 报错让 AI 调 delete-order 删除.

  2. 订单编号自动生成 ORD-YYYYMMDD-用户编号-L/D. 改单不重新生成.

  3. create-order 必须先查用户档案. **2.1 起改成按餐次 slot-scoped 评估**:
     该餐次的 3 必填 (目标热量/配送地址/配送时间) + 联系电话 (4 字段) 全 ok
     才能录订单. 跟 global 9 必填全 ok 的语义不同 — 单餐用户场景下,
     用户只订一餐时, 另一餐的 3 必填 = "未定" 占位不再卡本餐下单.
     缺必填时返回 可录入订单(该餐次)=false + 该餐次缺哪些字段, Mavis 跟客户
     精准反问补全. (2.0 老行为: global 9 必填全 ok; 2.1 保留 global flag
     作为 "标准档案齐" 标志, 新增 per-slot flag 作为下单判断.)

  4. 配送地址/配送时间/联系电话 默认从用户档案带, 客户可单次覆盖
     (create-order 显式传值时优先用覆盖值).

  5. 本餐目标热量 默认从用户档案的"该餐次目标热量"带, 同样可单次覆盖.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from manage_user_archive import (
    KEY_MISSING,
    KEY_PLACEHOLDER,
    KEY_READY,
    KEY_READY_LUNCH,
    KEY_READY_DINNER,
    KEY_STATUS,
    REQUIRED_USER_FIELDS,
    SLOT_ORDER_FIELDS,
    SLOT_USER_TO_ORDER_FIELDS,
    VALID_SLOTS,
    assess_required_status,
    display_field_name,
    display_field_value,
    next_user_id,
    ordered_row,
    ready_for_order,
    ready_for_status,
)
from meal_workbook_excel import (
    ORDER_COLUMNS,
    ORDER_SHEET,
    USER_COLUMNS,
    USER_SHEET,
    read_business_workbook,
    write_xlsx,
)

WORKBOOK_FILE = "配餐工作表.xlsx"
SLOT_TO_CODE = {"午餐": "L", "晚餐": "D"}


def resolve_path(workspace: Path, path: str | Path) -> Path:
    parsed = Path(path).expanduser()
    return parsed if parsed.is_absolute() else workspace / parsed


def workbook_path(args: argparse.Namespace) -> Path:
    return resolve_path(Path(args.workspace).expanduser(), args.workbook)


def load_workbook(path: Path) -> dict[str, Any]:
    data, warnings = read_business_workbook(path)
    if warnings:
        print("Warnings:")
        for warning in warnings:
            print(f"- {warning}")
    return data


def save_workbook(path: Path, data: dict[str, Any]) -> None:
    from meal_workbook_excel import main_workbook_rows
    write_xlsx(path, main_workbook_rows(data))


def build_order_id(target_date: str, user_id: str, slot: str) -> str:
    """生成订单编号 ORD-YYYYMMDD-U001-L/D. 同 (date, user, slot) 唯一."""
    if slot not in SLOT_TO_CODE:
        raise ValueError(f"餐次必须是 {VALID_SLOTS} 之一, got {slot!r}")
    return f"ORD-{target_date.replace('-', '')}-{user_id}-{SLOT_TO_CODE[slot]}"


def slot_field_map(slot: str) -> dict[str, str]:
    """返回订单行字段 → 用户档案字段 的映射 (按餐次).

    2.2 起: 改成读 manage_user_archive.SLOT_USER_TO_ORDER_FIELDS 集中常量, 避免散落手写.
    """
    if slot not in SLOT_USER_TO_ORDER_FIELDS:
        raise ValueError(f"slot 必须是 {VALID_SLOTS} 之一, got {slot!r}")
    return dict(SLOT_USER_TO_ORDER_FIELDS[slot])


def find_user(rows: list[dict[str, str]], user_id: str | None) -> tuple[int, dict[str, str]] | None:
    for idx, row in enumerate(rows):
        if user_id and row.get("用户编号") == user_id:
            return (idx, row)
    return None


def find_order(rows: list[dict[str, str]], order_id: str) -> tuple[int, dict[str, str]] | None:
    for idx, row in enumerate(rows):
        if row.get("订单编号") == order_id:
            return (idx, row)
    return None


def command_list_orders(args: argparse.Namespace) -> int:
    data = load_workbook(workbook_path(args))
    rows = data["sheets"][ORDER_SHEET]
    if args.订餐日期:
        rows = [r for r in rows if r.get("订餐日期") == args.订餐日期]
    if args.用户编号:
        rows = [r for r in rows if r.get("用户编号") == args.用户编号]
    if args.餐次:
        rows = [r for r in rows if r.get("订餐餐次") == args.餐次]
    if not rows:
        print("No orders.")
        return 0
    print(f"订单流水: {len(rows)} 行")
    for idx, row in enumerate(rows, start=1):
        cols = [
            ("订单编号", row.get("订单编号", "")),
            ("订餐日期", row.get("订餐日期", "")),
            ("用户编号", row.get("用户编号", "")),
            ("用户姓名", row.get("用户姓名", "")),
            ("餐次", row.get("订餐餐次", "")),
            ("本餐目标热量", display_field_value("本餐目标热量kcal", row.get("本餐目标热量kcal", ""))),
            ("配送地址", row.get("配送地址", "")),
            ("配送时间", row.get("配送时间", "")),
            ("联系电话", row.get("联系电话", "")),
            ("用户备注", row.get("用户备注", "")),
        ]
        print(f"[{idx}]")
        for label, value in cols:
            print(f"  {label}: {value}")
    return 0


def command_create_order(args: argparse.Namespace) -> int:
    """下单. 委托给 _create_order_inner. 失败抛 ValueError + 友好 JSON 错误输出."""
    path = workbook_path(args)
    try:
        _create_order_inner(path, args)
    except ValueError as exc:
        # 区分"档案不齐" (返回 KEY_STATUS 详情) vs "订单已存在" (返回 状态: 已存在) vs 其他错误
        msg = str(exc)
        if "档案不齐" in msg or "不能录入订单" in msg or "该餐次档案不齐" in msg:
            # 重新跑前置检查拿详情
            data = load_workbook(path)
            user_rows = data["sheets"][USER_SHEET]
            user_match = find_user(user_rows, args.用户编号)
            if user_match:
                _, user_row = user_match
                user_row = ordered_row(user_row, USER_COLUMNS)
                status = assess_required_status(user_row)
                # 2.1: per-slot 评估 (跟 _create_order_inner 用同一份逻辑)
                ready_global, missing_global, placeholder_global = ready_for_order(status)
                ready_slot, missing_slot, placeholder_slot = ready_for_status(status, slot=args.餐次)
                out = {
                    "状态": "档案不齐",
                    "用户编号": user_row.get("用户编号", ""),
                    "用户姓名": user_row.get("用户姓名", ""),
                    "餐次": args.餐次,
                    KEY_STATUS: status,
                    KEY_READY: ready_global,                              # backward compat: 9 必填全 ok?
                    KEY_READY_LUNCH: ready_for_status(status, slot="午餐")[0],   # 2.1 新增
                    KEY_READY_DINNER: ready_for_status(status, slot="晚餐")[0], # 2.1 新增
                    # 2.1: per-slot 缺/占位详情 (供 Mavis 精准反问)
                    f"{KEY_MISSING}({args.餐次})": missing_slot,
                    f"{KEY_PLACEHOLDER}({args.餐次})": placeholder_slot,
                    KEY_MISSING: missing_global,
                    KEY_PLACEHOLDER: placeholder_global,
                    "缺哪些字段": missing_slot + placeholder_slot,  # 该餐次相关的 (per-slot)
                    "提示": msg,
                }
                print(json.dumps(out, ensure_ascii=False, indent=2))
                return 1
        if "已存在" in msg:
            # 重新拿订单详情
            data = load_workbook(path)
            order_rows = data["sheets"][ORDER_SHEET]
            new_order_id = build_order_id(args.订餐日期, args.用户编号, args.餐次)
            existing = find_order(order_rows, new_order_id)
            if existing:
                _, ex_row = existing
                out = {
                    "状态": "已存在",
                    "订单编号": new_order_id,
                    "订餐日期": ex_row.get("订餐日期", ""),
                    "用户编号": ex_row.get("用户编号", ""),
                    "用户姓名": ex_row.get("用户姓名", ""),
                    "餐次": ex_row.get("订餐餐次", ""),
                    "提示": msg,
                }
                print(json.dumps(out, ensure_ascii=False, indent=2))
                return 1
        # 其他 ValueError (用户编号不存在 / 日期格式错 / 字段为空)
        raise
    # 成功: 重新读 + 输出.
    data = load_workbook(path)
    new_order_id = build_order_id(args.订餐日期, args.用户编号, args.餐次)
    match = find_order(data["sheets"][ORDER_SHEET], new_order_id)
    if not match:
        return 0
    _, order_row = match
    out = {
        "操作": "已下单",
        "订单编号": order_row["订单编号"],
        "订餐日期": order_row["订餐日期"],
        "用户编号": order_row["用户编号"],
        "用户姓名": order_row["用户姓名"],
        "餐次": order_row["订餐餐次"],
        "本餐目标热量": display_field_value("本餐目标热量kcal", order_row["本餐目标热量kcal"]),
        "配送地址": order_row["配送地址"],
        "配送时间": order_row["配送时间"],
        "联系电话": order_row["联系电话"],
        "用户备注": order_row["用户备注"],
        "状态": "ok",
        "提示": f"已为 {order_row['用户姓名']} 录入 {order_row['订餐餐次']} 订单 {order_row['订单编号']}",
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def command_delete_order(args: argparse.Namespace) -> int:
    if not args.订单编号:
        raise ValueError("--订单编号 is required (例 ORD-20260526-U001-L)")
    path = workbook_path(args)
    data = load_workbook(path)
    order_rows = data["sheets"][ORDER_SHEET]
    match = find_order(order_rows, args.订单编号)
    if not match:
        raise ValueError(f"未找到订单 {args.订单编号}")
    idx, row = match
    kept = [r for i, r in enumerate(order_rows) if i != idx]
    data["sheets"][ORDER_SHEET] = kept
    save_workbook(path, data)
    out = {
        "操作": "已删除",
        "订单编号": row.get("订单编号", ""),
        "订餐日期": row.get("订餐日期", ""),
        "用户编号": row.get("用户编号", ""),
        "用户姓名": row.get("用户姓名", ""),
        "餐次": row.get("订餐餐次", ""),
        "状态": "ok",
        "提示": f"已删除 {row.get('用户姓名', '')} 的 {row.get('订餐餐次', '')} 订单 {row.get('订单编号', '')}",
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def command_update_order(args: argparse.Namespace) -> int:
    """改单个订单的 5 个可选覆盖字段 (本餐目标热量kcal / 配送地址 / 配送时间 / 联系电话 / 用户备注).

    订单编号 / 订餐日期 / 用户编号 / 用户姓名 / 订餐餐次 5 个定位字段**不能改** (改主键含义变了).
    改后必填字段不能为空, 不能是 "未定".

    用例: 客户"今天张三的午餐改到 XX 地址" → update-order --订单编号 ORD-...-U001-L --配送地址 "XX 地址"
    """
    if not args.订单编号:
        raise ValueError("--订单编号 is required (例 ORD-20260526-U001-L)")
    path = workbook_path(args)
    data = load_workbook(path)
    order_rows = data["sheets"][ORDER_SHEET]
    match = find_order(order_rows, args.订单编号)
    if not match:
        raise ValueError(f"未找到订单 {args.订单编号}")
    idx, old_row = match
    old_row = ordered_row(old_row, ORDER_COLUMNS)

    # 收集要改的字段 (5 个可选覆盖字段, 其他 5 个定位字段不能改).
    editable = ("本餐目标热量kcal", "配送地址", "配送时间", "联系电话", "用户备注")
    changes: dict[str, str] = {}
    for col in editable:
        v = getattr(args, col, None)
        if v is not None:
            changes[col] = str(v).strip()
    if not changes:
        raise ValueError(
            f"至少传一个要改的字段 ({', '.join('--' + c for c in editable)}). "
            f"如果想改 订餐日期/用户编号/餐次 这种定位字段, 请 delete-order + create-order"
        )

    # 应用变更.
    new_row = dict(old_row)
    new_row.update(changes)
    new_row = ordered_row(new_row, ORDER_COLUMNS)

    # 校验: 4 个必填非空字段 (除用户备注) 改后不能空, 不能是 "未定".
    errors: list[str] = []
    for col in ("本餐目标热量kcal", "配送地址", "配送时间", "联系电话"):
        v = new_row.get(col, "")
        if not v:
            errors.append(f"必填字段 {col} 改后不能为空 (旧值: {old_row.get(col, '')!r})")
        elif v == "未定":
            errors.append(f"必填字段 {col} 改后不能是 '未定' (订单不允许占位符)")
    if errors:
        raise ValueError("; ".join(errors))

    order_rows[idx] = new_row
    save_workbook(path, data)

    # 变更前后对比 (只列真改了的字段).
    field_changes: dict[str, dict[str, str]] = {}
    for col, new_v in changes.items():
        old_v = old_row.get(col, "")
        if old_v != new_v:
            field_changes[col] = {"原值": old_v, "新值": new_v}
    out = {
        "操作": "已更新",
        "订单编号": new_row["订单编号"],
        "订餐日期": new_row["订餐日期"],
        "用户编号": new_row["用户编号"],
        "用户姓名": new_row["用户姓名"],
        "餐次": new_row["订餐餐次"],
        "本餐目标热量": display_field_value("本餐目标热量kcal", new_row["本餐目标热量kcal"]),
        "配送地址": new_row["配送地址"],
        "配送时间": new_row["配送时间"],
        "联系电话": new_row["联系电话"],
        "用户备注": new_row["用户备注"],
        "变更字段": field_changes,
        "状态": "ok",
        "提示": f"已更新 {new_row['用户姓名']} 的 {new_row['订餐餐次']} 订单 {new_row['订单编号']}",
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def command_create_orders(args: argparse.Namespace) -> int:
    """批量 create-order: --orders-json 是 JSON array of single create-order 参数.

    每个 item 是 5 个必传 + 5 个可选覆盖字段的 dict (例 {"订餐日期": "2026-05-27", "用户编号": "U001", "餐次": "午餐", "配送时间": "12:30-13:00"}).

    用例: 客户"今天张三李四王五订午餐 + 张三王五订晚餐" → Mavis 一次传 5 item JSON,
    命令串行执行 5 次 create-order 逻辑, 统一返回结果.
    """
    if not args.orders_json:
        raise ValueError("--orders-json is required (例 --orders-json <path> 或 <(echo '[...]')")
    json_path = Path(args.workspace).expanduser() / args.orders_json
    if not json_path.exists():
        # 尝试绝对路径
        json_path = Path(args.orders_json).expanduser()
    if not json_path.exists():
        raise ValueError(f"找不到 orders JSON 文件: {args.orders_json}")
    try:
        items = json.loads(json_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"orders JSON 解析失败: {exc}") from None
    if not isinstance(items, list) or not items:
        raise ValueError("--orders-json 必须是非空 JSON 数组, 每个 item 是一单")

    # 串行执行 (避免并发修改 workbook 冲突). 每单走 _create_order_inner, 失败不影响其他单.
    path = workbook_path(args)
    results: list[dict[str, Any]] = []
    success_count = 0
    fail_count = 0
    for idx, item in enumerate(items, start=1):
        if not isinstance(item, dict):
            results.append({
                "index": idx,
                "status": "skipped",
                "reason": f"item 不是 dict: {item!r}",
            })
            fail_count += 1
            continue
        # 模拟 argparse: 构造 sub-namespace
        sub = argparse.Namespace()
        sub.workspace = args.workspace
        sub.workbook = args.workbook
        # 4 个必传
        sub.订餐日期 = item.get("订餐日期")
        sub.用户编号 = item.get("用户编号")
        sub.餐次 = item.get("餐次")
        # 5 个可选覆盖
        for col in ("本餐目标热量kcal", "配送地址", "配送时间", "联系电话", "用户备注"):
            setattr(sub, col, item.get(col))
        try:
            _create_order_inner(path, sub)
            results.append({
                "index": idx,
                "用户编号": sub.用户编号,
                "餐次": sub.餐次,
                "status": "ok",
            })
            success_count += 1
        except (ValueError, SystemExit) as exc:
            results.append({
                "index": idx,
                "用户编号": sub.用户编号,
                "餐次": sub.餐次,
                "status": "failed",
                "error": str(exc),
            })
            fail_count += 1
    out = {
        "操作": "批量下单",
        "总数": len(items),
        "成功": success_count,
        "失败": fail_count,
        "结果": results,
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0 if fail_count == 0 else 1


def _create_order_inner(path: Path, args: argparse.Namespace) -> None:
    """command_create_order 的核心逻辑 (供 command_create_orders 复用). 失败抛 ValueError."""
    if not args.订餐日期:
        raise ValueError("--订餐日期 is required (YYYY-MM-DD)")
    if not args.用户编号:
        raise ValueError("--用户编号 is required (例 U001)")
    if not args.餐次 or args.餐次 not in VALID_SLOTS:
        raise ValueError(f"--餐次 必须是 {VALID_SLOTS} 之一")
    import re as _re
    if not _re.match(r"^\d{4}-\d{2}-\d{2}$", args.订餐日期):
        raise ValueError(f"--订餐日期 必须是 YYYY-MM-DD 格式, got {args.订餐日期!r}")

    data = load_workbook(path)
    user_rows = data["sheets"][USER_SHEET]
    order_rows = data["sheets"][ORDER_SHEET]

    user_match = find_user(user_rows, args.用户编号)
    if not user_match:
        raise ValueError(f"用户编号 {args.用户编号} 不在用户档案中; 请先调 create-user 建档")
    _, user_row = user_match
    user_row = ordered_row(user_row, USER_COLUMNS)

    status = assess_required_status(user_row)
    # 2.1: 按餐次 slot-scoped 检查 (只查该餐次的 3 必填 + 联系电话 = 4 字段),
    # 而不是 global 9 必填. 单餐用户场景 (e.g. 小寒只订午餐, 晚餐 3 必填 = "未定")
    # 不再被错误地阻断. global flag 仍保留给 必填完成度 详情展示.
    ready_global, missing_global, placeholder_global = ready_for_order(status)
    ready_slot, missing_slot, placeholder_slot = ready_for_status(status, slot=args.餐次)
    if not ready_slot:
        user_name = user_row.get("用户姓名", "")
        blocking = missing_slot + placeholder_slot
        # 明确指出是 slot-scoped 不齐, 不是 global 不齐.
        slot_required = SLOT_ORDER_FIELDS[args.餐次]
        slot_required_names = [display_field_name(f) for f in slot_required]
        raise ValueError(
            f"{user_name} 的{args.餐次}档案不齐, 不能下单该餐次 ({len(blocking)} 个该餐次必填未补: "
            f"{', '.join(blocking)}). 该餐次需必填: {', '.join(slot_required_names)}. "
            f"注: global 8 必填仍有 {len(missing_global) + len(placeholder_global)} 项未补, "
            f"补全后才能录其他餐次的订单."
        )

    new_order_id = build_order_id(args.订餐日期, args.用户编号, args.餐次)
    if find_order(order_rows, new_order_id):
        raise ValueError(f"订单 {new_order_id} 已存在; 请先 delete-order 再 create-order")

    field_map = slot_field_map(args.餐次)
    order_row: dict[str, str] = {col: "" for col in ORDER_COLUMNS}
    order_row["订单编号"] = new_order_id
    order_row["订餐日期"] = args.订餐日期
    order_row["用户编号"] = user_row.get("用户编号", "")
    order_row["用户姓名"] = user_row.get("用户姓名", "")
    order_row["订餐餐次"] = args.餐次
    for order_col, user_col in field_map.items():
        v = str(user_row.get(user_col, "") or "").strip()
        order_row[order_col] = v
    order_row["联系电话"] = str(user_row.get("联系电话", "") or "").strip()

    for col in ORDER_COLUMNS:
        if col in ("订单编号", "订餐日期", "用户编号", "用户姓名", "订餐餐次"):
            continue
        v = getattr(args, col, None)
        if v is not None:
            order_row[col] = str(v).strip()

    for col, v in order_row.items():
        if col == "用户备注":
            continue
        if not v:
            raise ValueError(f"订单字段 {col} 不能为空")
        if v == "未定":
            raise ValueError(f"订单字段 {col} 不能是 '未定'")

    order_row = ordered_row(order_row, ORDER_COLUMNS)
    order_rows.append(order_row)
    save_workbook(path, data)


def add_common(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--workspace", default=None,
                        help="工作区路径; 不传则用 ~/.client-meal-helper/state.json 里记住的")
    parser.add_argument("--workbook", default=WORKBOOK_FILE)


def add_order_args(parser: argparse.ArgumentParser) -> None:
    """为每个 ORDER_COLUMNS 字段加 --{field} dest=field. 不 required, create-order 内部校验."""
    for column in ORDER_COLUMNS:
        parser.add_argument(f"--{column}", dest=column)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Manage the 订单流水 sheet (2.0)")
    add_common(parser)
    subparsers = parser.add_subparsers(dest="command", required=True)

    list_parser = subparsers.add_parser("list-orders")
    list_parser.add_argument("--订餐日期")
    list_parser.add_argument("--用户编号")
    list_parser.add_argument("--餐次", choices=VALID_SLOTS)
    list_parser.set_defaults(func=command_list_orders)

    create_parser = subparsers.add_parser("create-order")
    create_parser.add_argument("--订餐日期", required=True)
    create_parser.add_argument("--用户编号", required=True)
    create_parser.add_argument("--餐次", required=True, choices=VALID_SLOTS, dest="餐次")
    for col in ("本餐目标热量kcal", "配送地址", "配送时间", "联系电话", "用户备注"):
        create_parser.add_argument(f"--{col}", dest=col)
    create_parser.set_defaults(func=command_create_order)

    update_parser = subparsers.add_parser("update-order")
    update_parser.add_argument("--订单编号", required=True)
    for col in ("本餐目标热量kcal", "配送地址", "配送时间", "联系电话", "用户备注"):
        update_parser.add_argument(f"--{col}", dest=col)
    update_parser.set_defaults(func=command_update_order)

    delete_parser = subparsers.add_parser("delete-order")
    delete_parser.add_argument("--订单编号", required=True)
    delete_parser.set_defaults(func=command_delete_order)

    create_orders_parser = subparsers.add_parser("create-orders")
    create_orders_parser.add_argument("--orders-json", dest="orders_json", required=True,
                                      help="Path to JSON array of order dicts (5 必传 + 5 可选覆盖字段 per item)")
    create_orders_parser.set_defaults(func=command_create_orders)

    # 2.2 起: batch-create-orders 作为 create-orders 的 alias (名字更直白, 跟"批量" 语义对得上).
    # 行为跟 create-orders 完全一致 (委托给 command_create_orders).
    # 原 create-orders 保留 (backward compat).
    batch_parser = subparsers.add_parser("batch-create-orders")
    batch_parser.add_argument("--orders-json", dest="orders_json", required=True,
                              help="Path to JSON array of order dicts (5 必传 + 5 可选覆盖字段 per item). "
                                   "跟 create-orders --orders-json 行为一致.")
    batch_parser.set_defaults(func=command_create_orders)

    args = parser.parse_args(argv)
    from workspace_state import resolve_workspace
    args.workspace = str(resolve_workspace(args.workspace))
    return args.func(args)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
