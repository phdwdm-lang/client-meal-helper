#!/usr/bin/env python3
"""Manage the 用户档案 sheet (2.0).

Commands:
  - list-users   [--user-id] [--user-name]
  - get-user     --user-id <U001>  |  --user-name <张三>
  - create-user  --用户姓名 <name> [其他字段...]
  - update-user  --user-id <U001> | --user-name <张三> [要改的字段...]

设计点 (跟 1.0 时代不同):
  1. create-user 不会因为必填字段缺失而拒绝 — 它会建档 + 输出"必填状态"评估.
     必填字段可以是空, 也可以是 "未定" 占位符. AI 拿到 ready_for_order=false
     + missing_for_order 列表后, 在对话里反问客户拿到真值, 然后调 update-user
     补齐. 等所有必填字段状态是 'ok' 后 AI 才能 create-order 录入订单.

  2. "未定" = 占位符, 不算真值. 必填字段值是 "未定" 跟空一样都阻断
     create-order. AI 必须告知用户需补充信息后才能录入订单.

  3. AI 不会自动反推必填值. 必填字段必须有客户告知的真值. (跟 1.0 的
     infer_missing_target_kcal 公式时代彻底分家 — 那个公式在 2.0 不再调用.)
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from meal_workbook_excel import (
    USER_COLUMNS,
    USER_SHEET,
    read_business_workbook,
    write_xlsx,
)

WORKBOOK_FILE = "配餐工作表.xlsx"

# 9 必填字段 (1 个 AI 自动分配 + 8 个客户告知).
# 客户可以填 "未定" 作为占位符, 但 create-order 之前必须都补成真值.
REQUIRED_USER_FIELDS = [
    "用户姓名",
    "午餐目标热量kcal",
    "晚餐目标热量kcal",
    "午餐配送地址",
    "晚餐配送地址",
    "午餐配送时间",
    "晚餐配送时间",
    "联系电话",
]
# 用户编号 不在 REQUIRED_USER_FIELDS 里 — 因为 AI 永远自动分配, 不会缺.

# Mavis 友好的字段展示名 (去掉单位后缀). 输出给 Mavis 时用这些名字.
# 单位从字段名后缀 (kcal/cm/%/kg) 提到值里 (e.g. "500" → "500 千卡"), 这样
# Mavis 跟客户对话时直接用"午餐目标热量 500 千卡"而不是"午餐目标热量kcal 500".
FIELD_DISPLAY_NAME = {
    "用户姓名": "用户姓名",
    "性别": "性别",
    "年龄": "年龄",
    "身高cm": "身高",
    "体重kg": "体重",
    "BMI": "BMI",
    "体脂率%": "体脂率",
    "忌口": "忌口",
    "每日可摄入热量kcal": "每日可摄入热量",
    "午餐目标热量kcal": "午餐目标热量",
    "晚餐目标热量kcal": "晚餐目标热量",
    "午餐配送地址": "午餐配送地址",
    "晚餐配送地址": "晚餐配送地址",
    "午餐配送时间": "午餐配送时间",
    "晚餐配送时间": "晚餐配送时间",
    "联系电话": "联系电话",
    "备注": "备注",
}
FIELD_UNIT = {
    "身高cm": "cm",
    "体重kg": "kg",
    "体脂率%": "%",
    "每日可摄入热量kcal": "千卡",
    "午餐目标热量kcal": "千卡",
    "晚餐目标热量kcal": "千卡",
    # 订单流水的"本餐目标热量kcal"也是数值字段, 同样加千卡后缀.
    "本餐目标热量kcal": "千卡",
}


def display_field_name(raw_name: str) -> str:
    return FIELD_DISPLAY_NAME.get(raw_name, raw_name)


def display_field_value(raw_name: str, value: str) -> str:
    """把字段值渲染成 Mavis 友好的展示形式.

    数值字段 (kcal/cm/%/kg): 加单位后缀 (e.g. "500" → "500 千卡")
    其它字段: 原值返回
    空值/未定: 友好提示 ("未填" / "未定")
    """
    v = str(value or "").strip()
    if not v:
        return "未填"
    if v == "未定":
        return "未定"
    unit = FIELD_UNIT.get(raw_name)
    if unit:
        return f"{v} {unit}"
    return v


# Mavis 友好的键名 (脚本内部程序处理用 raw key, 输出 JSON 用这些中文 key).
KEY_READY = "可录入订单"
KEY_READY_LUNCH = "可录入订单(午餐)"
KEY_READY_DINNER = "可录入订单(晚餐)"
KEY_MISSING = "空缺字段"
KEY_PLACEHOLDER = "占位字段"
KEY_STATUS = "必填完成度"

# Slot-scoped 必填字段映射: 每个餐次的 3 必填 (raw 字段名).
# 2.2 起: 集中定义. ready_for_status / get-user / create-order 阻断 / slot_field_map
# 都从这个常量读, 避免散落手写.
SLOT_REQUIRED_FIELDS: dict[str, list[str]] = {
    "午餐": ["午餐目标热量kcal", "午餐配送地址", "午餐配送时间"],
    "晚餐": ["晚餐目标热量kcal", "晚餐配送地址", "晚餐配送时间"],
}
# Slot-scoped 必填还要再带 "联系电话" (跟 slot 无关, 但 create-order 必用).
SLOT_ORDER_FIELDS: dict[str, list[str]] = {
    "午餐": ["午餐目标热量kcal", "午餐配送地址", "午餐配送时间", "联系电话"],
    "晚餐": ["晚餐目标热量kcal", "晚餐配送地址", "晚餐配送时间", "联系电话"],
}
# Slot 合法值 (跟 2.0/2.1 保持一致, 集中放在这里供 manage_orders 等其他模块 import).
VALID_SLOTS: tuple[str, ...] = ("午餐", "晚餐")
# Slot → 订单行字段 (本餐目标热量kcal / 配送地址 / 配送时间) 的映射,
# 跟 SLOT_REQUIRED_FIELDS[slot] 一一对应 (同源, 减少散落手写).
SLOT_USER_TO_ORDER_FIELDS: dict[str, dict[str, str]] = {
    "午餐": {
        "本餐目标热量kcal": "午餐目标热量kcal",
        "配送地址": "午餐配送地址",
        "配送时间": "午餐配送时间",
    },
    "晚餐": {
        "本餐目标热量kcal": "晚餐目标热量kcal",
        "配送地址": "晚餐配送地址",
        "配送时间": "晚餐配送时间",
    },
}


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


def ordered_row(row: dict[str, Any], columns: list[str]) -> dict[str, str]:
    out: dict[str, str] = {}
    for column in columns:
        value = row.get(column)
        out[column] = "" if value is None else str(value).strip()
    return out


def next_user_id(rows: list[dict[str, str]]) -> str:
    """Allocate the next free 用户编号 (U001, U002, ...).

    Scans existing rows for the largest N such that "U" + 3-digit N is
    already taken; returns U{N+1:03d}. Numeric suffix auto-expands past
    999 if needed.
    """
    max_n = 0
    for r in rows:
        uid = str(r.get("用户编号", "")).strip()
        if uid.startswith("U") and uid[1:].isdigit():
            max_n = max(max_n, int(uid[1:]))
    return f"U{max_n + 1:03d}"


def assess_required_status(row: dict[str, str]) -> dict[str, dict[str, str]]:
    """对 9 必填字段分别评估状态 (用 Mavis 友好的展示名 + 值格式).

    Returns {display_name: {"值": str, "状态": "ok"|"placeholder"|"missing"}}.

    ok:         真实值 (非空, 不是 "未定")
    placeholder: 客户明确写了 "未定" (值字符串是 "未定")
    missing:    字段为空 (客户没给, 也没写 "未定")

    字段名用 display_name (e.g. "午餐目标热量" 而不是 "午餐目标热量kcal"),
    值带单位 (e.g. "500 千卡" 而不是 "500"). Mavis 拿到后可以直接跟客户对话.
    """
    out: dict[str, dict[str, str]] = {}
    for raw_field in REQUIRED_USER_FIELDS:
        v = str(row.get(raw_field, "") or "").strip()
        display_name = display_field_name(raw_field)
        if not v:
            out[display_name] = {"值": "未填", "状态": "missing"}
        elif v == "未定":
            out[display_name] = {"值": "未定", "状态": "placeholder"}
        else:
            out[display_name] = {"值": display_field_value(raw_field, v), "状态": "ok"}
    return out


def ready_for_order(status: dict[str, dict[str, str]]) -> tuple[bool, list[str], list[str]]:
    """判断用户档案是否可录入订单 (所有 9 必填都 ok).

    Backward compat 包装: 等价于 ready_for_status(status, slot=None).
    旧脚本/老 wrapper 仍可调用, 行为跟 2.0 一致 (global 评估).

    Returns (ready, missing_display, placeholder_display):
      ready:              True if all 9 fields are 'ok'
      missing_display:    display_name 列表 (空缺的)
      placeholder_display: display_name 列表 (填了 "未定" 的)
    """
    return ready_for_status(status, slot=None)


def ready_for_status(
    status: dict[str, dict[str, str]],
    slot: str | None = None,
) -> tuple[bool, list[str], list[str]]:
    """判断用户档案是否可录入订单 (2.1: 按餐次 slot-scoped 评估).

    Args:
      status:  assess_required_status(row) 输出. key 是 display_name (e.g. "午餐目标热量").
      slot:    "午餐" / "晚餐" → 检查该餐次的 3 必填 + 联系电话 (4 字段) 都 ok.
               None       → 检查 9 必填全 ok (跟 2.0 行为一致, 保留 global flag 含义).

    Returns (ready, missing_display, placeholder_display):
      ready:              True if (per-slot) 必填都 'ok'
      missing_display:    display_name 列表 (空缺的)
      placeholder_display: display_name 列表 (填了 "未定" 的)

    Note: 3 个 SLOT_REQUIRED_FIELDS (slot 3 必填) 一定包含在 missing/placeholder 列表里
    (如果不全 ok). 联系电话 当 slot != None 时也被包含 (因为订单必带), 即使 slot 3
    必填全 ok 但 联系电话 未定, 也会返回 (False, [], [联系电话]).

    Backward compat: 老调用方传 status 不传 slot, 走 global 路径, 跟 2.0 完全一致.
    """
    if slot is None:
        # global 评估: 9 必填 (含 8 客户告知的 + 用户姓名; 用户编号 AI 分配不算)
        target_fields = REQUIRED_USER_FIELDS
    else:
        if slot not in SLOT_REQUIRED_FIELDS:
            raise ValueError(f"slot 必须是 {list(SLOT_REQUIRED_FIELDS)} 之一, got {slot!r}")
        # slot-scoped 评估: 该餐次 3 必填 + 联系电话 = 4 字段.
        target_fields = SLOT_ORDER_FIELDS[slot]

    missing: list[str] = []
    placeholder: list[str] = []
    for raw_field in target_fields:
        display_name = display_field_name(raw_field)
        info = status.get(display_name)
        if info is None:
            # raw_field 不在 status 里 (e.g. 用户姓名/编号 等不在 8 必填里的).
            # 对于 8 必填 + 联系电话 + 用户编号/姓名, status 里至少都覆盖.
            # 兜底: 当 missing 处理.
            missing.append(display_name)
            continue
        if info["状态"] == "missing":
            missing.append(display_name)
        elif info["状态"] == "placeholder":
            placeholder.append(display_name)
    return (not missing and not placeholder, missing, placeholder)


def find_user(rows: list[dict[str, str]], user_id: str | None, user_name: str | None) -> list[tuple[int, dict[str, str]]]:
    """Find user archive rows by 用户编号 or 用户姓名. Returns [(idx, row), ...]."""
    matches: list[tuple[int, dict[str, str]]] = []
    for idx, row in enumerate(rows):
        if user_id and row.get("用户编号") == user_id:
            matches.append((idx, row))
        elif user_name and row.get("用户姓名") == user_name:
            matches.append((idx, row))
    return matches


def command_list_users(args: argparse.Namespace) -> int:
    data = load_workbook(workbook_path(args))
    rows = data["sheets"][USER_SHEET]
    if args.user_id:
        rows = [r for r in rows if r.get("用户编号") == args.user_id]
    if args.user_name:
        rows = [r for r in rows if r.get("用户姓名") == args.user_name]
    if not rows:
        print("No users.")
        return 0
    print(f"用户档案: {len(rows)} 行")
    for idx, row in enumerate(rows, start=1):
        status = assess_required_status(row)
        ready, missing, placeholder = ready_for_order(status)
        flags: list[str] = []
        if missing:
            flags.append(f"空 {len(missing)} 项")
        if placeholder:
            flags.append(f"未定 {len(placeholder)} 项")
        flag_str = f"  ⚠️  {', '.join(flags)}" if flags else "  ✅"
        print(f"[{idx}] {row.get('用户编号', '?')} {row.get('用户姓名', '?')}{flag_str}")
    return 0


def command_get_user(args: argparse.Namespace) -> int:
    if not args.user_id and not args.user_name:
        raise ValueError("必须传 --user-id 或 --user-name")
    data = load_workbook(workbook_path(args))
    rows = data["sheets"][USER_SHEET]
    matches = find_user(rows, args.user_id, args.user_name)
    if not matches:
        print(json.dumps({"状态": "未找到", "用户编号": args.user_id or "", "用户姓名": args.user_name or ""}, ensure_ascii=False, indent=2))
        return 1
    if len(matches) > 1:
        print(json.dumps({
            "状态": "重名",
            "用户姓名": args.user_name or "",
            "匹配的用户编号": [r.get("用户编号", "") for _, r in matches],
            "提示": "用户姓名有重名, 请传 --user-id 定位",
        }, ensure_ascii=False, indent=2))
        return 1
    _, row = matches[0]
    status = assess_required_status(row)
    ready, missing, placeholder = ready_for_order(status)
    # 2.1: 按餐次独立评估 (slot-scoped) — 单餐用户场景用.
    ready_lunch, missing_lunch, placeholder_lunch = ready_for_status(status, slot="午餐")
    ready_dinner, missing_dinner, placeholder_dinner = ready_for_status(status, slot="晚餐")
    user_name = row.get("用户姓名", "")
    user_id = row.get("用户编号", "")
    # 档案里所有字段用 display_name 展示 (e.g. "午餐目标热量 500 千卡" 而不是 "午餐目标热量kcal 500").
    profile: dict[str, str] = {}
    for col in USER_COLUMNS:
        v = str(row.get(col, "") or "").strip()
        profile[display_field_name(col)] = display_field_value(col, v)
    out: dict[str, Any] = {
        "状态": "ok",
        "用户编号": user_id,
        "用户姓名": user_name,
        "档案": profile,
        KEY_STATUS: status,
        KEY_READY: ready,
        KEY_READY_LUNCH: ready_lunch,
        KEY_READY_DINNER: ready_dinner,
        # per-slot 缺/占位详情 (供 Mavis 精准反问).
        f"{KEY_MISSING}(午餐)": missing_lunch,
        f"{KEY_PLACEHOLDER}(午餐)": placeholder_lunch,
        f"{KEY_MISSING}(晚餐)": missing_dinner,
        f"{KEY_PLACEHOLDER}(晚餐)": placeholder_dinner,
        KEY_MISSING: missing,
        KEY_PLACEHOLDER: placeholder,
    }
    if not ready:
        blocking = missing + placeholder
        out["提示"] = (
            f"{user_name} 的档案还差 {len(blocking)} 个必填项: "
            f"{', '.join(blocking)}. "
            f"补全后才能录订单, 您方便告诉我吗?"
        )
    elif not ready_lunch or not ready_dinner:
        # global 齐了 (8 必填) 但某餐次不齐 (理论上不会发生, 但兜底)
        bad_slots: list[str] = []
        if not ready_lunch:
            bad_slots.append("午餐")
        if not ready_dinner:
            bad_slots.append("晚餐")
        out["提示"] = (
            f"{user_name} 的 global 必填齐, 但 {', '.join(bad_slots)} 餐次的 slot-scoped 必填不齐 (异常, 请联系 vendor)"
        )
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def command_create_user(args: argparse.Namespace) -> int:
    # 用户姓名是 create-user 的唯一硬必填 (没有姓名不算建档).
    if not args.用户姓名 or not str(args.用户姓名).strip():
        raise ValueError("--用户姓名 is required")
    if str(args.用户姓名).strip() == "未定":
        raise ValueError("--用户姓名 不能是 '未定' (没有真姓名不算建档)")

    path = workbook_path(args)
    data = load_workbook(path)
    rows = data["sheets"][USER_SHEET]

    # 用户编号: 不传 → 自动分配; 传了 → 校验唯一性.
    if args.用户编号:
        new_uid = str(args.用户编号).strip()
        if any(r.get("用户编号") == new_uid for r in rows):
            raise ValueError(f"用户编号 {new_uid} 已存在; 请用 update-user 修改, 或换一个新编号")
    else:
        new_uid = next_user_id(rows)
        user_id_was_auto_assigned = True

    # 收集所有传入字段 (排除命令行专用 flags).
    incoming: dict[str, str] = {}
    for col in USER_COLUMNS:
        if col == "用户编号":
            continue
        val = getattr(args, col, None)
        if val is not None:
            incoming[col] = str(val).strip()

    new_row: dict[str, str] = {col: "" for col in USER_COLUMNS}
    new_row["用户编号"] = new_uid
    new_row["用户姓名"] = str(args.用户姓名).strip()
    for k, v in incoming.items():
        if k != "用户姓名":
            new_row[k] = v
    new_row = ordered_row(new_row, USER_COLUMNS)

    rows.append(new_row)
    save_workbook(path, data)

    status = assess_required_status(new_row)
    ready, missing, placeholder = ready_for_order(status)
    user_name = new_row["用户姓名"]
    out: dict[str, Any] = {
        "操作": "已建档",
        "用户编号": new_uid,
        "用户姓名": user_name,
        "状态": "ok",
        KEY_STATUS: status,
        KEY_READY: ready,
        KEY_MISSING: missing,
        KEY_PLACEHOLDER: placeholder,
    }
    if user_id_was_auto_assigned:
        out["提示"] = f"用户编号 {new_uid} 已自动分配"
    if not ready:
        blocking = missing + placeholder
        out["提示"] = (out.get("提示", "") + f" {user_name} 的档案还差 {len(blocking)} 个必填项: {', '.join(blocking)}. 补全后才能录订单, 您方便告诉我吗?").strip()
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def command_update_user(args: argparse.Namespace) -> int:
    if not args.user_id and not args.user_name:
        raise ValueError("必须传 --user-id 或 --user-name")
    path = workbook_path(args)
    data = load_workbook(path)
    rows = data["sheets"][USER_SHEET]
    matches = find_user(rows, args.user_id, args.user_name)
    if not matches:
        raise ValueError(f"未找到用户 (user_id={args.user_id}, user_name={args.user_name})")
    if len(matches) > 1:
        names = [r.get("用户编号", "") for _, r in matches]
        raise ValueError(f"用户姓名 '{args.user_name}' 有重名 (匹配 {names}); 请传 --user-id")
    idx, old_row = matches[0]
    old_row = ordered_row(old_row, USER_COLUMNS)

    # 收集要改的字段 (除 user-id/user-name 这两个定位字段, 其他都可能是被改的).
    changes: dict[str, str] = {}
    for col in USER_COLUMNS:
        if col in ("用户编号",):
            # 用户编号不允许 update (避免主键变化带来的级联问题).
            continue
        val = getattr(args, col, None)
        if val is not None:
            changes[col] = str(val).strip()
    if not changes:
        raise ValueError("至少传一个要改的字段 (--午餐配送地址 / --联系电话 / ...)")

    # 用户姓名特殊: 改姓名是允许的, 但改后不能空, 不能 "未定".
    if "用户姓名" in changes:
        nv = changes["用户姓名"]
        if not nv or nv == "未定":
            raise ValueError("--用户姓名 改后不能空, 不能是 '未定'")

    new_row = dict(old_row)
    new_row.update(changes)
    new_row = ordered_row(new_row, USER_COLUMNS)

    # 变更后校验 (必填字段允许 '未定' 占位符, 但不允许从非空改成空).
    errors: list[str] = []
    for field in REQUIRED_USER_FIELDS:
        old_v = old_row.get(field, "")
        new_v = new_row.get(field, "")
        if old_v and not new_v:
            errors.append(f"必填字段 {field} 不能从有值改成空 (旧值: {old_v!r})")
    if errors:
        raise ValueError("; ".join(errors))

    rows[idx] = new_row
    save_workbook(path, data)

    status = assess_required_status(new_row)
    ready, missing, placeholder = ready_for_order(status)
    # 计算变更前后对比 (只列真改了的字段, 用 display_name 展示).
    field_changes: dict[str, dict[str, str]] = {}
    for raw_field, new_v in changes.items():
        old_v = old_row.get(raw_field, "")
        if old_v != new_v:
            field_changes[display_field_name(raw_field)] = {
                "原值": display_field_value(raw_field, old_v),
                "新值": display_field_value(raw_field, new_v),
            }
    user_name = new_row["用户姓名"]
    out: dict[str, Any] = {
        "操作": "已更新",
        "用户编号": new_row["用户编号"],
        "用户姓名": user_name,
        "状态": "ok",
        "变更字段": field_changes,
        KEY_STATUS: status,
        KEY_READY: ready,
        KEY_MISSING: missing,
        KEY_PLACEHOLDER: placeholder,
    }
    if not ready:
        blocking = missing + placeholder
        out["提示"] = f"{user_name} 的档案还差 {len(blocking)} 个必填项: {', '.join(blocking)}. 补全后才能录订单, 您方便告诉我吗?"
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def add_common(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--workspace", default=None,
                        help="工作区路径; 不传则用 ~/.client-meal-helper/state.json 里记住的")
    parser.add_argument("--workbook", default=WORKBOOK_FILE)


def add_user_args(parser: argparse.ArgumentParser) -> None:
    """为每个 USER_COLUMNS 字段加 --{field} dest=field. 不 required, 走 create-user/update-user 各自校验."""
    for column in USER_COLUMNS:
        parser.add_argument(f"--{column}", dest=column)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Manage the 用户档案 sheet (2.0)")
    add_common(parser)
    subparsers = parser.add_subparsers(dest="command", required=True)

    list_parser = subparsers.add_parser("list-users")
    list_parser.add_argument("--user-id")
    list_parser.add_argument("--user-name")
    list_parser.set_defaults(func=command_list_users)

    get_parser = subparsers.add_parser("get-user")
    get_parser.add_argument("--user-id")
    get_parser.add_argument("--user-name")
    get_parser.set_defaults(func=command_get_user)

    create_parser = subparsers.add_parser("create-user")
    add_user_args(create_parser)
    create_parser.set_defaults(func=command_create_user)

    update_parser = subparsers.add_parser("update-user")
    update_parser.add_argument("--user-id")
    update_parser.add_argument("--user-name")
    add_user_args(update_parser)
    update_parser.set_defaults(func=command_update_user)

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
