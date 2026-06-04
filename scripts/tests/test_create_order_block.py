"""Unit tests for create-order blocking logic (5 cases).

Covers:
- 档案齐: 通过
- 全空: 阻断
- 缺电话: 阻断 (即使 slot 3 必填齐)
- 单餐用户订不订那餐: 阻断 (2.1 per-slot)
- 单餐用户订订的那餐: 通过 (2.1 关键修复)

Implementation note: 这些测试直接调 _create_order_inner 走完整个流程 (避开 argparse),
中间用 tmp_path 落盘 xlsx (走真 save_workbook 路径, 不用 mock).

为了避免重复 init, 每个 case 用独立的 tmp_path workspace.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

import pytest

# 跟 _create_order_inner 协作需要的 import
from manage_orders import _create_order_inner  # type: ignore[attr-defined]
from manage_user_archive import (
    WORKBOOK_FILE,
    assess_required_status,
    ready_for_status,
)
import argparse


def _init_workspace(workspace: Path) -> Path:
    """在 workspace 里建一个空 3-sheet 主簿, 返回 workbook path.

    走真 init 路径: python scripts/init_meal_workbook.py --workspace <ws> --overwrite
    """
    import subprocess
    rc = subprocess.run(
        [sys.executable, "scripts/init_meal_workbook.py",
         "--workspace", str(workspace), "--overwrite"],
        capture_output=True, text=True,
    )
    if rc.returncode != 0:
        raise RuntimeError(f"init failed: {rc.stderr}")
    return workspace / WORKBOOK_FILE


def _make_args(workspace: Path, **fields: Any) -> argparse.Namespace:
    """构造一个跟 manage_orders.create-order 兼容的 Namespace."""
    args = argparse.Namespace()
    args.workspace = str(workspace)
    args.workbook = WORKBOOK_FILE
    args.订餐日期 = "2026-05-27"
    args.用户编号 = "U001"
    args.餐次 = "午餐"
    for k, v in fields.items():
        setattr(args, k, v)
    # 5 个可选覆盖字段默认 None
    for col in ("本餐目标热量kcal", "配送地址", "配送时间", "联系电话", "用户备注"):
        if not hasattr(args, col):
            setattr(args, col, None)
    return args


def _create_user(workspace: Path, **fields: Any) -> str:
    """在 workspace 里跑 create-user (走真 argparse), 返回用户编号."""
    import subprocess
    args_list = [sys.executable, "scripts/manage_user_archive.py",
                 "--workspace", str(workspace), "create-user"]
    for k, v in fields.items():
        args_list.extend([f"--{k}", str(v)])
    rc = subprocess.run(args_list, capture_output=True, text=True)
    if rc.returncode != 0:
        raise RuntimeError(f"create-user failed: {rc.stderr}")
    out = json.loads(rc.stdout)
    return out["用户编号"]


def test_01_full_archive_pass(tmp_path: Path) -> None:
    """Case 1: 档案全齐 (8 必填 ok) + create-order 午餐 → 通过."""
    _init_workspace(tmp_path)
    _create_user(tmp_path,
                 用户姓名="张三", 联系电话="13800000001",
                 午餐目标热量kcal="600", 晚餐目标热量kcal="600",
                 午餐配送地址="上海市浦东新区", 晚餐配送地址="上海市浦东新区",
                 午餐配送时间="11:30-12:00", 晚餐配送时间="17:30-18:00")
    args = _make_args(tmp_path, 餐次="午餐")
    # 不应抛错
    _create_order_inner(tmp_path / WORKBOOK_FILE, args)


def test_02_empty_archive_block(tmp_path: Path) -> None:
    """Case 2: 档案全空 (8 必填 全 missing) + create-order 任意餐次 → 阻断."""
    _init_workspace(tmp_path)
    _create_user(tmp_path, 用户姓名="李四")  # 其他必填全空
    args = _make_args(tmp_path, 餐次="午餐")
    with pytest.raises(ValueError) as exc_info:
        _create_order_inner(tmp_path / WORKBOOK_FILE, args)
    msg = str(exc_info.value)
    assert "档案不齐" in msg, f"expected 档案不齐, got: {msg}"
    # 阻断原因应该列了多个 missing 字段
    assert "午餐目标热量" in msg or "联系电话" in msg


def test_03_missing_phone_block(tmp_path: Path) -> None:
    """Case 3: 午餐 3 必填齐, 但 联系电话 missing → 阻断 (per-slot 4 必填)."""
    _init_workspace(tmp_path)
    _create_user(tmp_path,
                 用户姓名="王五",
                 午餐目标热量kcal="600", 晚餐目标热量kcal="600",
                 午餐配送地址="上海市浦东新区", 晚餐配送地址="上海市浦东新区",
                 午餐配送时间="11:30-12:00", 晚餐配送时间="17:30-18:00")
    # 联系电话故意不传 (空)
    args = _make_args(tmp_path, 餐次="午餐")
    with pytest.raises(ValueError) as exc_info:
        _create_order_inner(tmp_path / WORKBOOK_FILE, args)
    msg = str(exc_info.value)
    assert "档案不齐" in msg
    assert "联系电话" in msg, f"expected 联系电话 in blocking list, got: {msg}"


def test_04_lunch_only_user_dinner_block(tmp_path: Path) -> None:
    """Case 4: 单午餐用户 (晚餐 3 必填 = 未定) + create-order 晚餐 → 阻断.

    验证 2.1 关键行为: 单餐用户不订那餐, 仍被 per-slot 阻断.
    """
    _init_workspace(tmp_path)
    _create_user(tmp_path,
                 用户姓名="单午餐用户",
                 午餐目标热量kcal="390", 晚餐目标热量kcal="未定",
                 午餐配送地址="汇景新城", 晚餐配送地址="未定",
                 午餐配送时间="11:30-12:00", 晚餐配送时间="未定",
                 联系电话="18900000404")
    args = _make_args(tmp_path, 餐次="晚餐")
    with pytest.raises(ValueError) as exc_info:
        _create_order_inner(tmp_path / WORKBOOK_FILE, args)
    msg = str(exc_info.value)
    assert "晚餐" in msg and "档案不齐" in msg
    # 缺哪些字段
    for field in ("晚餐目标热量", "晚餐配送地址", "晚餐配送时间"):
        assert field in msg, f"expected {field} in blocking list, got: {msg}"


def test_05_lunch_only_user_lunch_pass(tmp_path: Path) -> None:
    """Case 5: 单午餐用户 (午餐 3 必填 ok, 晚餐 = 未定) + create-order 午餐 → 通过.

    验证 2.1 关键修复: 单餐用户订订的那餐, 不再被另一餐的 placeholder 卡.
    """
    _init_workspace(tmp_path)
    _create_user(tmp_path,
                 用户姓名="小寒",
                 午餐目标热量kcal="390", 晚餐目标热量kcal="未定",
                 午餐配送地址="汇景新城", 晚餐配送地址="未定",
                 午餐配送时间="11:30-12:00", 晚餐配送时间="未定",
                 联系电话="18900000404")
    args = _make_args(tmp_path, 餐次="午餐")
    # 不应抛错 — 2.1 修复后, per-slot 评估通过
    _create_order_inner(tmp_path / WORKBOOK_FILE, args)


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))  # type: ignore[name-defined] # noqa
