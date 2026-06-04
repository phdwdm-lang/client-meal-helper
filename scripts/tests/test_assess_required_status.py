"""Unit tests for assess_required_status (5 cases).

Covers: ok / placeholder / missing 三态, 单字段 / 多字段, 边界 (空白 / 数字)
"""

from __future__ import annotations

import pytest

from manage_user_archive import assess_required_status
from tests import (
    make_dinner_only_user_row,
    make_empty_user_row,
    make_full_user_row,
    make_lunch_only_user_row,
)


def test_all_ok_full_user_row() -> None:
    """Case 1: 8 必填全 ok (5/5 测试核心)."""
    row = make_full_user_row()
    status = assess_required_status(row)
    # 8 个必填字段都应该 ok
    must_fill_display = [
        "用户姓名", "午餐目标热量", "晚餐目标热量",
        "午餐配送地址", "晚餐配送地址",
        "午餐配送时间", "晚餐配送时间", "联系电话",
    ]
    for name in must_fill_display:
        assert name in status, f"missing key: {name}"
        assert status[name]["状态"] == "ok", f"{name} expected ok, got {status[name]}"
        assert status[name]["值"] not in ("未填", "未定"), f"{name} should be a real value"


def test_placeholder_lunch_only_user() -> None:
    """Case 2: 单午餐用户 (午餐 3 必填 ok, 晚餐 3 必填 = "未定")."""
    row = make_lunch_only_user_row()
    status = assess_required_status(row)
    # 午餐 3 必填 = ok
    assert status["午餐目标热量"]["状态"] == "ok"
    assert status["午餐配送地址"]["状态"] == "ok"
    assert status["午餐配送时间"]["状态"] == "ok"
    # 晚餐 3 必填 = placeholder
    for name in ("晚餐目标热量", "晚餐配送地址", "晚餐配送时间"):
        assert status[name]["状态"] == "placeholder", f"{name} expected placeholder, got {status[name]}"
        assert status[name]["值"] == "未定"
    # 联系电话 = ok
    assert status["联系电话"]["状态"] == "ok"


def test_placeholder_dinner_only_user() -> None:
    """Case 3: 单晚餐用户 (晚餐 3 必填 ok, 午餐 3 必填 = "未定")."""
    row = make_dinner_only_user_row()
    status = assess_required_status(row)
    assert status["晚餐目标热量"]["状态"] == "ok"
    assert status["晚餐配送地址"]["状态"] == "ok"
    assert status["晚餐配送时间"]["状态"] == "ok"
    for name in ("午餐目标热量", "午餐配送地址", "午餐配送时间"):
        assert status[name]["状态"] == "placeholder", f"{name} expected placeholder, got {status[name]}"


def test_missing_all_empty_user() -> None:
    """Case 4: 8 必填全空 (新建档, 客户还没补)."""
    row = make_empty_user_row()
    status = assess_required_status(row)
    must_fill_display = [
        "用户姓名", "午餐目标热量", "晚餐目标热量",
        "午餐配送地址", "晚餐配送地址",
        "午餐配送时间", "晚餐配送时间", "联系电话",
    ]
    for name in must_fill_display:
        assert status[name]["状态"] == "missing", f"{name} expected missing, got {status[name]}"
        assert status[name]["值"] == "未填"


def test_mixed_missing_and_placeholder() -> None:
    """Case 5: 混合 — 部分 missing 部分 placeholder, 验证三态互不干扰."""
    row = make_lunch_only_user_row(
        用户姓名="",  # missing (空)
        午餐目标热量kcal="",  # missing (空)
        晚餐配送时间="未定",  # placeholder
        联系电话="",  # missing
    )
    status = assess_required_status(row)
    # missing 字段
    for name in ("用户姓名", "午餐目标热量", "联系电话"):
        assert status[name]["状态"] == "missing", f"{name} expected missing, got {status[name]}"
    # 仍然 placeholder 的字段
    for name in ("晚餐目标热量", "晚餐配送地址"):
        assert status[name]["状态"] == "placeholder", f"{name} expected placeholder, got {status[name]}"
    # 改成 placeholder 的字段
    assert status["晚餐配送时间"]["状态"] == "placeholder"
    # 仍 ok 的字段
    assert status["午餐配送地址"]["状态"] == "ok"
    assert status["午餐配送时间"]["状态"] == "ok"


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))  # type: ignore[name-defined] # noqa
