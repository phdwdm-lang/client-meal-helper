"""Unit tests for ready_for_status (9 cases: 3 user states × 3 slot evaluation modes).

Covers:
- 全齐用户 + global / 午餐 / 晚餐
- 单午餐用户 + global / 午餐 / 晚餐
- 单晚餐用户 + global / 午餐 / 晚餐

Purpose: 验证 2.1 slot-scoped 评估 — 老的 ready_for_order (global 8 必填) 跟新的
ready_for_status(slot) 行为差异. 单餐用户场景 (午餐 3 必填 ok, 晚餐 3 必填 = "未定")
在 global 评估下 ready=False, 在 per-slot 评估下午餐 ready=True.
"""

from __future__ import annotations

import pytest

from manage_user_archive import (
    assess_required_status,
    ready_for_order,
    ready_for_status,
)
from tests import (
    make_dinner_only_user_row,
    make_full_user_row,
    make_lunch_only_user_row,
)


def _check_full_user_lunch() -> None:
    """全齐用户 + 午餐: 4 必填都 ok, ready=True."""
    row = make_full_user_row()
    status = assess_required_status(row)
    ready, missing, placeholder = ready_for_status(status, slot="午餐")
    assert ready is True, f"expected ready=True, got missing={missing}, placeholder={placeholder}"
    assert missing == []
    assert placeholder == []


def _check_full_user_dinner() -> None:
    """全齐用户 + 晚餐: 4 必填都 ok, ready=True."""
    row = make_full_user_row()
    status = assess_required_status(row)
    ready, missing, placeholder = ready_for_status(status, slot="晚餐")
    assert ready is True, f"expected ready=True, got missing={missing}, placeholder={placeholder}"
    assert missing == []
    assert placeholder == []


def _check_full_user_global() -> None:
    """全齐用户 + global: 8 必填都 ok, ready=True."""
    row = make_full_user_row()
    status = assess_required_status(row)
    ready, missing, placeholder = ready_for_order(status)
    assert ready is True
    assert missing == []
    assert placeholder == []


def _check_lunch_only_user_lunch() -> None:
    """单午餐用户 + 午餐: 4 必填都 ok (虽然 global 不齐), ready=True (2.1 关键修复)."""
    row = make_lunch_only_user_row()
    status = assess_required_status(row)
    ready, missing, placeholder = ready_for_status(status, slot="午餐")
    assert ready is True, f"单午餐用户订午餐 必填齐, expected ready=True, got missing={missing}, placeholder={placeholder}"
    assert missing == []
    assert placeholder == []


def _check_lunch_only_user_dinner() -> None:
    """单午餐用户 + 晚餐: 晚餐 3 必填都是 placeholder, 必阻断, ready=False."""
    row = make_lunch_only_user_row()
    status = assess_required_status(row)
    ready, missing, placeholder = ready_for_status(status, slot="晚餐")
    assert ready is False
    # 缺哪些字段 = 3 个 placeholder 字段
    assert set(placeholder) == {"晚餐目标热量", "晚餐配送地址", "晚餐配送时间"}


def _check_lunch_only_user_global() -> None:
    """单午餐用户 + global: 8 必填不全 (晚餐 3 placeholder), ready=False (2.0 老行为)."""
    row = make_lunch_only_user_row()
    status = assess_required_status(row)
    ready, missing, placeholder = ready_for_order(status)
    assert ready is False
    assert set(placeholder) == {"晚餐目标热量", "晚餐配送地址", "晚餐配送时间"}


def _check_dinner_only_user_dinner() -> None:
    """单晚餐用户 + 晚餐: 4 必填都 ok, ready=True (2.1 关键修复 — 反向场景)."""
    row = make_dinner_only_user_row()
    status = assess_required_status(row)
    ready, missing, placeholder = ready_for_status(status, slot="晚餐")
    assert ready is True, f"单晚餐用户订晚餐 必填齐, expected ready=True, got missing={missing}, placeholder={placeholder}"
    assert missing == []
    assert placeholder == []


def _check_dinner_only_user_lunch() -> None:
    """单晚餐用户 + 午餐: 午餐 3 必填都是 placeholder, 必阻断, ready=False."""
    row = make_dinner_only_user_row()
    status = assess_required_status(row)
    ready, missing, placeholder = ready_for_status(status, slot="午餐")
    assert ready is False
    assert set(placeholder) == {"午餐目标热量", "午餐配送地址", "午餐配送时间"}


def _check_dinner_only_user_global() -> None:
    """单晚餐用户 + global: 8 必填不全 (午餐 3 placeholder), ready=False (2.0 老行为)."""
    row = make_dinner_only_user_row()
    status = assess_required_status(row)
    ready, missing, placeholder = ready_for_order(status)
    assert ready is False
    assert set(placeholder) == {"午餐目标热量", "午餐配送地址", "午餐配送时间"}


# Run all 9 cases
def test_01_full_user_lunch() -> None:
    _check_full_user_lunch()


def test_02_full_user_dinner() -> None:
    _check_full_user_dinner()


def test_03_full_user_global() -> None:
    _check_full_user_global()


def test_04_lunch_only_user_lunch() -> None:
    _check_lunch_only_user_lunch()


def test_05_lunch_only_user_dinner() -> None:
    _check_lunch_only_user_dinner()


def test_06_lunch_only_user_global() -> None:
    _check_lunch_only_user_global()


def test_07_dinner_only_user_dinner() -> None:
    _check_dinner_only_user_dinner()


def test_08_dinner_only_user_lunch() -> None:
    _check_dinner_only_user_lunch()


def test_09_dinner_only_user_global() -> None:
    _check_dinner_only_user_global()


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))  # type: ignore[name-defined] # noqa
