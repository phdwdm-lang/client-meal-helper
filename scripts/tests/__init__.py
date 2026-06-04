"""Shared test fixtures for client-meal-helper unit tests.

These are in-memory helpers; no real I/O is performed. Tests construct
rows dicts directly to exercise the pure functions (assess_required_status,
ready_for_status, etc.) without going through the full workbook round-trip.
"""

from __future__ import annotations

from typing import Any

# 8 customer-supplied must-fill fields (用户编号 is AI auto-assigned, not in this list).
_ALL_8_FIELDS = [
    "用户姓名",
    "午餐目标热量kcal",
    "晚餐目标热量kcal",
    "午餐配送地址",
    "晚餐配送地址",
    "午餐配送时间",
    "晚餐配送时间",
    "联系电话",
]


def make_full_user_row(**overrides: Any) -> dict[str, str]:
    """Return a row where all 8 customer-supplied must-fill fields are real values.

    用途: 测试 ready_for_status 的"全 ok" 路径.

    Example:
        make_full_user_row(午餐目标热量kcal="500", 联系电话="13800000001")
    """
    base = {
        "用户编号": "U001",
        "用户姓名": "张三",
        "性别": "",
        "年龄": "",
        "身高cm": "",
        "体重kg": "",
        "BMI": "",
        "体脂率%": "",
        "忌口": "",
        "每日可摄入热量kcal": "",
        "午餐目标热量kcal": "500",
        "晚餐目标热量kcal": "500",
        "午餐配送地址": "上海市浦东新区",
        "晚餐配送地址": "上海市浦东新区",
        "午餐配送时间": "11:30-12:00",
        "晚餐配送时间": "17:30-18:00",
        "联系电话": "13800000001",
        "备注": "",
    }
    base.update(overrides)
    return base


def make_lunch_only_user_row(**overrides: Any) -> dict[str, str]:
    """Return a row where 午餐 3 必填 ok, 晚餐 3 必填 = "未定" (placeholder).

    用途: 测试单午餐用户场景 (e.g. 小寒, 2.1 修复案例).
    """
    base = {
        "用户编号": "U001",
        "用户姓名": "单午餐用户",
        "午餐目标热量kcal": "390",
        "晚餐目标热量kcal": "未定",
        "午餐配送地址": "汇景新城11栋102",
        "晚餐配送地址": "未定",
        "午餐配送时间": "11:30-12:00",
        "晚餐配送时间": "未定",
        "联系电话": "18900000404",
    }
    base.update(overrides)
    return base


def make_dinner_only_user_row(**overrides: Any) -> dict[str, str]:
    """Return a row where 晚餐 3 必填 ok, 午餐 3 必填 = "未定" (placeholder).

    用途: 测试单晚餐用户场景.
    """
    base = {
        "用户编号": "U001",
        "用户姓名": "单晚餐用户",
        "午餐目标热量kcal": "未定",
        "晚餐目标热量kcal": "390",
        "午餐配送地址": "未定",
        "晚餐配送地址": "飞乐斯健身房",
        "午餐配送时间": "未定",
        "晚餐配送时间": "17:30-18:00",
        "联系电话": "18900000505",
    }
    base.update(overrides)
    return base


def make_empty_user_row(**overrides: Any) -> dict[str, str]:
    """Return a row where all 8 must-fill fields are empty (missing).

    用途: 测试"客户还没建档完整" 场景.

    Note: 实际上 create-user 不允许 用户姓名为空, 但我们测的是 assess_required_status
    的纯函数行为 — 它对所有 8 必填字段都按三态评估, 包括 用户姓名. 测试用空 row
    模拟 "档案里所有 8 必填都空" 状态.
    """
    base = {
        "用户编号": "U001",
        "用户姓名": "",  # 模拟缺姓名场景
        "午餐目标热量kcal": "",
        "晚餐目标热量kcal": "",
        "午餐配送地址": "",
        "晚餐配送地址": "",
        "午餐配送时间": "",
        "晚餐配送时间": "",
        "联系电话": "",
    }
    base.update(overrides)
    return base
