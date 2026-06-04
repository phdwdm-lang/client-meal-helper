"""Unit tests for WPS lock file detection in write_xlsx (2.2+).

模拟 WPS / Excel 打开 xlsx 时创建的 `~${filename}` 锁文件, 验证
write_xlsx 会 raise FriendlyError 提示用户先关 WPS, 而不是裸 PermissionError.
"""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

from meal_workbook_excel import FriendlyError, write_xlsx


def _create_dummy_workbook(tmp_path: Path) -> Path:
    """建一个空的 dummy xlsx, 返回 path."""
    path = tmp_path / "配餐工作表.xlsx"
    # 最小 sheet
    sheets = [("用户档案", [["用户编号", "用户姓名"], ["U001", "张三"]])]
    write_xlsx(path, sheets)
    return path


def test_wps_lock_raises_friendly_error(tmp_path: Path) -> None:
    """Case 1: 模拟 `~${name}` 锁文件存在, write_xlsx 应该 raise FriendlyError."""
    wb_path = _create_dummy_workbook(tmp_path)
    # 模拟 WPS 锁文件
    lock_path = tmp_path / "~$配餐工作表.xlsx"
    lock_path.write_text("dummy lock content", encoding="utf-8")

    # 写新文件应该 raise FriendlyError
    with pytest.raises(FriendlyError) as exc_info:
        write_xlsx(wb_path, [("用户档案", [["用户编号", "用户姓名"]])])
    msg = str(exc_info.value)
    assert "WPS 还在打开" in msg, f"expected WPS 还在打开 in msg, got: {msg}"
    assert "配餐工作表.xlsx" in msg, f"expected filename in msg, got: {msg}"
    # 友好提示应该提到锁文件路径
    assert "~$" in msg or "锁文件" in msg


def test_no_lock_no_error(tmp_path: Path) -> None:
    """Case 2: 没有锁文件时, write_xlsx 应该正常写."""
    wb_path = _create_dummy_workbook(tmp_path)
    # 不创建锁文件, 写新 sheet
    sheets = [("用户档案", [["用户编号", "用户姓名", "联系电话"], ["U001", "张三", "13800000001"]])]
    write_xlsx(wb_path, sheets)
    # 写完应该能重新读
    assert wb_path.exists()
    assert wb_path.stat().st_size > 0


def test_lock_friendlyerror_is_runtimeerror(tmp_path: Path) -> None:
    """Case 3: FriendlyError 应该是 RuntimeError 子类, 这样调用方可以 catch."""
    assert issubclass(FriendlyError, RuntimeError), \
        "FriendlyError should subclass RuntimeError so generic except RuntimeError works"


def test_friendlyerror_message_preserved(tmp_path: Path) -> None:
    """Case 4: 错误信息应该保留原 FriendlyError 字符串, 方便调试."""
    wb_path = _create_dummy_workbook(tmp_path)
    lock_path = tmp_path / "~$配餐工作表.xlsx"
    lock_path.write_text("dummy", encoding="utf-8")

    try:
        write_xlsx(wb_path, [("用户档案", [])])
        pytest.fail("expected FriendlyError")
    except FriendlyError as exc:
        # 错误信息要人类可读
        assert "WPS" in str(exc) or "WPS" in exc.args[0]
        assert "配餐工作表.xlsx" in str(exc)


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))  # type: ignore[name-defined] # noqa
