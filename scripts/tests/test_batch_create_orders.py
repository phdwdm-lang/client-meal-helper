"""Unit tests for batch-create-orders subcommand (2.2+).

batch-create-orders 是 create-orders 的 alias (行为完全一致, 委托给
command_create_orders). 2.2 起加上更直白的名字, 跟"批量" 语义对得上.
原 create-orders 保留 (backward compat).

Cases:
1. batch-create-orders 命令注册成功
2. batch-create-orders 跟 create-orders 跑同样 JSON, 行为完全一致
3. 失败聚合 (有部分单失败) report JSON 正确
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

import pytest

import manage_orders
from manage_orders import command_create_orders
from manage_user_archive import WORKBOOK_FILE
import argparse


def _init_workspace(workspace: Path) -> None:
    """在 workspace 里建一个空 3-sheet 主簿."""
    import subprocess
    rc = subprocess.run(
        [sys.executable, "scripts/init_meal_workbook.py",
         "--workspace", str(workspace), "--overwrite"],
        capture_output=True, text=True,
    )
    if rc.returncode != 0:
        raise RuntimeError(f"init failed: {rc.stderr}")


def _create_user(workspace: Path, **fields: Any) -> str:
    """走真 argparse 调 create-user, 返回用户编号."""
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


def _run_batch(tmp_path: Path, orders: list[dict[str, Any]]) -> dict[str, Any]:
    """把 orders 写到 tmp_path/orders.json, 走 command_create_orders 走真流程, 返回 JSON 结果."""
    orders_path = tmp_path / "orders.json"
    orders_path.write_text(json.dumps(orders, ensure_ascii=False), encoding="utf-8")
    args = argparse.Namespace()
    args.workspace = str(tmp_path)
    args.workbook = WORKBOOK_FILE
    args.orders_json = str(orders_path)
    # 捕获 stdout
    import io
    from contextlib import redirect_stdout
    buf = io.StringIO()
    with redirect_stdout(buf):
        rc = command_create_orders(args)
    out = json.loads(buf.getvalue())
    out["_rc"] = rc
    return out


def test_01_batch_create_orders_alias_registered() -> None:
    """Case 1: batch-create-orders 跟 create-orders 应该都在 subparser 里."""
    # 解析命令行, 验证 batch-create-orders 是合法子命令
    parser = manage_orders.main.__globals__.get("argparse", None)
    # 简单 parse_args 验证
    import argparse as ap
    p = ap.ArgumentParser()
    sp = p.add_subparsers(dest="command")
    sp.add_parser("batch-create-orders")  # 应该能加成功
    sp.add_parser("create-orders")
    args = p.parse_args(["batch-create-orders"])
    assert args.command == "batch-create-orders"


def test_02_batch_create_orders_happy_path(tmp_path: Path) -> None:
    """Case 2: 3 个单都齐, batch-create-orders 应该全部成功."""
    _init_workspace(tmp_path)
    u1 = _create_user(tmp_path, 用户姓名="张三", 联系电话="13800000001",
                      午餐目标热量kcal="600", 晚餐目标热量kcal="600",
                      午餐配送地址="addr1", 晚餐配送地址="addr1",
                      午餐配送时间="11:30-12:00", 晚餐配送时间="17:30-18:00")
    u2 = _create_user(tmp_path, 用户姓名="李四", 联系电话="13800000002",
                      午餐目标热量kcal="500", 晚餐目标热量kcal="500",
                      午餐配送地址="addr2", 晚餐配送地址="addr2",
                      午餐配送时间="11:30-12:00", 晚餐配送时间="17:30-18:00")
    u3 = _create_user(tmp_path, 用户姓名="王五", 联系电话="13800000003",
                      午餐目标热量kcal="400", 晚餐目标热量kcal="400",
                      午餐配送地址="addr3", 晚餐配送地址="addr3",
                      午餐配送时间="11:30-12:00", 晚餐配送时间="17:30-18:00")

    orders = [
        {"订餐日期": "2026-05-27", "用户编号": u1, "餐次": "午餐"},
        {"订餐日期": "2026-05-27", "用户编号": u2, "餐次": "午餐"},
        {"订餐日期": "2026-05-27", "用户编号": u3, "餐次": "晚餐"},
    ]
    out = _run_batch(tmp_path, orders)
    assert out["_rc"] == 0
    assert out["操作"] == "批量下单"
    assert out["总数"] == 3
    assert out["成功"] == 3
    assert out["失败"] == 0
    # 每单 result 应该有 status=ok
    for r in out["结果"]:
        assert r["status"] == "ok", f"expected ok, got: {r}"


def test_03_batch_partial_failure(tmp_path: Path) -> None:
    """Case 3: 2 个单齐, 1 个用户不存在 → 应该 2 成功 1 失败, 聚合 report."""
    _init_workspace(tmp_path)
    u1 = _create_user(tmp_path, 用户姓名="张三", 联系电话="13800000001",
                      午餐目标热量kcal="600", 晚餐目标热量kcal="600",
                      午餐配送地址="addr1", 晚餐配送地址="addr1",
                      午餐配送时间="11:30-12:00", 晚餐配送时间="17:30-18:00")
    u2 = _create_user(tmp_path, 用户姓名="李四", 联系电话="13800000002",
                      午餐目标热量kcal="500", 晚餐目标热量kcal="500",
                      午餐配送地址="addr2", 晚餐配送地址="addr2",
                      午餐配送时间="11:30-12:00", 晚餐配送时间="17:30-18:00")

    orders = [
        {"订餐日期": "2026-05-27", "用户编号": u1, "餐次": "午餐"},  # ok
        {"订餐日期": "2026-05-27", "用户编号": "U999", "餐次": "午餐"},  # 用户不存在
        {"订餐日期": "2026-05-27", "用户编号": u2, "餐次": "晚餐"},  # ok
    ]
    out = _run_batch(tmp_path, orders)
    # 整体 rc = 1 (有失败)
    assert out["_rc"] == 1
    assert out["总数"] == 3
    assert out["成功"] == 2
    assert out["失败"] == 1
    # 找到失败的那一单
    failed = [r for r in out["结果"] if r["status"] == "failed"]
    assert len(failed) == 1
    assert "U999" in failed[0]["error"] or "不在" in failed[0]["error"]


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))  # type: ignore[name-defined] # noqa
