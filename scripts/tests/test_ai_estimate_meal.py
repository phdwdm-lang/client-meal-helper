"""Unit tests for command_ai_estimate_meal delete-then-add behavior (2.2+).

验证: ai-estimate-meal 在追加新食物行前, 会先读 (日期, 餐次) 的旧行删掉,
跟 replace-standard-meal 一致. 防止重复 append 造成同一 (日期, 餐次) 出现
多份套餐.

Cases:
1. 干净工作区: 跑 ai-estimate-meal 后, 该 (日期, 餐次) 应该有 N 个新行
2. 已有 (日期, 餐次) 套餐: 跑 ai-estimate-meal 后, 旧行被删, 新行替换
3. 跟 replace-standard-meal 的行为对齐: 同样 (日期, 餐次) 多次操作后, 最终行数 = 最新操作的行数
"""

from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path
from typing import Any

import pytest


# 跟 command_ai_estimate_meal 协作需要的 import
import manage_meal_data
from manage_meal_data import command_ai_estimate_meal, command_replace_standard_meal, command_init
from manage_user_archive import WORKBOOK_FILE
import argparse


def _init_workspace(workspace: Path) -> Path:
    """在 workspace 里建一个空 3-sheet 主簿."""
    args = argparse.Namespace()
    args.workspace = str(workspace)
    args.workbook = WORKBOOK_FILE
    args.overwrite = True
    command_init(args)
    return workspace / WORKBOOK_FILE


def _write_foods_json(tmp_path: Path, foods: list[dict[str, Any]]) -> str:
    """把 foods 列表写到 tmp_path/foods.json, 返回路径."""
    path = tmp_path / "foods.json"
    path.write_text(json.dumps(foods, ensure_ascii=False), encoding="utf-8")
    return str(path)


def _make_args(workspace: Path, **fields: Any) -> argparse.Namespace:
    """构造 ai-estimate-meal 的 Namespace."""
    args = argparse.Namespace()
    args.workspace = str(workspace)
    args.workbook = WORKBOOK_FILE
    args.allow_unknown = False
    for col in ("日期", "餐次", "标准餐名称", "foods_json"):
        setattr(args, col, fields.get(col))
    return args


def _count_meal_rows(workspace: Path, date: str, slot: str) -> int:
    """读 MEAL_SHEET 算 (date, slot) 多少行."""
    from meal_workbook_excel import MEAL_SHEET, read_business_workbook
    wb_path = workspace / WORKBOOK_FILE
    data, _ = read_business_workbook(wb_path)
    rows = data["sheets"].get(MEAL_SHEET, [])
    return sum(1 for r in rows if r.get("日期") == date and r.get("餐次") == slot)


def test_01_ai_estimate_clean_workspace(tmp_path: Path) -> None:
    """Case 1: 干净工作区, 跑 ai-estimate-meal 后该 (日期, 餐次) 应该有 N 行."""
    _init_workspace(tmp_path)
    foods = [
        {"食物名称": "鸡胸肉", "食物类别": "蛋白质", "标准重量g": 150},
        {"食物名称": "糙米饭", "食物类别": "主食", "标准重量g": 100},
    ]
    foods_path = _write_foods_json(tmp_path, foods)
    args = _make_args(tmp_path,
                      日期="2026-05-27", 餐次="午餐", 标准餐名称="AI 估算",
                      foods_json=foods_path)
    rc = command_ai_estimate_meal(args)
    assert rc == 0
    assert _count_meal_rows(tmp_path, "2026-05-27", "午餐") == 2


def test_02_ai_estimate_replaces_existing(tmp_path: Path) -> None:
    """Case 2: 已有 5/27 午餐套餐 (3 食物), 跑 ai-estimate-meal 后应该替换为 2 食物."""
    _init_workspace(tmp_path)
    # 先用 replace-standard-meal 建一个 3 食物套餐
    foods_a = [
        {"食物名称": "鸡胸肉", "食物类别": "蛋白质", "标准重量g": 150,
         "每100g热量kcal": 165, "每100g蛋白质g": 31.0, "每100g脂肪g": 3.6, "每100g碳水化合物g": 0.0},
        {"食物名称": "糙米饭", "食物类别": "主食", "标准重量g": 100,
         "每100g热量kcal": 112, "每100g蛋白质g": 2.7, "每100g脂肪g": 0.9, "每100g碳水化合物g": 23.5},
        {"食物名称": "西兰花", "食物类别": "蔬菜", "标准重量g": 200,
         "每100g热量kcal": 34, "每100g蛋白质g": 2.8, "每100g脂肪g": 0.4, "每100g碳水化合物g": 6.6},
    ]
    foods_a_path = _write_foods_json(tmp_path, foods_a)
    args_a = argparse.Namespace()
    args_a.workspace = str(tmp_path)
    args_a.workbook = WORKBOOK_FILE
    args_a.日期 = "2026-05-27"
    args_a.餐次 = "午餐"
    args_a.标准餐名称 = "原套餐"
    args_a.标准餐热量kcal = 500
    args_a.foods_json = foods_a_path
    args_a.skip_validation = False
    command_replace_standard_meal(args_a)
    assert _count_meal_rows(tmp_path, "2026-05-27", "午餐") == 3

    # 现在跑 ai-estimate-meal 用 2 个食物
    foods_b = [
        {"食物名称": "鸡胸肉", "食物类别": "蛋白质", "标准重量g": 150},
        {"食物名称": "糙米饭", "食物类别": "主食", "标准重量g": 100},
    ]
    foods_b_path = _write_foods_json(tmp_path, foods_b)
    args_b = _make_args(tmp_path,
                        日期="2026-05-27", 餐次="午餐", 标准餐名称="AI 估算",
                        foods_json=foods_b_path)
    rc = command_ai_estimate_meal(args_b)
    assert rc == 0
    # 关键: 应该只剩 2 行 (旧 3 行被删, 新 2 行 append)
    assert _count_meal_rows(tmp_path, "2026-05-27", "午餐") == 2, \
        "ai-estimate-meal 应该先删旧 (日期, 餐次) 行, 再 append 新行"


def test_03_ai_estimate_matches_replace_behavior(tmp_path: Path) -> None:
    """Case 3: 跟 replace-standard-meal 行为对齐 — 同样 (日期, 餐次) 多次操作后, 行数 = 最新.

    食物从 AI_NUTRIENT_DEFAULTS 里挑 (5 个不同的已知食物), 避免 unknown 食物干扰.
    """
    _init_workspace(tmp_path)
    known_foods = [
        {"食物名称": "鸡胸肉", "食物类别": "蛋白质", "标准重量g": 150},
        {"食物名称": "糙米饭", "食物类别": "主食", "标准重量g": 100},
        {"食物名称": "西兰花", "食物类别": "蔬菜", "标准重量g": 200},
        {"食物名称": "鱼", "食物类别": "蛋白质", "标准重量g": 120},
        {"食物名称": "菠菜", "食物类别": "蔬菜", "标准重量g": 150},
    ]
    for n_foods in (3, 5, 2):
        foods = known_foods[:n_foods]
        foods_path = _write_foods_json(tmp_path, foods)
        args = _make_args(tmp_path,
                          日期="2026-05-27", 餐次="午餐", 标准餐名称=f"AI pass {n_foods}",
                          foods_json=foods_path)
        assert command_ai_estimate_meal(args) == 0, f"ai-estimate-meal pass {n_foods} failed"
        actual = _count_meal_rows(tmp_path, "2026-05-27", "午餐")
        assert actual == n_foods, \
            f"after pass {n_foods}, expected {n_foods} rows, got {actual}"


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))  # type: ignore[name-defined] # noqa
