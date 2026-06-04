#!/usr/bin/env python3
"""Generate WorkBuddy meal prep summaries from local workbook state."""

from __future__ import annotations

import argparse
import math
import re
import sys
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from meal_workbook_excel import main_workbook_rows as excel_main_workbook_rows
from meal_workbook_excel import read_business_workbook, write_xlsx

WORKBOOK_FILE = "配餐工作表.xlsx"
VISUAL_WORKBOOK_FILE = "配餐工作表.xlsx"
ORDER_SHEET = "用户每日订餐数据"
MEAL_SHEET = "每日标准餐"
SUMMARY_SHEET = "配餐计划汇总表"
LABEL_SHEET = "配餐便签打印"
SUMMARY_WORKBOOK = "配餐计划汇总表.xlsx"

DEFAULT_WORKSPACE = "配餐工作区"
OUTPUT_DIR = "输出"

# 2.0: 订单流水 sheet (10 列). 必填校验在 create-order 自己做 (9 必填全 ok 才能录订单),
# 所以这里只列骨架 (10 列), 不当作生成时的阻塞校验 (do not raise on missing columns).
REQUIRED_ORDER = [
    "订单编号",
    "订餐日期",
    "用户编号",
    "用户姓名",
    "订餐餐次",
    "本餐目标热量kcal",
    "配送地址",
    "配送时间",
    "联系电话",
    "用户备注",
]

REQUIRED_MEAL = [
    "日期",
    "餐次",
    "标准餐名称",
    "标准餐热量kcal",
    "食物名称",
    "食物类别",
    "标准重量g",
    "每100g热量kcal",
    "每100g蛋白质g",
    "每100g脂肪g",
    "每100g碳水化合物g",
    "备注",
]

SUMMARY_BASE_COLUMNS = [
    "日期",
    "餐次",
    "标准餐名称",
    "标准餐热量kcal",
    "订餐人数",
    "用户编号",
    "用户姓名",
    "联系电话",
    "配送地址",
    "配送时间",
    "每日可摄入热量kcal",
    "本餐目标热量kcal",
    "本餐套餐热量kcal",
]

SUMMARY_TRAILING_COLUMNS = [
    "本餐总重量g",
    "蛋白质g",
    "脂肪g",
    "碳水化合物g",
    "用户备注",
]

MAIN_SUMMARY_EMPTY_COLUMNS = [
    *SUMMARY_BASE_COLUMNS,
    "食物一",
    "食物一份量g",
    "食物一热量kcal",
    *SUMMARY_TRAILING_COLUMNS,
]

MAIN_SUMMARY_TEMPLATE_ROWS = [
    ["配餐计划汇总表"],
    ["日期", "", "餐次", "", "标准餐名称", "", "标准餐热量kcal", "", "订餐人数", ""],
    [],
    ["一、配餐总量表"],
    ["食物名称", "食物类别", "标准重量g", "总重量g", "每100g热量kcal", "每100g蛋白质g", "每100g脂肪g", "每100g碳水化合物g", "备注"],
    ["", "", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", "", ""],
    [],
    ["二、用户饮食计划表"],
    [
        "用户编号",
        "用户姓名",
        "联系电话",
        "配送地址",
        "配送时间",
        "每日可摄入热量kcal",
        "本餐目标热量kcal",
        "本餐套餐热量kcal",
        "食物一",
        "食物一份量g",
        "食物一热量kcal",
        "本餐总重量g",
        "蛋白质g",
        "脂肪g",
        "碳水化合物g",
        "用户备注",
    ],
    ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
    ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
]

SAMPLE_ORDERS = [
    {
        "日期": "2026-05-26",
        "用户编号": "U001",
        "用户姓名": "用户A",
        "是否订餐": "是",
        "订餐餐次": "午餐",
        "每日可摄入热量kcal": "1600",
        "午餐目标热量kcal": "450",
        "晚餐目标热量kcal": "500",
        "性别": "男",
        "年龄": "36",
        "身高cm": "175",
        "体重kg": "78",
        "BMI": "25.5",
        "体脂率%": "24.0",
        "联系电话": "13800000001",
        "配送地址": "上海市浦东新区xx路xx号",
        "配送时间": "12:00-12:30",
        "用户备注": "主食按目标热量缩放",
    },
    {
        "日期": "2026-05-26",
        "用户编号": "U002",
        "用户姓名": "用户B",
        "是否订餐": "是",
        "订餐餐次": "午餐",
        "每日可摄入热量kcal": "1400",
        "午餐目标热量kcal": "420",
        "晚餐目标热量kcal": "460",
        "性别": "女",
        "年龄": "42",
        "身高cm": "162",
        "体重kg": "68",
        "BMI": "25.9",
        "体脂率%": "32.0",
        "联系电话": "13800000002",
        "配送地址": "上海市徐汇区xx路xx号",
        "配送时间": "12:30-13:00",
        "用户备注": "午餐需要配送",
    },
    {
        "日期": "2026-05-26",
        "用户编号": "U003",
        "用户姓名": "用户C",
        "是否订餐": "否",
        "订餐餐次": "",
        "每日可摄入热量kcal": "2000",
        "午餐目标热量kcal": "600",
        "晚餐目标热量kcal": "650",
        "性别": "男",
        "年龄": "29",
        "身高cm": "180",
        "体重kg": "72",
        "BMI": "22.2",
        "体脂率%": "18.0",
        "联系电话": "13800000003",
        "配送地址": "上海市静安区xx路xx号",
        "配送时间": "",
        "用户备注": "今日不订餐",
    },
]

SAMPLE_MEALS = [
    ["双椒炒鸡丁", "蛋白质", 150, 141, 23.0, 3.5, 5.0, "其中鸡肉约100g"],
    ["芹菜肉丝炒香菇", "混合菜", 100, 68, 5.0, 3.0, 5.0, ""],
    ["猪肉", "蛋白质", 50, 92, 7.0, 8.0, 2.0, "芹菜肉丝中的猪肉量"],
    ["玉米", "主食", 100, 112, 4.0, 1.2, 22.8, ""],
    ["紫薯", "主食", 80, 82, 1.6, 0.2, 19.0, ""],
    ["西兰花", "蔬菜", 100, 34, 2.8, 0.4, 6.6, ""],
]


@dataclass
class Food:
    name: str
    category: str
    standard_weight: float
    calories_per_100g: float
    protein_per_100g: float
    fat_per_100g: float
    carbs_per_100g: float
    note: str


@dataclass
class UserMeal:
    order: dict[str, str]
    target_calories: float
    scale: float
    foods: list[dict[str, float | str]]
    total_weight: int
    meal_calories: int
    protein: float
    fat: float
    carbs: float
    calorie_gap: int


def resolve_path(workspace: Path, path: str | Path) -> Path:
    parsed = Path(path).expanduser()
    return parsed if parsed.is_absolute() else workspace / parsed


def format_date(value: str) -> str:
    value = str(value).strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}$", value):
        return value
    if re.match(r"^\d{4}/\d{1,2}/\d{1,2}$", value):
        y, m, d = value.split("/")
        return f"{int(y):04d}-{int(m):02d}-{int(d):02d}"
    return value


def parse_float(value: Any, field: str, positive: bool = False) -> float:
    try:
        parsed = float(value)
    except (TypeError, ValueError):
        raise ValueError(f"{field} must be numeric, got {value!r}") from None
    if positive and parsed <= 0:
        raise ValueError(f"{field} must be positive, got {value!r}")
    return parsed


def parse_slots(value: str) -> set[str]:
    return {part.strip() for part in re.split(r"[|、，,/]", value or "") if part.strip()}


def round_5(value: float) -> int:
    return int(math.floor(value / 5 + 0.5) * 5)


def chinese_number(n: int) -> str:
    nums = "零一二三四五六七八九"
    if n <= 10:
        return "十" if n == 10 else nums[n]
    if n < 20:
        return "十" + nums[n - 10]
    tens, ones = divmod(n, 10)
    return nums[tens] + "十" + (nums[ones] if ones else "")


def normalize_rows(rows: list[dict[str, Any]], columns: list[str]) -> list[dict[str, str]]:
    # Don't use `or ""` — 0.0 is falsy and would clobber legitimate numeric
    # zero values. Only None / missing keys become empty.
    normalized: list[dict[str, str]] = []
    for row in rows:
        out: dict[str, str] = {}
        for column in columns:
            value = row.get(column)
            out[column] = "" if value is None else str(value).strip()
        normalized.append(out)
    return normalized


def require_columns(rows: list[dict[str, Any]], columns: list[str], sheet_name: str) -> None:
    for index, row in enumerate(rows, start=1):
        missing = [column for column in columns if column not in row]
        if missing:
            raise ValueError(f"{sheet_name} row {index} missing columns: {', '.join(missing)}")


def workbook_path(workspace: Path, workbook_arg: str) -> Path:
    return resolve_path(workspace, workbook_arg)


def load_workbook(path: Path) -> dict[str, Any]:
    if path.suffix.lower() == ".xlsx":
        workbook, warnings = read_business_workbook(path)
        workbook["meta"] = {**workbook.get("meta", {}), "读取警告": warnings}
        return workbook
    raise ValueError(f"Unsupported workbook file type: {path}. Use 配餐工作表.xlsx.")


def save_workbook(path: Path, payload: dict[str, Any]) -> None:
    if path.suffix.lower() == ".xlsx":
        write_xlsx(path, excel_main_workbook_rows(payload))
        return
    raise ValueError(f"Unsupported workbook file type: {path}. Use 配餐工作表.xlsx.")


def create_workbook(include_sample_data: bool = False) -> dict[str, Any]:
    meal_rows = []
    order_rows: list[dict[str, str]] = []
    if include_sample_data:
        order_rows = SAMPLE_ORDERS
        for name, category, weight, calories, protein, fat, carbs, note in SAMPLE_MEALS:
            meal_rows.append(
                {
                    "日期": "2026-05-26",
                    "餐次": "午餐",
                    "标准餐名称": "晴定制午餐",
                    "标准餐热量kcal": "536",
                    "食物名称": name,
                    "食物类别": category,
                    "标准重量g": str(weight),
                    "每100g热量kcal": str(calories),
                    "每100g蛋白质g": str(protein),
                    "每100g脂肪g": str(fat),
                    "每100g碳水化合物g": str(carbs),
                    "备注": note,
                }
            )
    return {
        "表格名称": "配餐工作表",
        "版本": 1,
        "更新时间": datetime.now().astimezone().isoformat(timespec="seconds"),
        "sheets": {
            ORDER_SHEET: order_rows,
            MEAL_SHEET: meal_rows,
        },
        "meta": {
            "说明": "主簿仅包含 订餐数据 + 标准餐 两个长期维护的 sheet。每日汇总表由 generate_summary.py 写入 汇总表/年-月/YYYY-MM-DD_汇总表.xlsx。",
            "初始化模式": "含样例数据" if include_sample_data else "空表结构",
        },
    }


def build_foods(rows: list[dict[str, str]], target_date: str, slot: str) -> tuple[str, float, list[Food]]:
    matched = [r for r in rows if format_date(r["日期"]) == target_date and r["餐次"] == slot]
    if not matched:
        raise ValueError(f"No standard meal data for {target_date} {slot}")
    names = {r["标准餐名称"] for r in matched}
    calories = {r["标准餐热量kcal"] for r in matched}
    if len(names) != 1:
        raise ValueError(f"{target_date} {slot} has multiple standard meal names: {', '.join(sorted(names))}")
    if len(calories) != 1:
        raise ValueError(f"{target_date} {slot} has multiple standard meal calorie values")
    standard_calories = parse_float(next(iter(calories)), "标准餐热量kcal", positive=True)
    foods: list[Food] = []
    for row in matched:
        if not row["食物名称"]:
            raise ValueError(f"{target_date} {slot} has a row without 食物名称")
        foods.append(
            Food(
                name=row["食物名称"],
                category=row["食物类别"],
                standard_weight=parse_float(row["标准重量g"], "标准重量g", positive=True),
                calories_per_100g=parse_float(row["每100g热量kcal"], "每100g热量kcal", positive=True),
                protein_per_100g=parse_float(row["每100g蛋白质g"], "每100g蛋白质g"),
                fat_per_100g=parse_float(row["每100g脂肪g"], "每100g脂肪g"),
                carbs_per_100g=parse_float(row["每100g碳水化合物g"], "每100g碳水化合物g"),
                note=row.get("备注", ""),
            )
        )
    return next(iter(names)), standard_calories, foods


def category_priority(category: str) -> int:
    text = category.strip()
    if any(word in text for word in ["主食", "碳水", "谷物", "薯", "米", "面"]):
        return 0
    if any(word in text for word in ["蛋白", "肉", "鱼", "蛋", "豆"]):
        return 1
    if any(word in text for word in ["蔬菜", "菜"]):
        return 2
    return 3


def calculate_totals(foods: list[Food], weights: list[int]) -> dict[str, float]:
    totals = defaultdict(float)
    for food, weight in zip(foods, weights):
        totals["weight"] += weight
        totals["calories"] += weight * food.calories_per_100g / 100
        totals["protein"] += weight * food.protein_per_100g / 100
        totals["fat"] += weight * food.fat_per_100g / 100
        totals["carbs"] += weight * food.carbs_per_100g / 100
    return totals


def adjust_weights(foods: list[Food], initial_weights: list[int], target_calories: float) -> tuple[list[int], int]:
    weights = initial_weights[:]
    priority = sorted(range(len(foods)), key=lambda i: (category_priority(foods[i].category), i))

    def gap(current: list[int]) -> float:
        return calculate_totals(foods, current)["calories"] - target_calories

    current_gap = gap(weights)
    attempts = 0
    while abs(current_gap) > 10 and attempts < 200:
        attempts += 1
        direction = -5 if current_gap > 0 else 5
        best_score: tuple[float, int, int] | None = None
        best_weights: list[int] | None = None
        for idx in priority:
            candidate = weights[:]
            candidate[idx] = max(5, candidate[idx] + direction)
            if candidate[idx] == weights[idx]:
                continue
            candidate_gap = gap(candidate)
            improvement = abs(current_gap) - abs(candidate_gap)
            if improvement <= 0:
                continue
            score = (abs(candidate_gap), category_priority(foods[idx].category), idx)
            if best_score is None or score < best_score:
                best_score = score
                best_weights = candidate
        if best_weights is None:
            break
        weights = best_weights
        current_gap = gap(weights)
    return weights, round(current_gap)


def build_user_meals(
    orders: list[dict[str, str]],
    foods: list[Food],
    target_date: str,
    slot: str,
) -> tuple[list[UserMeal], list[str]]:
    """2.0: 数据源 = 订单流水 (10 列). 每订单 1 个 UserMeal (1 餐 1 行).

    1.0 时代 (废弃): 按个人目标热量缩放每食物 weight (scale = target / detail)
    2.0 时代: 套餐的"份量g"用标准餐的"标准重量g", 所有用户 share, 不个人化.
             用户的"本餐目标热量"是参考值, 不影响份量g (Red Line #8: 不 surface
             缩放比例/热量差值/达标率给用户看).
    """
    warnings: list[str] = []
    selected = [
        row
        for row in orders
        if format_date(row["订餐日期"]) == target_date
        and row.get("订餐餐次") == slot
    ]
    user_meals: list[UserMeal] = []
    for row in selected:
        target_calories = parse_float(row["本餐目标热量kcal"], "本餐目标热量kcal", positive=True)
        if not row.get("联系电话"):
            warnings.append(f"{row['用户姓名']} missing 联系电话")
        if not row.get("配送地址"):
            warnings.append(f"{row['用户姓名']} missing 配送地址")
        if not row.get("配送时间"):
            warnings.append(f"{row['用户姓名']} missing 配送时间")
        if row.get("用户备注"):
            warnings.append(f"{row['用户姓名']} has 用户备注: {row['用户备注']}")

        # 2.0: 份量g 用标准餐的"标准重量g" (round 到 5g, 跟 1.0 一样) — 不用个人化缩放.
        final_weights = [round_5(food.standard_weight) for food in foods]
        totals = calculate_totals(foods, final_weights)
        actual_foods: list[dict[str, float | str]] = []
        for food, final_weight in zip(foods, final_weights):
            actual_foods.append(
                {
                    "食物名称": food.name,
                    "食物类别": food.category,
                    "最终分量g": final_weight,
                    "每100g热量kcal": food.calories_per_100g,
                    "每100g蛋白质g": food.protein_per_100g,
                    "每100g脂肪g": food.fat_per_100g,
                    "每100g碳水化合物g": food.carbs_per_100g,
                    "食物热量kcal": round(final_weight * food.calories_per_100g / 100),
                    "蛋白质g": round(final_weight * food.protein_per_100g / 100, 1),
                    "脂肪g": round(final_weight * food.fat_per_100g / 100, 1),
                    "碳水化合物g": round(final_weight * food.carbs_per_100g / 100, 1),
                }
            )
        user_meals.append(
            UserMeal(
                order=row,
                target_calories=target_calories,
                # 2.0 不算 scale (1.0 是为了个人化缩放, 2.0 用标准餐统一分量).
                # 保留字段 = 1.0 以兼容 dataclass 后续字段访问 (虽然没人用).
                scale=1.0,
                foods=actual_foods,
                total_weight=int(totals["weight"]),
                meal_calories=round(totals["calories"]),
                protein=round(totals["protein"], 1),
                fat=round(totals["fat"], 1),
                carbs=round(totals["carbs"], 1),
                calorie_gap=0,
            )
        )
    return user_meals, warnings


def detect_slots(orders: list[dict[str, str]], target_date: str) -> list[str]:
    """2.0: 订单流水每行 1 餐, 订餐餐次是单值. 直接收集有数据的餐次.

    1.0 时代: 检查 是否订餐=是 + 订餐餐次含目标餐次
    2.0 时代: 没有"是否订餐"列, 订餐餐次是单值 (午餐/晚餐), 直接 == 匹配
    """
    slots: set[str] = set()
    for row in orders:
        if format_date(row["订餐日期"]) == target_date and row.get("订餐餐次") in ("午餐", "晚餐"):
            slots.add(row["订餐餐次"])
    return [slot for slot in ["午餐", "晚餐"] if slot in slots]


def summary_columns(max_foods: int) -> list[str]:
    columns = SUMMARY_BASE_COLUMNS[:]
    for idx in range(1, max_foods + 1):
        n = chinese_number(idx)
        columns.extend([f"食物{n}", f"食物{n}份量g", f"食物{n}热量kcal"])
    columns.extend(SUMMARY_TRAILING_COLUMNS)
    return columns


def summary_rows(
    target_date: str,
    slot: str,
    meal_name: str,
    standard_calories: float,
    user_meals: list[UserMeal],
    max_foods: int,
) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for user_meal in user_meals:
        order = user_meal.order
        row: dict[str, Any] = {
            "日期": target_date,
            "餐次": slot,
            "标准餐名称": meal_name,
            "标准餐热量kcal": round(standard_calories),
            "订餐人数": len(user_meals),
            "用户编号": order["用户编号"],
            "用户姓名": order["用户姓名"],
            "联系电话": order.get("联系电话", ""),
            "配送地址": order.get("配送地址", ""),
            "配送时间": order.get("配送时间", ""),
            "每日可摄入热量kcal": order["每日可摄入热量kcal"],
            "本餐目标热量kcal": round(user_meal.target_calories),
            "本餐套餐热量kcal": user_meal.meal_calories,
            "本餐总重量g": user_meal.total_weight,
            "蛋白质g": user_meal.protein,
            "脂肪g": user_meal.fat,
            "碳水化合物g": user_meal.carbs,
            "用户备注": order.get("用户备注", ""),
        }
        for idx in range(1, max_foods + 1):
            n = chinese_number(idx)
            if idx <= len(user_meal.foods):
                actual = user_meal.foods[idx - 1]
                row[f"食物{n}"] = actual["食物名称"]
                row[f"食物{n}份量g"] = actual["最终分量g"]
                row[f"食物{n}热量kcal"] = actual["食物热量kcal"]
            else:
                row[f"食物{n}"] = ""
                row[f"食物{n}份量g"] = ""
                row[f"食物{n}热量kcal"] = ""
        rows.append(row)
    return rows


def summary_sheet_rows(
    target_date: str,
    slot: str,
    meal_name: str,
    standard_calories: float,
    foods: list[Food],
    user_meals: list[UserMeal],
) -> list[list[object]]:
    food_totals: dict[str, int] = defaultdict(int)
    for user_meal in user_meals:
        for actual in user_meal.foods:
            food_totals[str(actual["食物名称"])] += int(actual["最终分量g"])

    food_columns: list[str] = []
    for idx in range(1, len(foods) + 1):
        n = chinese_number(idx)
        food_columns.extend([f"食物{n}", f"食物{n}份量g", f"食物{n}热量kcal"])

    rows: list[list[object]] = [
        ["配餐计划汇总表"],
        ["日期", target_date, "餐次", slot, "标准餐名称", meal_name, "标准餐热量kcal", round(standard_calories), "订餐人数", len(user_meals)],
        [],
        ["一、配餐总量表"],
        ["食物名称", "食物类别", "标准重量g", "总重量g", "每100g热量kcal", "每100g蛋白质g", "每100g脂肪g", "每100g碳水化合物g", "备注"],
    ]
    for food in foods:
        rows.append(
            [
                food.name,
                food.category,
                round(food.standard_weight),
                food_totals[food.name],
                food.calories_per_100g,
                food.protein_per_100g,
                food.fat_per_100g,
                food.carbs_per_100g,
                food.note,
            ]
        )

    rows.extend([[], ["二、用户饮食计划表"]])
    rows.append(
        [
            "用户编号",
            "用户姓名",
            "联系电话",
            "配送地址",
            "配送时间",
            "每日可摄入热量kcal",
            "本餐目标热量kcal",
            "本餐套餐热量kcal",
            *food_columns,
            "本餐总重量g",
            "蛋白质g",
            "脂肪g",
            "碳水化合物g",
            "用户备注",
        ]
    )
    for user_meal in user_meals:
        food_values: list[object] = []
        for actual in user_meal.foods:
            food_values.extend([actual["食物名称"], actual["最终分量g"], actual["食物热量kcal"]])
        order = user_meal.order
        rows.append(
            [
                order["用户编号"],
                order["用户姓名"],
                order.get("联系电话", ""),
                order.get("配送地址", ""),
                order.get("配送时间", ""),
                order["每日可摄入热量kcal"],
                round(user_meal.target_calories),
                user_meal.meal_calories,
                *food_values,
                user_meal.total_weight,
                user_meal.protein,
                user_meal.fat,
                user_meal.carbs,
                order.get("用户备注", ""),
            ]
        )
    return rows


def label_rows(user_meals: list[UserMeal]) -> list[list[object]]:
    rows: list[list[object]] = [["用户姓名", "本餐卡路里量kcal", "蛋白质g", "脂肪g", "碳水化合物g", "套餐食物"]]
    for user_meal in user_meals:
        package = "；".join(f"{actual['食物名称']}{actual['最终分量g']}g" for actual in user_meal.foods)
        rows.append([user_meal.order["用户姓名"], user_meal.meal_calories, user_meal.protein, user_meal.fat, user_meal.carbs, package])
    return rows


def col_name(index: int) -> str:
    name = ""
    while index:
        index, rem = divmod(index - 1, 26)
        name = chr(65 + rem) + name
    return name


def escape_xml(value: object) -> str:
    text = "" if value is None else str(value)
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def main_workbook_rows(workbook: dict[str, Any]) -> list[tuple[str, list[list[object]]]]:
    return excel_main_workbook_rows(workbook)


def main_workbook_col_widths(sheet_name: str, max_cols: int) -> list[int]:
    widths_by_sheet = {
        ORDER_SHEET: [12, 10, 12, 10, 12, 18, 18, 18, 8, 8, 10, 10, 8, 10, 14, 32, 16, 28],
        MEAL_SHEET: [12, 10, 18, 16, 18, 12, 12, 16, 16, 14, 18, 30],
        SUMMARY_SHEET: [12, 10, 18, 16, 12, 10, 12, 14, 32, 16, 18, 18, 18, 16, 16, 16, 16, 16, 14, 12, 12, 16, 28],
    }
    widths = widths_by_sheet.get(sheet_name, [])
    return widths + [14] * max(max_cols - len(widths), 0)


def input_header_style(sheet_name: str, value: str) -> int:
    if sheet_name == ORDER_SHEET:
        if value in {"性别", "年龄", "身高cm", "体重kg", "BMI", "体脂率%"}:
            return 6
        if value in {"联系电话", "配送地址", "配送时间", "用户备注"}:
            return 5
        return 4
    if sheet_name == MEAL_SHEET:
        if value == "食物类别":
            return 6
        if value == "备注":
            return 5
        return 4
    if sheet_name == SUMMARY_SHEET:
        if value in {"用户备注", "备注"}:
            return 5
        return 4
    return 4


def cell_style(sheet_name: str, row_idx: int, row: list[object], col_idx: int) -> int:
    first = str(row[0]) if row else ""
    value = str(row[col_idx - 1]) if col_idx <= len(row) else ""
    if first == "配餐计划汇总表":
        return 1
    if first == "一、配餐总量表":
        return 2
    if first == "二、用户饮食计划表":
        return 3
    if sheet_name in {ORDER_SHEET, MEAL_SHEET} and row_idx == 1:
        return input_header_style(sheet_name, value)
    if value == "用户备注" or value == "备注":
        return 5
    # Match 配餐总量表 header row by first-cell content, NOT by hard row
    # index — a data row in 配餐工作表.xlsx that happens to sit at row 5
    # must not get picked up as a header.
    if first == "食物名称" or (row_idx > 1 and any(str(item).startswith("食物一") for item in row)):
        return 4
    if row_idx == 1:
        return 4
    return 0


def row_height(sheet_name: str, row: list[object], row_idx: int) -> int:
    first = str(row[0]) if row else ""
    if first == "配餐计划汇总表":
        return 38
    if sheet_name in {ORDER_SHEET, MEAL_SHEET} and row_idx == 1:
        return 42
    if first in {"一、配餐总量表", "二、用户饮食计划表"}:
        return 36
    if not any(str(item) for item in row):
        return 18
    if any(str(item).startswith("食物一") for item in row) or first in {"食物名称", "用户编号", "用户姓名"}:
        return 50
    return 42


def sheet_xml(sheet_name: str, rows: list[list[object]]) -> str:
    max_cols = max((len(r) for r in rows), default=1)
    widths = main_workbook_col_widths(sheet_name, max_cols)
    cols = "".join(
        f'<col min="{idx}" max="{idx}" width="{width}" customWidth="1"/>'
        for idx, width in enumerate(widths, 1)
    )
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        f'<dimension ref="A1:{col_name(max_cols)}{max(len(rows), 1)}"/>',
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>',
        f"<cols>{cols}</cols>",
        "<sheetData>",
    ]
    for row_idx, row in enumerate(rows, 1):
        cells = []
        for col_idx, value in enumerate(row, 1):
            ref = f"{col_name(col_idx)}{row_idx}"
            style = cell_style(sheet_name, row_idx, row, col_idx)
            style_attr = f' s="{style}"' if style else ""
            # Formula support: a value that is a string starting with `=` is
            # written as an Excel formula with a cached display value of `0`
            # (WPS/Excel will recompute on open).
            if isinstance(value, str) and value.startswith("="):
                formula_body = escape_xml(value[1:])
                cells.append(
                    f'<c r="{ref}"{style_attr}><f>{formula_body}</f><v>0</v></c>'
                )
            else:
                cells.append(f'<c r="{ref}"{style_attr} t="inlineStr"><is><t>{escape_xml(value)}</t></is></c>')
        parts.append(f'<row r="{row_idx}" ht="{row_height(sheet_name, row, row_idx)}" customHeight="1">{"".join(cells)}</row>')
    parts.append("</sheetData></worksheet>")
    return "".join(parts)


def write_xlsx(path: Path, sheets: list[tuple[str, list[list[object]]]]) -> None:
    content_types = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    for idx in range(1, len(sheets) + 1):
        content_types.append(f'<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    content_types.append("</Types>")

    workbook_sheets = "".join(f'<sheet name="{escape_xml(name)}" sheetId="{idx}" r:id="rId{idx}"/>' for idx, (name, _) in enumerate(sheets, 1))
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{workbook_sheets}</sheets></workbook>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook_rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for idx in range(1, len(sheets) + 1):
        workbook_rels.append(f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>')
    workbook_rels.append(f'<Relationship Id="rId{len(sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    workbook_rels.append("</Relationships>")
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="3">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="14"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font>'
        '</fonts>'
        '<fills count="8">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFB7DEE8"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFCE4D6"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFD9EAD3"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFE599"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF4CCCC"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFD9D9D9"/><bgColor indexed="64"/></patternFill></fill>'
        '</fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="7">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="2" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="2" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="2" fillId="6" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="2" fillId="7" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '</cellXfs>'
        "</styleSheet>"
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = path.with_name(f".{path.name}.tmp")
    with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "".join(content_types))
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", "".join(workbook_rels))
        zf.writestr("xl/styles.xml", styles)
        for idx, (sheet_name, rows) in enumerate(sheets, 1):
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", sheet_xml(sheet_name, rows))
    temp_path.replace(path)


def visual_workbook_path(workspace: Path, visual_workbook_arg: str) -> Path:
    return resolve_path(workspace, visual_workbook_arg)


def export_visual_workbook(workbook: dict[str, Any], path: Path) -> None:
    write_xlsx(path, excel_main_workbook_rows(workbook))


def init_templates(
    workspace: Path,
    workbook_arg: str,
    visual_workbook_arg: str,
    overwrite: bool = False,
    with_sample_data: bool = False,
    export_visual: bool = False,
) -> list[Path]:
    path = workbook_path(workspace, workbook_arg)
    if path.exists() and not overwrite:
        return [path]
    workbook = create_workbook(include_sample_data=with_sample_data)
    write_xlsx(path, excel_main_workbook_rows(workbook))
    created = [path]
    # 汇总表/ and 标签表/ subdirectories are created on first generate, not init.
    if export_visual and visual_workbook_path(workspace, visual_workbook_arg) != path:
        visual_path = visual_workbook_path(workspace, visual_workbook_arg)
        export_visual_workbook(workbook, visual_path)
        created.append(visual_path)
    # Persist this workspace so subsequent commands can omit --workspace.
    from workspace_state import remember_workspace
    remember_workspace(workspace)
    return created


def generate(args: argparse.Namespace) -> tuple[list[Path], list[str]]:
    """Backwards-compatible entry point. Delegates to the new per-day
    generate_summary.generate_summary and generate_labels.generate_labels so
    the legacy ``--date`` / ``--meal-slots`` CLI keeps working with the new
    汇总表/年-月/ and 标签表/年-月/ layout."""
    from generate_summary import generate_summary as _gs
    from generate_labels import generate_labels as _gl

    workspace = Path(args.workspace).expanduser()
    target_date = format_date(args.date)
    meal_slots = [s.strip() for s in (args.meal_slots or "").split(",") if s.strip()] or None
    dry_run = bool(getattr(args, "dry_run", False))

    generated: list[Path] = []
    all_warnings: list[str] = []

    summary_result = _gs(workspace=workspace, target_date=target_date, meal_slots=meal_slots, dry_run=dry_run)
    all_warnings.extend(summary_result.get("warnings", []))
    if not dry_run and summary_result.get("summary_path"):
        generated.append(Path(summary_result["summary_path"]))

    label_result = _gl(workspace=workspace, target_date=target_date, meal_slots=meal_slots, dry_run=dry_run)
    all_warnings.extend(label_result.get("warnings", []))
    if not dry_run:
        for slot_info in label_result.get("slots", []):
            if slot_info.get("path"):
                generated.append(Path(slot_info["path"]))

    return generated, all_warnings


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Generate WorkBuddy summaries from local 配餐工作表.xlsx and xlsx outputs.")
    parser.add_argument("--workspace", default=DEFAULT_WORKSPACE, help="Local workspace directory. Defaults to ./配餐工作区")
    parser.add_argument("--workbook", default=WORKBOOK_FILE, help="Path to 配餐工作表.xlsx. Relative paths resolve inside workspace.")
    parser.add_argument("--init-templates", action="store_true", help="Create an empty local 配餐工作表.xlsx template and exit.")
    parser.add_argument("--with-sample-data", action="store_true", help="When used with --init-templates, include sample rows in the workbook.")
    parser.add_argument(
        "--export-visual-workbook",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="When used with --init-templates, export the styled local xlsx workbook for human editing/review. Enabled by default.",
    )
    parser.add_argument("--visual-workbook", default=VISUAL_WORKBOOK_FILE, help="Path to the styled local xlsx workbook. Relative paths resolve inside workspace.")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite the workbook when used with --init-templates.")
    parser.add_argument("--date", default=date.today().isoformat(), help="Target date, e.g. 2026-05-26")
    parser.add_argument("--meal-slots", help="Comma-separated meal slots, e.g. 午餐,晚餐")
    parser.add_argument("--output-dir", default=OUTPUT_DIR, help="Output directory. Relative paths resolve inside workspace. (Legacy, now 汇总表/ and 标签表/.)")
    parser.add_argument("--dry-run", dest="dry_run", action="store_true",
                        help="Print structured diff to stdout; do not write any file.")
    args = parser.parse_args(argv)

    workspace = Path(args.workspace).expanduser()
    if args.init_templates:
        created = init_templates(workspace, args.workbook, args.visual_workbook, args.overwrite, args.with_sample_data, args.export_visual_workbook)
        print("Initialized workbook:")
        for path in created:
            print(f"- {path}")
        return 0

    generated, warnings = generate(args)
    print("Generated files:")
    for path in generated:
        print(f"- {path}")
    if warnings:
        print("Warnings:")
        for warning in warnings:
            print(f"- {warning}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
