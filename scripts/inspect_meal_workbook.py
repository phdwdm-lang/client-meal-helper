#!/usr/bin/env python3
"""Inspect the local WorkBuddy Excel workbook structure.

用法: python scripts/inspect_meal_workbook.py [--workspace <工作区路径>]

如果不传 --workspace，会先从 ~/.client-meal-helper/state.json 读上次记住的路径。
state.json 是 init_meal_workbook.py 第一次跑时自动写的。
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from meal_workbook_excel import dump_json, inspect_workbook
from workspace_state import resolve_workspace

WORKBOOK_FILE = "配餐工作表.xlsx"


def resolve_path(workspace: Path, path: str | Path) -> Path:
    parsed = Path(path).expanduser()
    return parsed if parsed.is_absolute() else workspace / parsed


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="查看配餐工作簿的结构（2 sheet + 行列数）")
    parser.add_argument("--workspace", default=None,
                        help="工作区路径（不传则用上次 init 时记住的）")
    parser.add_argument("--workbook", default=WORKBOOK_FILE)
    args = parser.parse_args(argv)

    workspace = resolve_workspace(args.workspace)
    report = inspect_workbook(resolve_path(workspace, args.workbook))
    print(dump_json(report))
    return 1 if report.get("errors") else 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
