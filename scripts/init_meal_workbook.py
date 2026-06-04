#!/usr/bin/env python3
"""Initialize the WorkBuddy Excel workbook (2.0: 3 sheets).

第一次使用必须跑这个。Mavis 会在你第一次录入数据前问你："你希望把配餐文件存在哪里？"
你告诉它路径后，它会跑这条命令（带上 --workspace），然后把路径自动记到
~/.client-meal-helper/state.json。后续所有命令就不需要再带 --workspace 了。

2.0: 委托给 manage_meal_data 的 init 命令,创建包含 3 sheet 的工作簿:
  - 用户档案 (18 列; 9 必填 + 9 非必填)
  - 订单流水 (10 列; 一餐一行)
  - 每日标准餐 (12 列; 沿用 1.0)

用法:
  python scripts/init_meal_workbook.py --workspace ~/Documents/配餐文件/
  python scripts/init_meal_workbook.py --workspace ~/Documents/配餐文件/ --overwrite

参数:
  --workspace <路径>    必填（Mavis 会问客户拿到）
  --overwrite           工作簿已存在时强制覆盖
"""

from __future__ import annotations

import sys

from manage_meal_data import main as manage_main


def main(argv: list[str] | None = None) -> int:
    args = list(argv if argv is not None else sys.argv[1:])
    # manage_meal_data's argparse is: --workspace <ws> [--workbook <f>] init [--overwrite]
    # Pull --workspace / --workbook out of args, put them before the subcommand.
    workspace: str | None = None
    workbook: str | None = None
    rest: list[str] = []
    i = 0
    while i < len(args):
        tok = args[i]
        if tok == "--workspace" and i + 1 < len(args):
            workspace = args[i + 1]
            i += 2
            continue
        if tok == "--workbook" and i + 1 < len(args):
            workbook = args[i + 1]
            i += 2
            continue
        rest.append(tok)
        i += 1
    if "init" not in rest:
        rest.insert(0, "init")
    forwarded: list[str] = []
    if workspace is not None:
        forwarded.extend(["--workspace", workspace])
    if workbook is not None:
        forwarded.extend(["--workbook", workbook])
    forwarded.extend(rest)
    return manage_main(forwarded)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except SystemExit:
        raise
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
