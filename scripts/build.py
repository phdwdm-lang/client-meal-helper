#!/usr/bin/env python3
"""Build & validate a clean client-meal-helper vendor zip (2.2+).

目的: vendor 升级 (e.g. 2.1 → 2.2) 时, 客户要拿到一个干净的 zip —
只包含 client-meal-helper/ 目录及其子文件. 不能包含:
- 客户工作区文件 (e.g. 配餐工作表.xlsx, 汇总表/, 标签表/)
- 个人笔记 (e.g. *.bak, *.tmp, __pycache__/, .git/, .DS_Store)
- Python bytecode (e.g. *.pyc)
- 任何非 client-meal-helper/ 前缀的路径 (防止 vendor 包错位置)

子命令:
  check   校验现有 zip (不写新文件). 用于 vendor 升级前的预检.
  build   创建新 zip (写到 <output>) 并校验. 默认 output 是
          ../client-meal-helper-v{version}.zip (相对 vendor 源目录).

示例:
  # 升级 vendor 前预检现有 zip
  python scripts/build.py check --zip dist/client-meal-helper-v2.2.zip

  # 重新打 zip (输出到 dist/)
  python scripts/build.py build --output dist/client-meal-helper-v2.2.zip

  # 重新打 zip 用自定义源目录
  python scripts/build.py build --source . --output dist/my-pkg.zip

校验项 (任何一条失败 = zip 不干净, exit code = 1):
  1. zip 内每个 entry 的路径必须以 "<root>/" 开头 (默认 root = "client-meal-helper")
  2. 不能包含 .pyc / __pycache__ / .DS_Store / .git 等系统/构建产物
  3. 不能包含绝对路径 (e.g. /etc/passwd, C:\\Windows\\...)
  4. 根目录名必须跟 --root 期望值一致
  5. 必须包含 SKILL.md (防止打空包)
  6. 总大小不能超过 --max-size MB (默认 50 MB, 防止打错包)
"""

from __future__ import annotations

import argparse
import re
import sys
import zipfile
from pathlib import Path

# 2.2 版本号 — vendor 升级时改这里 (跟 CHANGELOG.md 同步)
DEFAULT_VERSION = "2.2"

# 拒绝进入 zip 的"脏"文件后缀 / 目录片段
DIRTY_SUFFIXES = (".pyc", ".pyo", ".bak", ".tmp", ".swp", ".swo", ".orig")
DIRTY_DIR_PARTS = ("__pycache__", ".git", ".idea", ".vscode", ".DS_Store",
                   "node_modules", ".pytest_cache", ".mypy_cache", ".venv", "venv", "build", "dist")


def find_vendor_root(start: Path) -> Path:
    """从 start 向上找, 找到含 SKILL.md 的目录作为 vendor root.

    默认行为: scripts/build.py 跑时, vendor root = scripts 的父目录.
    """
    cur = start.resolve()
    for _ in range(6):  # 最多向上 6 层, 防止无限循环
        if (cur / "SKILL.md").is_file():
            return cur
        if cur.parent == cur:
            break
        cur = cur.parent
    raise FileNotFoundError(f"找不到 vendor root (含 SKILL.md 的目录). 起点: {start}")


def is_dirty_entry(name: str) -> str | None:
    """检查 zip entry 是不是"脏"文件. 返回 None = 干净, 否则返回 reason 字符串."""
    # 1) 绝对路径 (POSIX 风格)
    if name.startswith("/"):
        return f"绝对路径 (POSIX): {name!r}"
    # 2) Windows 绝对路径 (e.g. C:\\Windows\\... 或 \\\\server\\share)
    if re.match(r"^[A-Za-z]:[\\/]", name) or name.startswith("\\\\"):
        return f"绝对路径 (Windows): {name!r}"
    # 3) 系统/构建产物
    parts = name.split("/")
    for part in parts:
        if part in DIRTY_DIR_PARTS:
            return f"系统/构建产物目录: {part!r} in {name!r}"
        for suf in DIRTY_SUFFIXES:
            if part.endswith(suf):
                return f"脏后缀文件: {part!r} in {name!r}"
    return None


def validate_zip(zip_path: Path, *, expected_root: str, max_size_mb: float) -> list[str]:
    """校验 zip 文件, 返回错误列表 (空 = 通过).

    expected_root: 期望的根目录名前缀, e.g. "client-meal-helper"
    """
    errors: list[str] = []
    if not zip_path.exists():
        return [f"zip 文件不存在: {zip_path}"]
    size_mb = zip_path.stat().st_size / (1024 * 1024)
    if size_mb > max_size_mb:
        errors.append(f"zip 太大: {size_mb:.1f} MB > max {max_size_mb} MB")
    has_skill_md = False
    try:
        with zipfile.ZipFile(zip_path) as zf:
            names = zf.namelist()
            if not names:
                errors.append("zip 是空的")
            for name in names:
                # 1) 根目录名必须以 expected_root 开头
                if not (name == expected_root or name.startswith(expected_root + "/")):
                    errors.append(f"非 {expected_root!r} 根前缀: {name!r}")
                # 2) 不能是"脏"文件
                dirty = is_dirty_entry(name)
                if dirty:
                    errors.append(f"脏条目 ({dirty})")
                if name == f"{expected_root}/SKILL.md" or name == "SKILL.md":
                    has_skill_md = True
    except zipfile.BadZipFile as exc:
        return [f"zip 文件损坏: {exc}"]
    if not has_skill_md:
        errors.append(f"zip 内没找到 {expected_root}/SKILL.md (或裸 SKILL.md) — 包不完整?")
    return errors


def build_zip(source: Path, output: Path, *, expected_root: str, max_size_mb: float) -> list[str]:
    """从 source 创建 zip, 写到 output. 返回错误列表 (空 = 成功).

    注: 跳过脏文件 (.git, __pycache__, *.pyc 等) 是预期行为 — 不算 build 失败.
    只有真错 (source 不存在, 没有 SKILL.md, 没文件可打, 校验失败) 才返回 errors.
    """
    errors: list[str] = []
    if not source.exists():
        return [f"source 目录不存在: {source}"]
    if not (source / "SKILL.md").is_file():
        return [f"source 目录没有 SKILL.md: {source}"]
    output.parent.mkdir(parents=True, exist_ok=True)

    # 收集要打的文件 (排除脏的)
    files_to_add: list[tuple[Path, str]] = []
    skipped: list[tuple[str, str]] = []  # (arcname, reason) — 仅供 stdout 提示
    for path in sorted(source.rglob("*")):
        if not path.is_file():
            continue
        rel = path.relative_to(source)
        rel_str = rel.as_posix()
        # 用 expected_root 做根目录前缀
        arcname = f"{expected_root}/{rel_str}"
        dirty = is_dirty_entry(arcname)
        if dirty:
            skipped.append((arcname, dirty))
            continue
        files_to_add.append((path, arcname))

    if not files_to_add:
        return ["source 目录里没有任何干净文件可打 (全被 .git/__pycache__/ 等脏文件占了)"]

    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zf:
        for src, arc in files_to_add:
            zf.write(src, arc)

    # 校验刚打的 zip (双保险)
    check_errors = validate_zip(output, expected_root=expected_root, max_size_mb=max_size_mb)
    if check_errors:
        errors.extend(check_errors)

    # 跳过的脏文件 → stdout 提示 (不算 error)
    if skipped:
        print(f"  (跳过 {len(skipped)} 个脏文件 — .git/__pycache__/*.pyc 等)", file=sys.stderr)
    return errors


def cmd_check(args: argparse.Namespace) -> int:
    errors = validate_zip(
        Path(args.zip),
        expected_root=args.root,
        max_size_mb=args.max_size,
    )
    if errors:
        print(f"❌ ZIP 不干净 ({len(errors)} 个问题):", file=sys.stderr)
        for e in errors:
            print(f"  - {e}", file=sys.stderr)
        return 1
    size_mb = Path(args.zip).stat().st_size / (1024 * 1024)
    print(f"✅ ZIP 干净: {args.zip} ({size_mb:.2f} MB, root={args.root!r})")
    return 0


def cmd_build(args: argparse.Namespace) -> int:
    source = Path(args.source).expanduser().resolve()
    output = Path(args.output).expanduser().resolve()
    errors = build_zip(
        source, output,
        expected_root=args.root,
        max_size_mb=args.max_size,
    )
    if errors:
        print(f"❌ BUILD 失败 ({len(errors)} 个问题):", file=sys.stderr)
        for e in errors:
            print(f"  - {e}", file=sys.stderr)
        # build 失败时清掉半成品 zip, 避免误导
        if output.exists():
            try:
                output.unlink()
            except OSError as exc:
                print(f"  - 警告: 清理 {output} 失败: {exc}", file=sys.stderr)
        return 1
    size_mb = output.stat().st_size / (1024 * 1024)
    print(f"✅ BUILD 成功: {output} ({size_mb:.2f} MB, root={args.root!r})")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build & validate a clean client-meal-helper vendor zip (2.2+)")
    subparsers = parser.add_subparsers(dest="command", required=True)

    # Default vendor root: scripts 的父目录 (跟 find_vendor_root 保持一致)
    default_root = find_vendor_root(Path(__file__).parent)
    default_source = str(default_root)
    default_output_v = f"client-meal-helper-v{DEFAULT_VERSION}.zip"

    check_parser = subparsers.add_parser("check", help="校验现有 zip 是否干净 (vendor 升级前的预检)")
    check_parser.add_argument("--zip", required=True, help="要校验的 zip 路径")
    check_parser.add_argument("--root", default="client-meal-helper", help="期望的根目录名前缀 (默认 'client-meal-helper')")
    check_parser.add_argument("--max-size", type=float, default=50.0, help="zip 最大 MB (默认 50)")
    check_parser.set_defaults(func=cmd_check)

    build_parser = subparsers.add_parser("build", help="创建新 zip 并校验")
    build_parser.add_argument("--source", default=default_source, help=f"vendor 源目录 (默认 {default_source})")
    build_parser.add_argument("--output", required=True, help=f"输出 zip 路径 (建议: dist/{default_output_v})")
    build_parser.add_argument("--root", default="client-meal-helper", help="期望的根目录名前缀 (默认 'client-meal-helper')")
    build_parser.add_argument("--max-size", type=float, default=50.0, help="zip 最大 MB (默认 50)")
    build_parser.set_defaults(func=cmd_build)

    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
