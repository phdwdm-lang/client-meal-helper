"""Persistent client-side state for the client-meal-helper skill.

Stores a single piece of information: the default workspace path the
customer chose on first run. Subsequent CLI invocations that omit
--workspace read it back from this file so the customer doesn't have
to remember or retype the path every time.
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path

STATE_DIR = Path.home() / ".client-meal-helper"
STATE_FILE = STATE_DIR / "state.json"
# Backward compat: the skill was previously named workbuddy-meal-scaler. If a
# customer upgrades, the new code looks at the new path first, then falls
# back to the legacy path and migrates the file into the new location.
LEGACY_STATE_DIR = Path.home() / ".workbuddy-meal-scaler"
LEGACY_STATE_FILE = LEGACY_STATE_DIR / "state.json"
DEFAULT_WORKSPACE = "配餐工作区"


def load_state() -> dict[str, str]:
    if not STATE_FILE.exists():
        if LEGACY_STATE_FILE.exists():
            try:
                legacy = json.loads(LEGACY_STATE_FILE.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError):
                return {}
            save_state(legacy)
            return legacy
        return {}
    try:
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}


def save_state(state: dict[str, str]) -> None:
    STATE_DIR.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def remember_workspace(path: Path) -> None:
    save_state({"workspace": str(Path(path).expanduser().resolve())})


def resolve_workspace(arg_value: str | None) -> Path:
    """Resolve which workspace to use for this invocation.

    Priority:
      1. --workspace on the command line
      2. Saved default in state.json
      3. DEFAULT_WORKSPACE (./配餐工作区)
    """
    if arg_value:
        return Path(arg_value).expanduser()
    state = load_state()
    if state.get("workspace"):
        return Path(state["workspace"]).expanduser()
    return Path(DEFAULT_WORKSPACE).expanduser()


def require_workspace(arg_value: str | None, *, command: str) -> Path:
    """Like resolve_workspace but errors out if no workspace is known.

    Use this in commands that genuinely cannot run without an existing
    workspace (most non-init commands).
    """
    if arg_value:
        return Path(arg_value).expanduser()
    state = load_state()
    if state.get("workspace"):
        return Path(state["workspace"]).expanduser()
    sys.stderr.write(
        f"ERROR: {command} 找不到工作簿目录。第一次使用请先运行：\n"
        f"  python scripts/init_meal_workbook.py --workspace <你想存放配餐文件的目录>\n"
        f"  Mavis（你的 AI 助理）会问你把文件存在哪里，你告诉它后它会把路径传进来。\n"
    )
    raise SystemExit(2)
