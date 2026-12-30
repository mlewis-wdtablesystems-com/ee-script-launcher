"""Locations for a normal Python run and for the frozen EE-Assistant executable."""

from __future__ import annotations

import os
import sys
from pathlib import Path


def frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def edition() -> str:
    return os.environ.get("EE_ASSISTANT_EDITION", "full").strip().lower() or "full"


def lite() -> bool:
    return os.environ.get("EE_ASSISTANT_LITE") == "1" or edition() == "lite"


def product_name() -> str:
    if lite():
        return "Electronics Engineering Assistant Lite"
    return "Electronics Engineering Assistant"


def install_dir() -> Path:
    """Folder the user launched: beside the exe, or scripts/launcher in dev."""
    if frozen():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def resource_dir() -> Path:
    """Templates and static files (PyInstaller unpack dir, or scripts/launcher)."""
    if frozen():
        return Path(getattr(sys, "_MEIPASS"))
    return Path(__file__).resolve().parent


def scripts_dir() -> Path:
    """PowerShell scripts.

    When frozen they sit beside the exe, not inside the unpack folder, so
    scripts that join ``$PSScriptRoot\\..\\wdts-altium-mcp`` still resolve.
    """
    if frozen():
        return install_dir() / "scripts"
    return Path(__file__).resolve().parent.parent


def wdts_mcp_dir() -> Path:
    override = os.environ.get("WDTS_ALTIUM_MCP_DIR", "").strip()
    if override:
        return Path(override)
    if frozen():
        return install_dir() / "wdts-altium-mcp"
    return scripts_dir().parent / "wdts-altium-mcp"


def arena_env_file() -> Path:
    return install_dir() / "arena.env"


def load_arena_env() -> None:
    """Load ARENA_* values from arena.env. Existing environment variables win."""
    path = arena_env_file()
    if not path.is_file():
        return
    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        key = key.strip()
        val = val.strip().strip('"').strip("'")
        if key and val and key not in os.environ:
            os.environ[key] = val
