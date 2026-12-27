"""
Antigravity-only single-plugin configuration reader, validator, smart-pulldown
discovery, and atomic 0600 writer for Sjr Excel 365 Mac MCP.

Strictly manages excel-365-mac-mcp-sjr/mcp_config.json only.
"""

from __future__ import annotations

from pathlib import Path
import sys
from typing import Any

_APP_DIR = Path(__file__).resolve().parent
_SHARED_DIR = _APP_DIR.parents[2] / "shared"
for _cand in (_APP_DIR, _SHARED_DIR):
    if _cand.is_dir() and str(_cand) not in sys.path:
        sys.path.insert(0, str(_cand))

import settings_core_base as _base  # noqa: E402
from settings_core_base import (  # noqa: E402, F401
    VERSION,
    PluginSettingsSpec,
    estimate_tool_count_for_spec,
    read_settings_for_spec,
    save_settings_for_spec,
)

for _k, _v in vars(_base).items():
    if not _k.startswith("__"):
        globals()[_k] = _v

PLUGIN_DIRNAME = "excel-365-mac-mcp-sjr"
PLUGIN_DISPLAY_NAME = "Sjr Excel 365 Mac MCP"
SERVER_KEY = "excel"
ALLOWED_PROFILES = (
    "EXCEL,COMPACT",
    "EXCEL",
    "REPORT_BUILDER",
    "COMPACT",
    "EXCEL,WORD",
    "EXCEL,WORD,CHARTS",
    "EXCEL,POWERPOINT",
    "EXCEL,POWERPOINT,CHARTS",
    "EXCEL,WORD,POWERPOINT",
    "FULL",
)

PLUGIN_SPEC = PluginSettingsSpec(
    plugin_dirname=PLUGIN_DIRNAME,
    plugin_display_name=PLUGIN_DISPLAY_NAME,
    server_key=SERVER_KEY,
    allowed_profiles=ALLOWED_PROFILES,
    default_profile="EXCEL,COMPACT",
    default_tool_estimate=30,
    default_timeout_seconds=90,
    default_log_level="INFO",
    conditional_excel_env=False,
)


def estimate_tool_count(profile: str, mode: str, enable_applescript: str) -> int:
    return estimate_tool_count_for_spec(PLUGIN_SPEC, profile, mode, enable_applescript)


def read_settings(
    *,
    home_dir: Path | None = None,
    config_path: Path | None = None,
    projects_dir: Path | None = None,
) -> dict[str, Any]:
    return read_settings_for_spec(
        PLUGIN_SPEC, home_dir=home_dir, config_path=config_path, projects_dir=projects_dir
    )


def save_settings(
    updates: dict[str, Any],
    *,
    home_dir: Path | None = None,
    config_path: Path | None = None,
    projects_dir: Path | None = None,
) -> dict[str, Any]:
    return save_settings_for_spec(
        PLUGIN_SPEC, updates, home_dir=home_dir, config_path=config_path, projects_dir=projects_dir
    )
