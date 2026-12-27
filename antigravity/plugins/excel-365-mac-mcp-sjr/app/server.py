#!/usr/bin/env python3
"""
Dedicated Antigravity MCP App server for Sjr Excel 365 Mac MCP ("Excel MCP Settings").
"""

from __future__ import annotations

from pathlib import Path
import sys

APP_DIR = Path(__file__).resolve().parent
SHARED_DIR = APP_DIR.parents[2] / "shared"
for _cand in (APP_DIR, SHARED_DIR):
    if _cand.is_dir() and str(_cand) not in sys.path:
        sys.path.insert(0, str(_cand))

import settings_core  # noqa: E402
from settings_server_base import SettingsServerSpec, build_settings_server, run_stdio_server  # noqa: E402

APP_URI = "ui://excel-mcp-settings/app.html"
DEFAULT_HTML_PATH = APP_DIR / "app.html"

SERVER_SPEC = SettingsServerSpec(
    server_name="excel-mcp-settings",
    app_uri=APP_URI,
    title="Excel MCP Settings",
    plugin_display_name="Sjr Excel 365 Mac MCP",
    plugin_dirname="excel-365-mac-mcp-sjr",
    html_env_var="EXCEL_MCP_SETTINGS_HTML",
    default_html_path=DEFAULT_HTML_PATH,
    open_tool_name="open_excel_mcp_settings",
    get_tool_name="get_excel_mcp_settings",
    save_tool_name="save_excel_mcp_settings",
    default_profile="EXCEL,COMPACT",
    default_tool_estimate=32,
    default_timeout_seconds=90,
)


def build_server(
    *,
    home_dir: Path | None = None,
    config_path: Path | None = None,
    projects_dir: Path | None = None,
):
    return build_settings_server(
        SERVER_SPEC,
        settings_core,
        home_dir=home_dir,
        config_path=config_path,
        projects_dir=projects_dir,
    )


def main() -> None:
    run_stdio_server(SERVER_SPEC, settings_core)


if __name__ == "__main__":
    main()
