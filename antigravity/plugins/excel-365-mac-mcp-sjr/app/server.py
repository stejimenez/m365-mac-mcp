#!/usr/bin/env python3
"""
Dedicated Antigravity MCP App server for Sjr Excel 365 Mac MCP ("Excel MCP Settings").
Appears in Antigravity's left sidebar and + side-pane menu ONLY while
Sjr Excel 365 Mac MCP (excel-365-mac-mcp-sjr) is enabled.
"""

from __future__ import annotations

import os
from pathlib import Path
import sys
from typing import Any
import warnings

APP_DIR = Path(__file__).resolve().parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

from mcp.server.mcpserver import MCPServer
from mcp.types import CallToolResult, TextContent, ToolAnnotations

import settings_core

APP_URI = "ui://excel-mcp-settings/app.html"
DEFAULT_HTML_PATH = APP_DIR / "app.html"

_OPEN_TOOL_META: dict[str, object] = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {"type": "aux_pane", "title": "Excel MCP Settings"},
            {"type": "global", "title": "Excel MCP Settings"},
        ]
    },
}

_APP_ONLY_META: dict[str, object] = {
    "ui": {"visibility": ["app"]},
}


def _load_app_html() -> str:
    override = os.environ.get("EXCEL_MCP_SETTINGS_HTML", "").strip()
    target = Path(override).expanduser() if override else DEFAULT_HTML_PATH
    if not target.is_file() or target.is_symlink():
        raise FileNotFoundError(f"Excel MCP Settings HTML asset missing or symlinked: '{target}'.")
    return target.read_text(encoding="utf-8").replace("{{VERSION}}", settings_core.VERSION)


def _format_summary(state: dict[str, Any]) -> str:
    srv = state.get("server") or {}
    return (
        f"Excel MCP Settings (v{state.get('version', settings_core.VERSION)}): "
        f"{srv.get('M365_MCP_MODE', 'frontier')} / {srv.get('M365_MCP_PROFILE', 'EXCEL,COMPACT')} "
        f"({srv.get('estimatedTools', 32)} tools), req={srv.get('timeoutSeconds', 90)}s, "
        f"osascript={srv.get('M365_MCP_APPLESCRIPT_TIMEOUT', '30')}s, "
        f"bg={srv.get('M365_MCP_BACKGROUND_MODE', 'no_focus')}. "
        "After saving changes, toggle Sjr Excel 365 Mac MCP Off -> On (or click Restart under MCP Servers) to apply."
    )


def build_server(
    *,
    home_dir: Path | None = None,
    config_path: Path | None = None,
    projects_dir: Path | None = None,
) -> MCPServer:
    mcp = MCPServer(
        name="excel-mcp-settings",
        instructions=(
            "Antigravity UI settings panel for Sjr Excel 365 Mac MCP environment variables and timeouts. "
            "Call open_excel_mcp_settings only when the user explicitly asks to open the Excel MCP Settings panel."
        ),
    )

    @mcp.resource(
        APP_URI,
        name="Excel MCP Settings",
        description="Interactive pulldown UI for Sjr Excel 365 Mac MCP environment variables and timeouts.",
        mime_type="text/html;profile=mcp-app",
        meta={"ui": {"prefersBorder": False}},
    )
    def excel_mcp_settings_html() -> str:
        return _load_app_html()

    @mcp.tool(
        name="open_excel_mcp_settings",
        title="Excel MCP Settings",
        description="Open the interactive Excel MCP Settings panel with pulldown menus for Sjr Excel 365 Mac MCP.",
        annotations=ToolAnnotations(
            readOnlyHint=True,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=_OPEN_TOOL_META,
    )
    def open_excel_mcp_settings() -> CallToolResult:
        try:
            state = settings_core.read_settings(
                home_dir=home_dir, config_path=config_path, projects_dir=projects_dir
            )
            return CallToolResult(
                content=[TextContent(type="text", text=_format_summary(state))],
                structured_content=state,
            )
        except Exception as exc:
            return CallToolResult(
                content=[TextContent(type="text", text=f"Failed to read Excel MCP Settings: {exc}")],
                structured_content={"ok": False, "error": str(exc)},
                is_error=True,
            )

    @mcp.tool(
        name="get_excel_mcp_settings",
        title="Get Excel MCP Settings",
        description="App-only tool to reload current Sjr Excel 365 Mac MCP settings from disk.",
        annotations=ToolAnnotations(
            readOnlyHint=True,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=_APP_ONLY_META,
    )
    def get_excel_mcp_settings() -> CallToolResult:
        try:
            state = settings_core.read_settings(
                home_dir=home_dir, config_path=config_path, projects_dir=projects_dir
            )
            return CallToolResult(
                content=[TextContent(type="text", text="Reloaded Excel MCP Settings.")],
                structured_content=state,
            )
        except Exception as exc:
            return CallToolResult(
                content=[TextContent(type="text", text=f"Failed to reload Excel MCP Settings: {exc}")],
                structured_content={"ok": False, "error": str(exc)},
                is_error=True,
            )

    @mcp.tool(
        name="save_excel_mcp_settings",
        title="Save Excel MCP Settings",
        description="App-only tool to validate and atomically write (0600) excel-365-mac-mcp-sjr/mcp_config.json.",
        annotations=ToolAnnotations(
            readOnlyHint=False,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=_APP_ONLY_META,
    )
    def save_excel_mcp_settings(settings: dict[str, Any]) -> CallToolResult:
        try:
            saved = settings_core.save_settings(
                settings,
                home_dir=home_dir,
                config_path=config_path,
                projects_dir=projects_dir,
            )
            msg = "Saved Sjr Excel 365 Mac MCP config (0600). Toggle the plugin Off -> On (or Restart in MCP Servers) to apply."
            return CallToolResult(
                content=[TextContent(type="text", text=msg)],
                structured_content={**saved, "message": msg},
            )
        except Exception as exc:
            return CallToolResult(
                content=[TextContent(type="text", text=f"Validation failed: {exc}")],
                structured_content={"ok": False, "error": str(exc)},
                is_error=True,
            )

    @mcp.tool(
        name="discover_template_files",
        title="Discover Template Files",
        description="App-only tool to list Word, PowerPoint, and Excel template files in a local folder.",
        annotations=ToolAnnotations(
            readOnlyHint=True,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=_APP_ONLY_META,
    )
    def discover_template_files(templates_dir: str) -> CallToolResult:
        try:
            found = settings_core.discover_templates_in_dir(templates_dir)
            return CallToolResult(
                content=[TextContent(type="text", text="Scanned template folder.")],
                structured_content={"ok": True, "templatesDir": templates_dir, **found},
            )
        except Exception as exc:
            return CallToolResult(
                content=[TextContent(type="text", text=f"Template scan failed: {exc}")],
                structured_content={"ok": False, "error": str(exc)},
                is_error=True,
            )

    @mcp.tool(
        name="save_template_profiles",
        title="Save Template Profiles",
        description="App-only tool to validate and atomically write (0600) the shared m365_template_profiles.json file.",
        annotations=ToolAnnotations(
            readOnlyHint=False,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=_APP_ONLY_META,
    )
    def save_template_profiles(
        profiles: list[dict[str, Any]],
        profiles_file: str | None = None,
    ) -> CallToolResult:
        try:
            if profiles_file is None:
                current = settings_core.read_settings(
                    home_dir=home_dir, config_path=config_path, projects_dir=projects_dir
                )
                eff_file = str((current.get("server") or {}).get("M365_MCP_TEMPLATE_PROFILES_FILE") or "").strip()
            else:
                eff_file = str(profiles_file).strip()
            saved = settings_core.save_template_profiles(
                profiles,
                home_dir=home_dir,
                profiles_file=eff_file,
            )
            msg = (
                f"Saved {len(saved.get('profiles', []))} template profile(s) to {saved.get('filePath', '')} (0600)."
                if saved.get("created")
                else "No template profiles configured; shared profiles file was not created."
            )
            return CallToolResult(
                content=[TextContent(type="text", text=msg)],
                structured_content={**saved, "message": msg},
            )
        except Exception as exc:
            return CallToolResult(
                content=[TextContent(type="text", text=f"Profile validation failed: {exc}")],
                structured_content={"ok": False, "error": str(exc)},
                is_error=True,
            )

    return mcp


def main() -> None:
    warnings.filterwarnings("ignore")
    build_server().run(transport="stdio")


if __name__ == "__main__":
    main()
