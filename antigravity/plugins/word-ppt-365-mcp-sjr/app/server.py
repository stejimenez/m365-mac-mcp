#!/usr/bin/env python3
"""
Dedicated Antigravity MCP App server for Sjr Word and PPT 365 MCP ("Word and PPT MCP Settings").
Appears in Antigravity's left sidebar and + side-pane menu ONLY while
Sjr Word and PPT 365 MCP (word-ppt-365-mcp-sjr) is enabled.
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

APP_URI = "ui://word-ppt-mcp-settings/app.html"
DEFAULT_HTML_PATH = APP_DIR / "app.html"

_OPEN_TOOL_META: dict[str, object] = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {"type": "aux_pane", "title": "Word and PPT MCP Settings"},
            {"type": "global", "title": "Word and PPT MCP Settings"},
        ]
    },
}

_APP_ONLY_META: dict[str, object] = {
    "ui": {"visibility": ["app"]},
}


def _load_app_html() -> str:
    override = os.environ.get("WORD_PPT_MCP_SETTINGS_HTML", "").strip()
    target = Path(override).expanduser() if override else DEFAULT_HTML_PATH
    if not target.is_file() or target.is_symlink():
        raise FileNotFoundError(f"Word and PPT MCP Settings HTML asset missing or symlinked: '{target}'.")
    return target.read_text(encoding="utf-8").replace("{{VERSION}}", settings_core.VERSION)


def _format_summary(state: dict[str, Any]) -> str:
    srv = state.get("server") or {}
    return (
        f"Word and PPT MCP Settings (v{state.get('version', settings_core.VERSION)}): "
        f"{srv.get('M365_MCP_MODE', 'frontier')} / {srv.get('M365_MCP_PROFILE', 'WORD,POWERPOINT')} "
        f"({srv.get('estimatedTools', 38)} tools), req={srv.get('timeoutSeconds', 60)}s, "
        f"osascript={srv.get('M365_MCP_APPLESCRIPT_TIMEOUT', '30')}s, "
        f"bg={srv.get('M365_MCP_BACKGROUND_MODE', 'no_focus')}. "
        "After saving changes, toggle Sjr Word and PPT 365 MCP Off -> On (or click Restart under MCP Servers) to apply."
    )


def build_server(
    *,
    home_dir: Path | None = None,
    config_path: Path | None = None,
    projects_dir: Path | None = None,
) -> MCPServer:
    mcp = MCPServer(
        name="word-ppt-mcp-settings",
        instructions=(
            "Antigravity UI settings panel for Sjr Word and PPT 365 MCP environment variables, corporate templates, and timeouts. "
            "Call open_word_ppt_mcp_settings only when the user explicitly asks to open the Word and PPT MCP Settings panel."
        ),
    )

    @mcp.resource(
        APP_URI,
        name="Word and PPT MCP Settings",
        description="Interactive pulldown UI for Sjr Word and PPT 365 MCP environment variables and timeouts.",
        mime_type="text/html;profile=mcp-app",
        meta={"ui": {"prefersBorder": False}},
    )
    def word_ppt_mcp_settings_html() -> str:
        return _load_app_html()

    @mcp.tool(
        name="open_word_ppt_mcp_settings",
        title="Word and PPT MCP Settings",
        description="Open the interactive Word and PPT MCP Settings panel with pulldown menus for Sjr Word and PPT 365 MCP.",
        annotations=ToolAnnotations(
            readOnlyHint=True,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=_OPEN_TOOL_META,
    )
    def open_word_ppt_mcp_settings() -> CallToolResult:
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
                content=[TextContent(type="text", text=f"Failed to read Word and PPT MCP Settings: {exc}")],
                structured_content={"ok": False, "error": str(exc)},
                is_error=True,
            )

    @mcp.tool(
        name="get_word_ppt_mcp_settings",
        title="Get Word and PPT MCP Settings",
        description="App-only tool to reload current Sjr Word and PPT 365 MCP settings from disk.",
        annotations=ToolAnnotations(
            readOnlyHint=True,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=_APP_ONLY_META,
    )
    def get_word_ppt_mcp_settings() -> CallToolResult:
        try:
            state = settings_core.read_settings(
                home_dir=home_dir, config_path=config_path, projects_dir=projects_dir
            )
            return CallToolResult(
                content=[TextContent(type="text", text="Reloaded Word and PPT MCP Settings.")],
                structured_content=state,
            )
        except Exception as exc:
            return CallToolResult(
                content=[TextContent(type="text", text=f"Failed to reload Word and PPT MCP Settings: {exc}")],
                structured_content={"ok": False, "error": str(exc)},
                is_error=True,
            )

    @mcp.tool(
        name="save_word_ppt_mcp_settings",
        title="Save Word and PPT MCP Settings",
        description="App-only tool to validate and atomically write (0600) word-ppt-365-mcp-sjr/mcp_config.json.",
        annotations=ToolAnnotations(
            readOnlyHint=False,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=_APP_ONLY_META,
    )
    def save_word_ppt_mcp_settings(settings: dict[str, Any]) -> CallToolResult:
        try:
            saved = settings_core.save_settings(
                settings,
                home_dir=home_dir,
                config_path=config_path,
                projects_dir=projects_dir,
            )
            msg = "Saved Sjr Word and PPT 365 MCP config (0600). Toggle the plugin Off -> On (or Restart in MCP Servers) to apply."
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
