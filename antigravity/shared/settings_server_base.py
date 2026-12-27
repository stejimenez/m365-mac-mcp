"""
Shared Antigravity MCP App server factory for Sjr Office 365 Settings panels.
Bundled into each installed plugin's app/ directory by antigravity/install.py.
"""

from __future__ import annotations

from dataclasses import dataclass
import hashlib
import json
import os
from pathlib import Path
from typing import Any
import warnings

from mcp.server.mcpserver import MCPServer
from mcp.types import CallToolResult, TextContent, ToolAnnotations


@dataclass(frozen=True)
class SettingsServerSpec:
    server_name: str
    app_uri: str
    title: str
    plugin_display_name: str
    plugin_dirname: str
    html_env_var: str
    default_html_path: Path
    open_tool_name: str
    get_tool_name: str
    save_tool_name: str
    default_profile: str
    default_tool_estimate: int
    default_timeout_seconds: int


_APP_ONLY_META: dict[str, object] = {
    "ui": {"visibility": ["app"]},
}


class _LockedSettingsMCPServer(MCPServer):
    """MCPServer subclass that freezes its tools/list digest at startup to prevent runtime drift."""

    def _compute_surface_digest(self) -> str:
        tools_map = getattr(getattr(self, "_tool_manager", None), "_tools", None) or {}
        payload = {
            "instructions": getattr(self, "instructions", None) or "",
            "tools": {
                n: {
                    "description": getattr(tools_map[n], "description", None) or "",
                    "parameters": getattr(tools_map[n], "parameters", None) or {},
                }
                for n in sorted(tools_map.keys())
            },
        }
        return hashlib.sha256(
            json.dumps(payload, sort_keys=True, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
        ).hexdigest()

    def freeze_tool_surface(self) -> str:
        digest = self._compute_surface_digest()
        self._locked_surface_digest = digest
        return digest

    async def list_tools(self) -> Any:
        expected = getattr(self, "_locked_surface_digest", None)
        if expected and self._compute_surface_digest() != expected:
            raise RuntimeError("Settings MCP tool surface drift detected after startup.")
        return await super().list_tools()


def load_app_html(spec: SettingsServerSpec, settings_core_mod: Any) -> str:
    override = os.environ.get(spec.html_env_var, "").strip()
    target = Path(override).expanduser() if override else spec.default_html_path
    if not target.is_file() or target.is_symlink():
        raise FileNotFoundError(f"{spec.title} HTML asset missing or symlinked: '{target}'.")
    return target.read_text(encoding="utf-8").replace("{{VERSION}}", settings_core_mod.VERSION)


def format_summary(spec: SettingsServerSpec, settings_core_mod: Any, state: dict[str, Any]) -> str:
    srv = state.get("server") or {}
    return (
        f"{spec.title} (v{state.get('version', settings_core_mod.VERSION)}): "
        f"{srv.get('M365_MCP_MODE', 'frontier')} / {srv.get('M365_MCP_PROFILE', spec.default_profile)} "
        f"({srv.get('estimatedTools', spec.default_tool_estimate)} tools), "
        f"req={srv.get('timeoutSeconds', spec.default_timeout_seconds)}s, "
        f"osascript={srv.get('M365_MCP_APPLESCRIPT_TIMEOUT', '30')}s, "
        f"bg={srv.get('M365_MCP_BACKGROUND_MODE', 'no_focus')}. "
        f"After saving changes, toggle {spec.plugin_display_name} Off -> On (or click Restart under MCP Servers) to apply."
    )


def build_settings_server(
    spec: SettingsServerSpec,
    settings_core_mod: Any,
    *,
    home_dir: Path | None = None,
    config_path: Path | None = None,
    projects_dir: Path | None = None,
) -> MCPServer:
    open_tool_meta: dict[str, object] = {
        "ui": {"resourceUri": spec.app_uri},
        "com.google.antigravity/ui": {
            "entrypoints": [
                {"type": "aux_pane", "title": spec.title},
                {"type": "global", "title": spec.title},
            ]
        },
    }

    mcp = _LockedSettingsMCPServer(
        name=spec.server_name,
        instructions=(
            f"Antigravity UI settings panel for {spec.plugin_display_name} environment variables and timeouts. "
            f"Call {spec.open_tool_name} only when the user explicitly asks to open the {spec.title} panel."
        ),
    )

    @mcp.resource(
        spec.app_uri,
        name=spec.title,
        description=f"Interactive pulldown UI for {spec.plugin_display_name} environment variables and timeouts.",
        mime_type="text/html;profile=mcp-app",
        meta={"ui": {"prefersBorder": False}},
    )
    def settings_html() -> str:
        return load_app_html(spec, settings_core_mod)

    @mcp.tool(
        name=spec.open_tool_name,
        title=spec.title,
        description=f"Open the interactive {spec.title} panel with pulldown menus for {spec.plugin_display_name}.",
        annotations=ToolAnnotations(
            readOnlyHint=True,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=open_tool_meta,
    )
    def open_settings() -> CallToolResult:
        try:
            state = settings_core_mod.read_settings(
                home_dir=home_dir, config_path=config_path, projects_dir=projects_dir
            )
            return CallToolResult(
                content=[TextContent(type="text", text=format_summary(spec, settings_core_mod, state))],
                structured_content=state,
            )
        except Exception as exc:
            return CallToolResult(
                content=[TextContent(type="text", text=f"Failed to read {spec.title}: {exc}")],
                structured_content={"ok": False, "error": str(exc)},
                is_error=True,
            )

    @mcp.tool(
        name=spec.get_tool_name,
        title=f"Get {spec.title}",
        description=f"App-only tool to reload current {spec.plugin_display_name} settings from disk.",
        annotations=ToolAnnotations(
            readOnlyHint=True,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=_APP_ONLY_META,
    )
    def get_settings() -> CallToolResult:
        try:
            state = settings_core_mod.read_settings(
                home_dir=home_dir, config_path=config_path, projects_dir=projects_dir
            )
            return CallToolResult(
                content=[TextContent(type="text", text=f"Reloaded {spec.title}.")],
                structured_content=state,
            )
        except Exception as exc:
            return CallToolResult(
                content=[TextContent(type="text", text=f"Failed to reload {spec.title}: {exc}")],
                structured_content={"ok": False, "error": str(exc)},
                is_error=True,
            )

    @mcp.tool(
        name=spec.save_tool_name,
        title=f"Save {spec.title}",
        description=f"App-only tool to validate and atomically write (0600) {spec.plugin_dirname}/mcp_config.json.",
        annotations=ToolAnnotations(
            readOnlyHint=False,
            destructiveHint=False,
            idempotentHint=True,
            openWorldHint=False,
        ),
        meta=_APP_ONLY_META,
    )
    def save_settings_tool(settings: dict[str, Any]) -> CallToolResult:
        try:
            saved = settings_core_mod.save_settings(
                settings,
                home_dir=home_dir,
                config_path=config_path,
                projects_dir=projects_dir,
            )
            msg = f"Saved {spec.plugin_display_name} config (0600). Toggle the plugin Off -> On (or Restart in MCP Servers) to apply."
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
            found = settings_core_mod.discover_templates_in_dir(templates_dir)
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
                current = settings_core_mod.read_settings(
                    home_dir=home_dir, config_path=config_path, projects_dir=projects_dir
                )
                eff_file = str((current.get("server") or {}).get("M365_MCP_TEMPLATE_PROFILES_FILE") or "").strip()
            else:
                eff_file = str(profiles_file).strip()
            saved = settings_core_mod.save_template_profiles(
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

    mcp.freeze_tool_surface()
    return mcp


def run_stdio_server(spec: SettingsServerSpec, settings_core_mod: Any) -> None:
    warnings.filterwarnings("ignore")
    build_settings_server(spec, settings_core_mod).run(transport="stdio")
