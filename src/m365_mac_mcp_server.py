#!/usr/bin/env python3
"""
Microsoft 365 for Mac MCP (m365-mac-mcp) — Hardened for macOS 27.x & Office 16.x,
Bionic 1.2.1+10, and Antigravity MCP clients).

Supports both:
- File-level read-write workflows (python-docx, openpyxl, csv, python-pptx)
- Live application control via hardened AppleScript (Microsoft Word & Excel)
"""

import argparse
import copy
import functools
import hmac
import inspect
import json
import os
import re
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Union

# Ensure src/ is always importable regardless of launch working directory
SRC_DIR = str(Path(__file__).resolve().parent)
if SRC_DIR not in sys.path:
    sys.path.insert(0, SRC_DIR)

try:
    from __init__ import __version__ as _SERVER_VERSION
except ImportError:
    from src import __version__ as _SERVER_VERSION  # type: ignore

# Compatible with MCP Python SDK v2 (MCPServer) and v1 (FastMCP)
try:
    from mcp.server import MCPServer as _ServerClass
except ImportError:
    from mcp.server.fastmcp import FastMCP as _ServerClass  # type: ignore

try:
    from mcp.types import ToolAnnotations as _ToolAnnotations
except ImportError:
    _ToolAnnotations = None  # type: ignore[assignment,misc]

from controllers.excel_controller import ExcelController
from controllers.powerpoint_controller import PowerPointController
from controllers.word_controller import WordController
from integrations.applescript.base import FocusCollisionError
from integrations.applescript_bridge import AppleScriptBridge
from utils.config import Config, match_template_profile
from utils.handle_store import HandleLockMixin
from utils.logger import setup_logger
from utils.mcp_security import (
    append_chained_audit_record,
    audit_tool_surface,
    build_local_stdio_actor,
    check_client_allowed,
    compute_tool_manifest,
    diff_tool_manifests,
    get_current_actor,
    load_auth_tokens_registry,
    mint_hs256_jwt,
    parse_allowed_clients,
    redact_secrets,
    reset_current_actor,
    resolve_secret_value,
    set_current_actor,
    validate_skill_content,
    validate_tool_metadata,
    verify_hs256_jwt,
    verify_registry_token,
    verify_tool_manifest_file,
    write_tool_manifest,
)
from utils.validators import (
    get_background_mode,
    get_blocked_write_dirs,
    get_client_project_dir,
    get_default_output_dir,
    is_session_roots_checked,
    is_write_restricted_to_project_dir,
    mark_session_roots_checked,
    register_session_authoritative_roots,
    reset_current_session_id,
    sanitize_for_json,
    set_client_project_dir,
    set_current_session_id,
)

logger = setup_logger(__name__)
config = Config()

_VALID_PROFILE_APPS = {"excel", "word", "powerpoint"}
_AVAILABLE_PROFILES = [
    "full",
    "compact",
    "excel",
    "word",
    "powerpoint",
    "excel,word",
    "word,powerpoint",
    "word,charts",
    "powerpoint,charts",
    "word,powerpoint,charts",
    "excel,compact",
    "report_builder",
]

_REPORT_BUILDER_TOOLS = frozenset({
    # Excel Frontier read/audit (6)
    "check_office_status",
    "excel_frontier_map",
    "excel_frontier_read_sheets",
    "excel_frontier_search",
    "excel_frontier_trace",
    "excel_frontier_audit",
    # Word Report Builder (13)
    "create_document",
    "open_document",
    "read_document",
    "word_batch_edit",
    "configure_document_layout",
    "add_document_reference",
    "word_chart_create",
    "word_chart_update",
    "word_chart_list",
    "word_audit_layout",
    "save_document",
    "close_document",
    "word_live_update_fields",
})


def _parse_mcp_profile(raw: str):
    """Parse M365_MCP_PROFILE (or legacy OFFICE_MCP_PROFILE) into (label, allowed_apps_or_None, compact_only)."""
    cleaned = (raw or "full").strip().lower()
    if not cleaned or cleaned == "full":
        return "full", None, False
    if cleaned == "compact":
        return "compact", None, True
    if cleaned in ("report_builder", "report-builder", "reportbuilder"):
        return "report_builder", {"excel", "word"}, False

    tokens = [t.strip() for t in cleaned.replace(";", ",").split(",") if t.strip()]
    apps: set[str] = set()
    compact_only = False
    charts_enabled = False
    unknown: List[str] = []

    alias_map = {
        "xls": "excel",
        "xlsx": "excel",
        "doc": "word",
        "docx": "word",
        "ppt": "powerpoint",
        "pptx": "powerpoint",
        "chart": "charts",
        "graphs": "charts",
    }

    for tok in tokens:
        mapped = alias_map.get(tok, tok)
        if mapped in _VALID_PROFILE_APPS:
            apps.add(mapped)
        elif mapped == "compact":
            compact_only = True
        elif mapped == "charts":
            charts_enabled = True
        elif mapped == "full":
            return "full", None, False
        else:
            unknown.append(tok)

    if unknown or (not apps and not compact_only and not charts_enabled):
        logger.warning(
            f"Unknown M365_MCP_PROFILE='{raw}' (invalid tokens: {unknown}). "
            f"Falling back to 'full'. Valid values: {', '.join(_AVAILABLE_PROFILES)}."
        )
        return "full", None, False

    # Standalone 'charts' enables both Word and PowerPoint chart suites
    if charts_enabled and not apps:
        apps = {"word", "powerpoint"}
    # Keep COMPACT strictly lean (chart tools excluded from COMPACT)
    if compact_only:
        charts_enabled = False

    ordered = [a for a in ("excel", "word", "powerpoint") if a in apps]
    if charts_enabled:
        ordered.append("charts")
    if compact_only:
        ordered.append("compact")
    return ",".join(ordered), (apps if apps else None), compact_only


def _resolve_profile_env() -> str:
    raw = os.environ.get("M365_MCP_PROFILE")
    if raw is not None and raw.strip():
        return raw
    legacy = os.environ.get("OFFICE_MCP_PROFILE")
    if legacy is not None and legacy.strip():
        logger.warning(
            "OFFICE_MCP_PROFILE is deprecated; rename it to M365_MCP_PROFILE in your MCP config."
        )
        return legacy
    return "full"


_ACTIVE_PROFILE_LABEL, _PROFILE_APPS, _PROFILE_COMPACT = _parse_mcp_profile(
    _resolve_profile_env()
)
_PROFILE_REPORT_BUILDER = _ACTIVE_PROFILE_LABEL == "report_builder"
_PROFILE_CHARTS = (not _PROFILE_COMPACT) and (
    _ACTIVE_PROFILE_LABEL == "full"
    or _PROFILE_REPORT_BUILDER
    or "charts" in _ACTIVE_PROFILE_LABEL.split(",")
)
_RAW_MCP_MODE = os.environ.get("M365_MCP_MODE", "standard").strip().lower()
if not _RAW_MCP_MODE or _RAW_MCP_MODE in ("standard", "local", "default"):
    _ACTIVE_MODE = "standard"
elif _RAW_MCP_MODE == "frontier":
    _ACTIVE_MODE = "frontier"
else:
    raise ValueError(
        f"Invalid M365_MCP_MODE='{_RAW_MCP_MODE}'. Valid values: standard, frontier."
    )
_REGISTERED_TOOL_NAMES: List[str] = []

async def _sync_client_roots_from_context(ctx: Any) -> None:
    """Best-effort sync of MCP client workspace root (e.g. Bionic/VS Code/Cline Project Folder) via roots/list."""
    try:
        session = getattr(ctx, "session", None)
        if session is None:
            return
        mark_session_roots_checked()
        caps = getattr(session, "client_capabilities", None)
        if caps is None or getattr(caps, "roots", None) is None:
            return
        import asyncio
        import warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", DeprecationWarning)
            roots_result = await asyncio.wait_for(session.list_roots(), timeout=1.5)
        roots = getattr(roots_result, "roots", None) or []
        file_uris = [
            str(getattr(root, "uri", "") or "")
            for root in roots
            if str(getattr(root, "uri", "") or "").startswith("file://")
        ]
        if file_uris:
            register_session_authoritative_roots(file_uris)
    except Exception as exc:
        logger.debug(f"MCP roots/list sync skipped: {exc}")


class _M365MCPServer(_ServerClass):  # type: ignore[misc,valid-type]
    """MCPServer subclass so MCP SDK v2 binds our session-isolation & roots/list hook during __init__."""

    @staticmethod
    def _extract_session_key(ctx: Any) -> Optional[str]:
        """Return a stable per-connection session key across MCP SDK v1, v2 handshake, and v2 modern (2026-07-28+).

        In MCP SDK v2's modern ``2026-07-28`` loop (e.g. Antigravity), ``Connection.from_envelope`` is
        instantiated fresh per request while ``conn.outbound`` wraps the persistent per-connection
        ``JSONRPCDispatcher`` via ``NotifyOnlyOutbound(dispatcher)``. Keying on ``explicit session_id``
        or the unwrapped connection dispatcher keeps in-memory handles and ``working_dir`` persistent
        across tool calls on the same connection while isolating concurrent client connections.
        """
        session = getattr(ctx, "session", None)
        if session is None:
            return None
        conn = getattr(session, "_connection", None)
        if conn is not None:
            explicit_sid = getattr(conn, "session_id", None)
            if isinstance(explicit_sid, str) and explicit_sid.strip():
                return f"mcp_session_{explicit_sid.strip()}"
            outbound = getattr(conn, "outbound", None)
            if outbound is not None:
                inner_outbound = getattr(outbound, "_outbound", outbound)
                if type(inner_outbound).__name__ == "_NoChannelOutbound":
                    return "mcp_session_stateless"
                return f"mcp_session_{id(inner_outbound)}"
            return f"mcp_session_{id(conn)}"
        return f"mcp_session_{id(session)}"

    def _coerce_local_llm_arguments(
        self, tool_name: str, arguments: Optional[Dict[str, Any]]
    ) -> Dict[str, Any]:
        """Coerce common local-LLM (Qwen/Gemma/LM Studio/Bionic) JSON argument quirks safely before Pydantic validation.

        Handles:
        - JSON-encoded strings for array, object, or untyped container parameters (e.g. operations='[...]', sheet_order='["A","B"]', cells='{...}')
        - Single dict passed where a list of dicts is expected (e.g. operations={'sheet_order': [...]})
        - Single string passed where an array of strings is expected (e.g. sheet_names='Income Statement')
        - Stringified booleans ('true'/'false') and integers ('50') for boolean/integer schema fields
        """
        if not isinstance(arguments, dict) or not arguments:
            return arguments if isinstance(arguments, dict) else {}
        tool_mgr = getattr(self, "_tool_manager", None)
        tools_map = getattr(tool_mgr, "_tools", None)
        tool_obj = tools_map.get(tool_name) if isinstance(tools_map, dict) else None
        schema = getattr(tool_obj, "parameters", None) if tool_obj is not None else None
        props = schema.get("properties") if isinstance(schema, dict) else None
        if not isinstance(props, dict):
            return arguments

        coerced: Optional[Dict[str, Any]] = None
        for key, val in arguments.items():
            prop = props.get(key)
            if not isinstance(prop, dict) or val is None:
                continue
            ptype = prop.get("type")
            new_val = val

            if ptype == "array":
                items = prop.get("items") if isinstance(prop.get("items"), dict) else {}
                item_type = items.get("type")
                if isinstance(val, str):
                    s = val.strip()
                    if s.startswith("[") or s.startswith("{"):
                        try:
                            parsed = json.loads(s)
                            if isinstance(parsed, list):
                                new_val = parsed
                            elif isinstance(parsed, dict) and item_type == "object":
                                new_val = [parsed]
                        except (ValueError, TypeError):
                            pass
                    elif item_type == "string" and s:
                        new_val = [val]
                elif isinstance(val, dict) and item_type == "object":
                    new_val = [val]
            elif ptype == "object":
                if isinstance(val, str) and val.strip().startswith("{"):
                    try:
                        parsed = json.loads(val.strip())
                        if isinstance(parsed, dict):
                            new_val = parsed
                    except (ValueError, TypeError):
                        pass
            elif ptype is None:
                # Untyped Any container (for example, cells in excel_live_batch_write_cells)
                if isinstance(val, str):
                    s = val.strip()
                    if s.startswith("[") or s.startswith("{"):
                        try:
                            parsed = json.loads(s)
                            if isinstance(parsed, (list, dict)):
                                new_val = parsed
                        except (ValueError, TypeError):
                            pass
            elif ptype == "boolean" and isinstance(val, str):
                low = val.strip().lower()
                if low in ("true", "1", "yes"):
                    new_val = True
                elif low in ("false", "0", "no"):
                    new_val = False
            elif ptype == "integer" and isinstance(val, str):
                s = val.strip()
                if re.fullmatch(r"[+-]?\d+", s):
                    new_val = int(s)

            if new_val is not val:
                if coerced is None:
                    coerced = dict(arguments)
                coerced[key] = new_val

        return coerced if coerced is not None else arguments

    @staticmethod
    def _extract_client_info(ctx: Any) -> tuple[Optional[str], Optional[str]]:
        """Extract MCP clientInfo (name, version) from initialize handshake when available."""
        session = getattr(ctx, "session", None)
        if session is None:
            return None, None
        cparams = getattr(session, "client_params", None)
        if cparams is None:
            return None, None
        cinfo = getattr(cparams, "clientInfo", None) or getattr(cparams, "client_info", None)
        if cinfo is None:
            return None, None
        cname = getattr(cinfo, "name", None)
        cver = getattr(cinfo, "version", None)
        return (str(cname).strip() if cname else None), (str(cver).strip() if cver else None)

    def freeze_tool_manifest(
        self,
        *,
        server_version: str = "",
        profile: str = "",
        mode: str = "",
    ) -> Dict[str, Any]:
        """Validate all registered tools for poisoning and freeze canonical SHA-256 surface manifest."""
        tools_map = getattr(getattr(self, "_tool_manager", None), "_tools", None) or {}
        instructions = getattr(self, "instructions", None)
        audit = audit_tool_surface(tools_map, instructions=instructions)
        if not audit["clean"]:
            raise ValueError("Tool surface poisoning check failed: " + "; ".join(audit["findings"]))
        manifest = compute_tool_manifest(
            tools_map,
            instructions=instructions,
            server_name=getattr(self, "name", "m365-mac-mcp"),
            server_version=server_version,
            profile=profile,
            mode=mode,
        )
        self._locked_tool_manifest = manifest
        return manifest

    def get_locked_tool_manifest(self) -> Optional[Dict[str, Any]]:
        """Return the frozen startup tool manifest snapshot."""
        return getattr(self, "_locked_tool_manifest", None)

    def get_tool_surface_sha256(self) -> str:
        """Return the canonical SHA-256 digest of the registered tool surface."""
        locked = getattr(self, "_locked_tool_manifest", None)
        if isinstance(locked, dict) and isinstance(locked.get("surface_sha256"), str):
            return locked["surface_sha256"]
        tools_map = getattr(getattr(self, "_tool_manager", None), "_tools", None) or {}
        return compute_tool_manifest(tools_map, instructions=getattr(self, "instructions", None))["surface_sha256"]

    def verify_runtime_tool_surface(self) -> None:
        """Fail closed if any tool description, schema, annotation, or membership mutated after startup."""
        locked = getattr(self, "_locked_tool_manifest", None)
        if not isinstance(locked, dict):
            return
        tools_map = getattr(getattr(self, "_tool_manager", None), "_tools", None) or {}
        current = compute_tool_manifest(
            tools_map,
            instructions=getattr(self, "instructions", None),
            server_name=locked.get("server_name", "m365-mac-mcp"),
            server_version=locked.get("server_version", ""),
            profile=locked.get("profile", ""),
            mode=locked.get("mode", ""),
        )
        diff = diff_tool_manifests(locked, current)
        if not diff["matched"]:
            logger.error(
                "SECURITY ALERT: Runtime tool surface drift detected (rug-pull guard): "
                f"added={diff['added']} removed={diff['removed']} modified={diff['modified']} "
                f"instructions_changed={diff['instructions_changed']}"
            )
            raise RuntimeError(
                "MCP tool surface drift detected after startup (rug-pull guard blocked tools/list). "
                f"added={diff['added']}, removed={diff['removed']}, modified={diff['modified']}."
            )

    async def list_tools(self) -> Any:
        self.verify_runtime_tool_surface()
        return await super().list_tools()

    async def call_tool(
        self, name: str, arguments: Optional[Dict[str, Any]] = None, *args: Any, **kwargs: Any
    ) -> Any:
        self.verify_runtime_tool_surface()
        actor = get_current_actor()
        if isinstance(actor, dict) and actor.get("scope") == "read" and name not in _READ_ONLY_TOOLS:
            raise PermissionError(
                f"Tool '{name}' denied: caller '{actor.get('actor', 'unknown')}' has read-only scope."
            )
        raw_args = arguments or {}
        if name == "read_range":
            _validate_read_range_kwargs(raw_args)
        normalized_args = self._coerce_local_llm_arguments(name, raw_args)
        return await super().call_tool(name, normalized_args, *args, **kwargs)

    async def _handle_call_tool(self, ctx: Any, params: Any) -> Any:
        sess_key = self._extract_session_key(ctx)
        client_name, client_version = self._extract_client_info(ctx)
        allowed_clients = parse_allowed_clients(os.environ.get("M365_MCP_ALLOWED_CLIENTS"))
        check_client_allowed(client_name, allowed_clients)

        tok = set_current_session_id(sess_key) if sess_key is not None else None
        existing_actor = get_current_actor()
        if existing_actor is None:
            actor_ctx = build_local_stdio_actor(
                session_id=sess_key,
                client_name=client_name,
                client_version=client_version,
            )
            actor_tok = set_current_actor(actor_ctx)
        else:
            merged_actor = dict(existing_actor)
            if sess_key and "session_id" not in merged_actor:
                merged_actor["session_id"] = sess_key
            if client_name and "client_name" not in merged_actor:
                merged_actor["client_name"] = client_name
            if client_version and "client_version" not in merged_actor:
                merged_actor["client_version"] = client_version
            actor_tok = set_current_actor(merged_actor)
        try:
            tool_name = getattr(params, "name", "")
            tool_args = getattr(params, "arguments", None) or {}
            if (
                (tool_name == "check_office_status" and not tool_args.get("working_dir"))
                or (get_client_project_dir() is None and not is_session_roots_checked())
            ):
                await _sync_client_roots_from_context(ctx)
            return await super()._handle_call_tool(ctx, params)
        finally:
            reset_current_actor(actor_tok)
            if tok is not None:
                reset_current_session_id(tok)


mcp = _M365MCPServer(
    "m365-mac-mcp",
    instructions=(
        "m365-mac-mcp (Excel, Word, PowerPoint on macOS). "
        "Prefer batch file tools for edits/formatting and *_live_* tools for live Excel recalc."
    ),
)

applescript = AppleScriptBridge(default_timeout=config.get("applescript_timeout", 30.0))
word = WordController(max_documents=config.get("max_documents", 20), applescript=applescript)
excel = ExcelController(max_workbooks=config.get("max_workbooks", 20), applescript=applescript)
powerpoint = PowerPointController(max_presentations=config.get("max_presentations", 20), applescript=applescript)


_READ_RANGE_ACCEPTED_ARGS = frozenset({
    "workbook_id",
    "sheet_name",
    "cell_range",
    "range_ref",
    "range",
    "evaluate_formulas",
    "include_formulas",
    "max_rows",
    "max_cols",
    "include_comments",
})

_BATCH_FORMAT_OP_SUBSCHEMA: Dict[str, Any] = {
    "type": "object",
    "properties": {
        "sheet_name": {"type": "string"},
        "styles": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "range": {"type": "string"},
                    "ranges": {"type": "array", "items": {"type": "string"}},
                    "bold": {"type": "boolean"},
                    "italic": {"type": "boolean"},
                    "font_name": {"type": "string"},
                    "font_size": {"type": "number"},
                    "font_color": {"type": "string"},
                    "bg_color": {"type": "string"},
                    "number_format": {"type": "string"},
                    "horizontal": {"type": "string"},
                    "vertical": {"type": "string"},
                    "wrap_text": {"type": "boolean"},
                    "border": {"description": "Border preset string or per-side dict"},
                    "box_border": {"description": "Outer box border style string or boolean"},
                    "formatting": {"type": "object"},
                },
            },
        },
        "fonts": {"description": "Map of range->font spec or list of {range, ...} rules"},
        "fills": {"description": "Map of range->hex/fill spec or list of {range, ...} rules"},
        "borders": {"description": "Map of range->border spec or list of {range, ...} rules"},
        "alignment": {"description": "Map of range->alignment spec, string shorthand, or list of rules"},
        "number_formats": {"type": "object"},
        "column_widths": {"description": "Dict mapping col/slice ('A', 'L:AY') to width, or ordered list of widths"},
        "row_heights": {"type": "object"},
        "freeze_panes": {"type": "string"},
        "auto_fit_columns": {"type": "boolean"},
        "auto_color_financial_model": {"type": "boolean"},
        "show_gridlines": {"type": "boolean"},
        "tab_color": {"type": "string"},
        "merge_cells": {"type": "array", "items": {"type": "string"}},
        "unmerge_cells": {"type": "array", "items": {"type": "string"}},
        "conditional_formatting": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "range": {"type": "string"},
                    "type": {"type": "string"},
                    "operator": {"type": "string"},
                    "formula": {"description": "Formula string, scalar threshold, or 2-item list for between"},
                    "text": {"type": "string"},
                    "font_color": {"type": "string"},
                    "bg_color": {"type": "string"},
                    "bold": {"type": "boolean"},
                    "cell_is": {"type": "object"},
                },
            },
        },
        "comments": {"description": "Dict {cell: text} or list of {cell, text, action, type, author, reply, resolved, delete}"},
        "scenarios": {"description": "List of scenario dicts or {name: {cell: value}} mapping"},
        "copy_scenarios_from": {"description": "Source .xlsx path string or {source_file, source_sheet} dict"},
        "apply_scenario": {"type": "string"},
        "copy_style_from": {"description": "Style-copy spec dict or list of dicts"},
        "replace_colors": {"description": "Palette replacement dict or list of {old, new} dicts"},
        "sheet_order": {"type": "array", "items": {"type": "string"}},
        "active_sheet": {"type": "string"},
    },
}


def _validate_read_range_kwargs(arguments: Dict[str, Any]) -> None:
    """Fail fast when read_range receives unrecognized keys (e.g. start_cell/end_cell) instead of dumping the full sheet."""
    unknown = sorted(k for k in arguments.keys() if k not in _READ_RANGE_ACCEPTED_ARGS)
    if unknown:
        raise ValueError(
            f"read_range received unrecognized parameter(s): {unknown}. "
            "Use cell_range, range_ref, or range (e.g. cell_range='A1:G25'). "
            f"Accepted parameters: {sorted(_READ_RANGE_ACCEPTED_ARGS)}."
        )


_CHART_ELEMENTS_SUBSCHEMA: Dict[str, Any] = {
    "type": "object",
    "description": "Chart elements toggles. Use data_labels=false (or show_data_labels=false) to hide labels globally; override per series via series[i].data_labels.",
    "properties": {
        "data_labels": {"type": "boolean", "description": "Show or hide data labels globally (alias: show_data_labels)."},
        "show_data_labels": {"type": "boolean", "description": "Alias for data_labels."},
        "show_percent": {"type": "boolean", "description": "Show percentages on pie/doughnut labels."},
        "show_category_name": {"type": "boolean", "description": "Show category names in data labels."},
        "show_series_name": {"type": "boolean", "description": "Show series names in data labels."},
        "show_values": {"type": "boolean", "description": "Show raw values on pie/doughnut charts."},
        "show_legend": {"type": "boolean", "description": "Show or hide chart legend."},
        "legend_position": {"type": "string", "description": "Legend placement: top, bottom, left, right, top_right."},
        "show_gridlines": {"type": "boolean", "description": "Show major value-axis gridlines."},
        "show_minor_gridlines": {"type": "boolean", "description": "Show minor value-axis gridlines."},
        "show_data_table": {"type": "boolean", "description": "Show embedded data table below category axis."},
        "end_of_line_labels": {"type": "boolean", "description": "Label only the final point on multi-series line charts."},
        "trendline": {"type": "object", "description": "Optional trendline config ({type, order, period, display_eq, display_r2})."},
        "error_bars": {"type": "object", "description": "Optional error bar config ({type, value, direction})."},
    },
}

_CHART_AXIS_SUBSCHEMA: Dict[str, Any] = {
    "type": "object",
    "properties": {
        "title": {"type": "string"},
        "min": {"type": "number"},
        "max": {"type": "number"},
        "major_unit": {"type": "number"},
        "minor_unit": {"type": "number"},
        "number_format": {"type": "string"},
        "display_units": {"type": "string", "description": "hundreds, thousands, millions, billions, trillions."},
        "log_base": {"type": "number"},
        "reverse_order": {"type": "boolean"},
        "hidden": {"type": "boolean"},
        "tick_label_pos": {"type": "string", "description": "nextTo, low, high, none."},
    },
}

_CHART_AXES_SUBSCHEMA: Dict[str, Any] = {
    "type": "object",
    "description": "Axis configuration for x/category, y/primary_y, and secondary_y.",
    "properties": {
        "x": copy.deepcopy(_CHART_AXIS_SUBSCHEMA),
        "category": copy.deepcopy(_CHART_AXIS_SUBSCHEMA),
        "y": copy.deepcopy(_CHART_AXIS_SUBSCHEMA),
        "primary_y": copy.deepcopy(_CHART_AXIS_SUBSCHEMA),
        "secondary_y": copy.deepcopy(_CHART_AXIS_SUBSCHEMA),
    },
}

_CHART_OPTIONS_SUBSCHEMA: Dict[str, Any] = {
    "type": "object",
    "description": "Chart-type-specific options.",
    "properties": {
        "hole_size": {"type": "integer", "description": "Doughnut hole percentage (35-80)."},
        "split_type": {"type": "string", "description": "OfPie split type: pos, val, percent."},
        "split_pos": {"type": "integer", "description": "OfPie split threshold."},
        "bubble_scale": {"type": "integer", "description": "Bubble size scale percentage."},
        "total_indices": {"type": "array", "items": {"type": "integer"}, "description": "0-based indices of subtotal/total bars in waterfall charts."},
        "connector_lines": {"type": "boolean", "description": "Show waterfall connector lines."},
        "parent_label_layout": {"type": "string", "description": "Treemap parent label layout: banner, overlapping, none."},
        "bin_size": {"type": "number", "description": "Histogram bin width."},
        "bin_count": {"type": "integer", "description": "Histogram bin count (>=2)."},
        "quartile_method": {"type": "string", "description": "BoxWhisker quartile method: inclusive or exclusive."},
    },
}

_CHART_SERIES_ITEM_SUBSCHEMA: Dict[str, Any] = {
    "type": "object",
    "properties": {
        "name": {"type": "string"},
        "values": {"type": "array", "items": {}},
        "x_values": {"type": "array", "items": {}},
        "y_values": {"type": "array", "items": {}},
        "sizes": {"type": "array", "items": {}},
        "color": {"type": "string", "description": "Hex color override (e.g. '#1F4E79')."},
        "axis": {"type": "string", "description": "'primary' or 'secondary' (for combo charts)."},
        "chart_type": {"type": "string", "description": "Series subtype in combo charts (e.g. 'line')."},
        "number_format": {"type": "string", "description": "Per-series Excel number format."},
        "data_labels": {"type": "boolean", "description": "Per-series override to show or hide data labels (overrides elements.data_labels)."},
    },
}

_TABLE_CELL_PADDING_SUBSCHEMA: Dict[str, Any] = {
    "type": "object",
    "description": "Cell padding in points (pt; 1 pt = 20 twips/dxa, e.g. 4-8 pt). Omit to inherit <w:tblCellMar> from the named table style, or pass {} to clear per-cell overrides.",
    "properties": {
        "top": {"type": "number", "description": "Top padding in points (pt)."},
        "bottom": {"type": "number", "description": "Bottom padding in points (pt)."},
        "left": {"type": "number", "description": "Left padding in points (pt)."},
        "right": {"type": "number", "description": "Right padding in points (pt)."},
    },
}


def _enrich_tool_schema(tool_name: str, schema: Dict[str, Any]) -> None:
    """Attach compact explicit sub-schemas for high-frequency complex parameters without breaking Gemini validation."""
    if not isinstance(schema, dict):
        return
    props = schema.get("properties")
    if not isinstance(props, dict):
        return
    if tool_name == "batch_format_workbook" and isinstance(props.get("operations"), dict):
        props["operations"]["items"] = copy.deepcopy(_BATCH_FORMAT_OP_SUBSCHEMA)
    elif tool_name in ("word_chart_create", "word_chart_update", "ppt_chart_create", "ppt_chart_update"):
        if "elements" in props:
            props["elements"] = copy.deepcopy(_CHART_ELEMENTS_SUBSCHEMA)
        if "axes" in props:
            props["axes"] = copy.deepcopy(_CHART_AXES_SUBSCHEMA)
        if "options" in props:
            props["options"] = copy.deepcopy(_CHART_OPTIONS_SUBSCHEMA)
        if isinstance(props.get("series"), dict):
            props["series"]["items"] = copy.deepcopy(_CHART_SERIES_ITEM_SUBSCHEMA)
    elif tool_name in ("add_table", "format_table"):
        if "cell_padding" in props:
            props["cell_padding"] = copy.deepcopy(_TABLE_CELL_PADDING_SUBSCHEMA)


def _compact_json_schema(node: Any, is_properties_map: bool = False) -> None:
    """Strip Pydantic schema noise ('title', verbose nullable 'anyOf', 'default': null) in place.

    Reduces per-turn MCP tool schema tokens by ~30%+ without changing parameter names,
    types, non-null defaults, or Pydantic's runtime validation of Optional[T] arguments.
    """
    if isinstance(node, dict):
        if not is_properties_map:
            node.pop("title", None)
            if (
                "anyOf" in node
                and isinstance(node["anyOf"], list)
                and len(node["anyOf"]) >= 2
            ):
                non_null = [item for item in node["anyOf"] if item != {"type": "null"}]
                non_null_types = {
                    item.get("type") for item in non_null if isinstance(item, dict)
                }
                if len(non_null) == 1 and isinstance(non_null[0], dict):
                    merged = dict(non_null[0])
                    for k, v in node.items():
                        if k != "anyOf":
                            merged[k] = v
                    node.clear()
                    node.update(merged)
                elif len(non_null) == 2 and non_null_types in (
                    {"boolean", "string"},
                    {"array", "string"},
                ):
                    # Normalize Union[bool, str] and Optional[Union[str, Sequence[...]]] to 'string'
                    # in JSON schema for strict Gemini/Antigravity validators while preserving runtime validation.
                    merged = {k: v for k, v in node.items() if k != "anyOf"}
                    merged["type"] = "string"
                    node.clear()
                    node.update(merged)
            if "default" in node and node["default"] is None:
                node.pop("default", None)
            if node.get("additionalProperties") is True:
                node.pop("additionalProperties", None)
        for k, v in node.items():
            _compact_json_schema(v, is_properties_map=(k == "properties"))
    elif isinstance(node, list):
        for item in node:
            _compact_json_schema(item, is_properties_map=False)


def _append_debug_log(tool_name: str, args: tuple, kwargs: Dict[str, Any], result: Any, elapsed_ms: float) -> None:
    """Opt-in hash-chained, actor-attributed JSONL audit/debug logger (active when M365_MCP_DEBUG_LOG is set)."""
    log_path_raw = os.environ.get("M365_MCP_DEBUG_LOG", "").strip()
    if not log_path_raw:
        return
    try:
        arg_summary: Dict[str, Any] = {}
        if args:
            arg_summary["_args"] = redact_secrets(sanitize_for_json(list(args)))
        if kwargs:
            arg_summary.update(redact_secrets(sanitize_for_json(kwargs)))
        args_str = json.dumps(arg_summary, separators=(",", ":"), ensure_ascii=False, default=str)
        if len(args_str) > 1500:
            args_str = args_str[:1500] + "...<truncated>"

        actor = get_current_actor() or build_local_stdio_actor()
        record: Dict[str, Any] = {
            "ts": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.%fZ"),
            "tool": tool_name,
            "ms": round(elapsed_ms, 1),
            "actor": actor.get("actor", "unknown"),
            "auth_method": actor.get("auth_method", "unknown"),
            "shared_key": bool(actor.get("shared_key", False)),
            "tool_surface_sha256": mcp.get_tool_surface_sha256()[:16],
            "args": args_str,
        }
        for attr_key in ("token_id", "scope", "session_id", "client_name", "os_user", "ppid", "remote_ip"):
            if actor.get(attr_key):
                record[attr_key] = actor[attr_key]
        if isinstance(result, dict):
            if "status" in result:
                record["status"] = result["status"]
            if "error" in result:
                record["error"] = redact_secrets(str(result["error"])[:500])
            if "warning" in result:
                record["warning"] = redact_secrets(str(result["warning"])[:500])
            if "warnings" in result:
                raw_w = result["warnings"]
                if isinstance(raw_w, list):
                    record["warnings"] = [redact_secrets(str(item)[:300]) for item in raw_w[:10]]
                else:
                    record["warnings"] = redact_secrets(str(raw_w)[:500])
            if "blocked_count" in result:
                record["blocked_count"] = result["blocked_count"]
        safe_result = redact_secrets(result) if isinstance(result, str) else redact_secrets(sanitize_for_json(result))
        res_str = (
            safe_result
            if isinstance(safe_result, str)
            else json.dumps(safe_result, separators=(",", ":"), ensure_ascii=False, default=str)
        )
        record["response_preview"] = res_str[:1200] + ("...<truncated>" if len(res_str) > 1200 else "")
        append_chained_audit_record(log_path_raw, record)
    except (OSError, PermissionError, TypeError, ValueError):
        pass


def _wrap_compact_json(fn):
    """Wrap an async tool function so MCP returns compact JSON (no indent=2 whitespace)."""
    @functools.wraps(fn)
    async def wrapped(*args, **kwargs):
        t0 = time.perf_counter()
        res = await fn(*args, **kwargs)
        _append_debug_log(fn.__name__, args, kwargs, res, (time.perf_counter() - t0) * 1000.0)
        if isinstance(res, str):
            return res
        return json.dumps(
            sanitize_for_json(res),
            separators=(",", ":"),
            ensure_ascii=False,
            default=str,
        )

    wrapped.__signature__ = inspect.signature(fn).replace(return_annotation=str)
    wrapped.__annotations__ = {**getattr(fn, "__annotations__", {}), "return": str}
    return wrapped


_READ_ONLY_TOOLS = set({
    "check_office_status",
    "read_document",
    "word_audit_layout",
    "word_live_list_documents",
    "word_live_read",
    "list_worksheets",
    "read_cell",
    "read_range",
    "read_tables",
    "inspect_workbook",
    "audit_workbook_formulas",
    "list_cell_styles",
    "list_data_validations",
    "excel_live_list_workbooks",
    "excel_live_list_worksheets",
    "excel_live_read_range",
    "excel_live_batch_read_ranges",
    "excel_view_capabilities",
    "list_active_documents",
    "list_active_workbooks",
    "list_active_presentations",
    "word_chart_list",
    "ppt_chart_list",
    "excel_chart_list",
    "excel_chart_inspect",
})

_DESTRUCTIVE_TOOLS = frozenset({
    "delete_paragraph",
    "word_batch_edit",
    "delete_worksheet",
    "excel_chart_delete",
    "word_chart_delete",
    "word_chart_export_image",
    "ppt_chart_delete",
    "ppt_chart_export_image",
    "clear_data_validations",
    "save_document",
    "save_workbook",
    "save_presentation",
    "word_live_write",
    "word_live_save",
    "word_live_update_fields",
    "excel_live_write_cell",
    "excel_live_write_range",
    "excel_live_batch_write_cells",
    "excel_live_save",
    "excel_live_recalc_and_save",
    "excel_live_test_scenarios",
    "close_document",
    "close_workbook",
    "word_live_close",
    "excel_live_close",
    "replace_document_text",
    "word_live_replace_text",
})


def _build_tool_annotations(tool_name: str) -> Any:
    """Build MCP ToolAnnotations (readOnlyHint, destructiveHint, openWorldHint) across SDK v1/v2."""
    if _ToolAnnotations is None:
        return None
    is_read_only = tool_name in _READ_ONLY_TOOLS
    is_destructive = (not is_read_only) and (tool_name in _DESTRUCTIVE_TOOLS)
    is_idempotent = is_read_only and (tool_name != "check_office_status")
    kwargs: Dict[str, Any] = {
        "read_only_hint": is_read_only,
        "destructive_hint": is_destructive,
        "open_world_hint": False,
    }
    if is_read_only:
        kwargs["idempotent_hint"] = is_idempotent
    try:
        return _ToolAnnotations(**kwargs)
    except TypeError:
        # Fallback for older MCP SDK v1 camelCase ToolAnnotations fields
        camel_kwargs: Dict[str, Any] = {
            "readOnlyHint": is_read_only,
            "destructiveHint": is_destructive,
            "openWorldHint": False,
        }
        if is_read_only:
            camel_kwargs["idempotentHint"] = is_idempotent
        try:
            return _ToolAnnotations(**camel_kwargs)
        except Exception:
            return None


def _tool(app: str = "core", compact: bool = True, charts: bool = False):
    """Register an MCP tool respecting M365_MCP_PROFILE (including CHARTS & REPORT_BUILDER) and M365_MCP_ENABLE_APPLESCRIPT."""
    def decorator(fn):
        live_allowed = config.get("enable_applescript", True) or ("_live_" not in fn.__name__)
        if _PROFILE_REPORT_BUILDER:
            should_register = (fn.__name__ in _REPORT_BUILDER_TOOLS) and live_allowed
        else:
            app_allowed = (_PROFILE_APPS is None) or (app == "core") or (app in _PROFILE_APPS)
            compact_allowed = (not _PROFILE_COMPACT) or compact
            charts_allowed = (not charts) or (_PROFILE_CHARTS and not _PROFILE_COMPACT)
            should_register = app_allowed and compact_allowed and charts_allowed and live_allowed
        if should_register:
            validate_tool_metadata(fn.__name__, inspect.getdoc(fn), None)
            _REGISTERED_TOOL_NAMES.append(fn.__name__)
            wrapped = _wrap_compact_json(fn)
            annotations = _build_tool_annotations(fn.__name__)
            try:
                mcp.tool(structured_output=False, annotations=annotations)(wrapped)
            except TypeError:
                try:
                    mcp.tool(annotations=annotations)(wrapped)
                except TypeError:
                    # Fallback for MCP SDK v1 (FastMCP) without structured_output/annotations
                    mcp.tool()(wrapped)
            tool_mgr = getattr(mcp, "_tool_manager", None)
            tools_map = getattr(tool_mgr, "_tools", None)
            if isinstance(tools_map, dict) and fn.__name__ in tools_map:
                _compact_json_schema(tools_map[fn.__name__].parameters)
                _enrich_tool_schema(fn.__name__, tools_map[fn.__name__].parameters)
                validate_tool_metadata(
                    fn.__name__,
                    tools_map[fn.__name__].description,
                    tools_map[fn.__name__].parameters,
                )
        # Return original fn so direct Python callers/tests continue receiving structured dicts
        return fn
    return decorator


def _error_response(action: str, exc: Exception) -> Dict[str, Any]:
    """Return a concise, structured, actionable error payload so local models recover cleanly."""
    logger.error(f"{action} failed: {exc}")
    msg = str(exc)
    hint: Optional[str] = None

    awaiting_user_action = False
    registered = set(_REGISTERED_TOOL_NAMES)
    if isinstance(exc, PermissionError) and "mcp server project folder" in msg.lower():
        hint = "Provide an explicit user output path outside the MCP server project folder (e.g., '~/Desktop/Model.xlsx' or '~/Documents/Report.docx')."
    elif isinstance(exc, PermissionError) and (
        "m365_mcp_blocked_dirs" in msg.lower()
        or "m365_mcp_restrict_write_to_project_dir" in msg.lower()
    ):
        awaiting_user_action = True
        hint = (
            "HARD STOP IMMEDIATELY: write destination is blocked by server write-fence configuration "
            "(M365_MCP_BLOCKED_DIRS or M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR). "
            "Do NOT retry or silently save elsewhere; ask the user for an allowed output folder."
        )
    elif "-1743" in msg or "not authorized to send apple events" in msg.lower():
        awaiting_user_action = True
        hint = (
            "HARD STOP IMMEDIATELY: macOS denied Automation permission (-1743). "
            "Do NOT fall back to uncached file-level reads for formulas or run downstream steps. "
            "Ask the user to enable permission in System Settings > Privacy & Security > Automation for Microsoft Office and reply 'continue'."
        )
    elif isinstance(exc, PermissionError):
        awaiting_user_action = True
        hint = (
            "HARD STOP IMMEDIATELY: macOS denied filesystem access to this file or folder (e.g., Desktop/Documents "
            "permission revoked in System Settings > Privacy & Security > Files & Folders, or file is read-only). "
            "Do NOT retry or save alternate copies silently; tell the user which path was blocked and ask for an allowed folder."
        )
    elif isinstance(exc, FocusCollisionError):
        awaiting_user_action = True
        hint = (
            f"HARD STOP IMMEDIATELY: {exc.app_name} is currently the user's active frontmost app on "
            f"'{exc.active_document}'. Opening or creating '{exc.target_document}' now would pull a new window on top "
            f"and steal keyboard input. Do NOT retry automatically; ask the user to switch out of {exc.app_name} "
            f"(or finish typing in '{exc.active_document}') and reply 'continue'."
        )
    elif "formula_guard_blocked" in msg.lower():
        awaiting_user_action = True
        hint = (
            "HARD STOP IMMEDIATELY: M365_MCP_FORMULA_GUARD blocked overwriting one or more formula cells. "
            "Do NOT retry blindly or overwrite formulas; report the blocked cell(s) to the user and target pure input cells instead."
        )
    elif isinstance(exc, TimeoutError):
        awaiting_user_action = True
        is_live_excel_write = bool(getattr(exc, "partial_write_possible", False)) or action in (
            "excel_live_batch_write_cells",
            "excel_live_write_range",
            "excel_live_write_cell",
            "excel_live_test_scenarios",
        )
        if is_live_excel_write:
            ui_restored = getattr(exc, "ui_state_restored", None)
            restore_note = (
                "Excel UI/calculation state was automatically restored."
                if ui_restored is True
                else "Excel UI state restore did not complete (Excel may be waiting on a modal dialog)."
                if ui_restored is False
                else ""
            )
            hint = (
                "Live Microsoft Excel write timed out (either a large batch exceeded the AppleScript timeout "
                "or Excel is waiting on a modal dialog). Partial edits may have landed in the live workbook. "
                f"{restore_note} "
                "HARD STOP IMMEDIATELY: do NOT assume the write succeeded or rolled back atomically, "
                "do NOT silently retry, and do NOT save alternate copies. "
                "Ask the user to check Microsoft Excel (confirm no dialog is open) and reply 'continue'; "
                "on resume, call excel_live_batch_read_ranges to inspect live state before re-applying remaining edits."
            ).strip()
        else:
            hint = (
                "Microsoft Office is likely waiting on a macOS 'Grant Access', Password, Enable Macros, or Repair modal dialog. "
                "HARD STOP IMMEDIATELY: do NOT assume the operation succeeded, do NOT retry, do NOT save alternate copies, "
                "do NOT fall back to file-level read_range for uncached formulas, do NOT calculate mentally, and do NOT run downstream steps. "
                "Tell the user which file/action is waiting on Office and ask them to approve/dismiss the dialog and reply 'continue' when back."
            )
    elif "unsaved manual changes" in msg.lower():
        awaiting_user_action = True
        is_word_err = "microsoft word" in msg.lower() or action.startswith("word") or "document" in action
        app_label = "Microsoft Word" if is_word_err else "Microsoft Excel"
        live_prefix = "word_live" if is_word_err else "excel_live"
        close_note = (
            " Once the user explicitly approves saving and proceeding, you may call "
            "excel_live_close(save_changes='yes') atomically before open_workbook."
            if not is_word_err
            else ""
        )
        hint = (
            f"HARD STOP IMMEDIATELY: the user has unsaved manual edits open in {app_label}. "
            f"Do NOT call {live_prefix}_save, do NOT call {live_prefix}_close(save_changes='no'), and do NOT save alternate copies elsewhere. "
            f"Ask the user to save (Cmd+S) or confirm whether to save/discard their changes in {app_label} and reply 'continue'.{close_note}"
        )
    elif action == "excel_live_open" and ("-50" in msg or "parameter error" in msg.lower()):
        hint = (
            "Microsoft Excel rejected the saved .xlsx file (Parameter error -50), typically due to invalid formula syntax "
            "(e.g., 1-argument NPV()), a circular self-reference, or malformed OOXML. Call audit_workbook_formulas(workbook_id=...), "
            "fix any flagged formulas/inconsistencies, call save_workbook, then retry excel_live_open."
        )
    elif isinstance(exc, FileNotFoundError):
        hint = "Verify the file path exists (supports ~ expansion and spaces) before retrying."
    elif isinstance(exc, ValueError):
        low = msg.lower()
        if "workbook" in low and "not found" in low:
            if "list_active_workbooks" in registered:
                hint = "Call list_active_workbooks or create_workbook/open_workbook to obtain a valid workbook_id."
            else:
                hint = "Call create_workbook or open_workbook to obtain a valid workbook_id (or omit workbook_id when 1 workbook is active)."
        elif "document" in low and "not found" in low:
            if "list_active_documents" in registered:
                hint = "Call list_active_documents or create_document/open_document to obtain a valid document_id (or omit document_id when 1 document is active)."
            else:
                hint = "Call create_document or open_document to obtain a valid document_id (or omit document_id when 1 document is active)."
        elif "presentation" in low and "not found" in low:
            if "list_active_presentations" in registered:
                hint = "Call list_active_presentations or create_presentation to obtain a valid presentation_id (or omit presentation_id when 1 presentation is active)."
            else:
                hint = "Call create_presentation to obtain a valid presentation_id (or omit presentation_id when 1 presentation is active)."
        elif "worksheet" in low and "not found" in low:
            hint = "Call list_worksheets to verify exact sheet names (including spaces/capitalization)."
        elif "range" in low or "cell reference" in low:
            hint = "Use A1-style references like 'A1' or 'A1:G10'."
    elif isinstance(exc, IndexError):
        if "read_document" in registered:
            hint = "Use read_document or read_tables to check valid 0-based indices before updating."
        else:
            hint = "Verify valid 0-based index bounds before retrying."

    payload: Dict[str, Any] = {
        "status": "error",
        "action": action,
        "error_type": type(exc).__name__,
        "error": msg,
    }
    if awaiting_user_action:
        payload["awaiting_user_action"] = True
    if isinstance(exc, FocusCollisionError):
        payload["app_name"] = exc.app_name
        payload["active_document"] = exc.active_document
        payload["target_document"] = exc.target_document
    if getattr(exc, "partial_write_possible", False):
        payload["partial_write_possible"] = True
    ui_restored = getattr(exc, "ui_state_restored", None)
    if ui_restored is not None:
        payload["excel_ui_restored"] = bool(ui_restored)
    batch_progress = getattr(exc, "batch_progress", None)
    if batch_progress is not None:
        payload["batch_progress"] = batch_progress
    if hint:
        payload["hint"] = hint
    return sanitize_for_json(payload)


# ======================================================================
# WORD FILE-LEVEL READ-WRITE TOOLS (python-docx)
# ======================================================================

@_tool(app="word")
async def create_document(
    title: str = "New Document",
    template_path: Optional[str] = None,
    add_title_heading: bool = False,
    open_in_word: bool = False,
    template_profile: Optional[str] = None,
    working_dir: Optional[str] = None,
    language: Optional[str] = None,
    defaults: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Create a new Word document (.docx). Optional BCP-47 language sets OOXML proofing language; optional defaults={body_alignment, footnote_alignment, font_name, font_size, line_spacing, table_preset} sets document-wide styling."""
    try:
        return await word.create_document(
            title=title,
            template_path=template_path,
            add_title_heading=add_title_heading,
            open_in_word=open_in_word,
            template_profile=template_profile,
            working_dir=working_dir,
            language=language,
            defaults=defaults,
        )
    except Exception as exc:
        return _error_response("create_document", exc)


@_tool(app="word")
async def open_document(file_path: str) -> Dict[str, Any]:
    """Open an existing Word document (.docx, .dotx, or .doc) for reading and editing."""
    try:
        return await word.open_document(file_path=file_path)
    except Exception as exc:
        return _error_response("open_document", exc)


@_tool(app="word")
async def read_document(
    document_id: Optional[str] = None,
    include_tables: bool = True,
    include_styles: bool = False,
    include_metadata: bool = True,
    include_full_text: bool = False,
    max_paragraphs: int = 200,
    start_paragraph: int = 0,
    outline_only: bool = False,
) -> Dict[str, Any]:
    """Read indexed paragraphs, tables, and metadata (paginated), or pass outline_only=True for a compact structural outline (headings, captions/bookmarks, tables, charts, section/page breaks)."""
    try:
        return await word.read_document(
            document_id=document_id,
            include_tables=include_tables,
            include_styles=include_styles,
            include_metadata=include_metadata,
            include_full_text=include_full_text,
            max_paragraphs=max_paragraphs,
            start_paragraph=start_paragraph,
            outline_only=outline_only,
        )
    except Exception as exc:
        return _error_response("read_document", exc)


@_tool(app="word")
async def add_heading(
    document_id: Optional[str] = None,
    text: str = "",
    level: int = 1,
    style: Optional[str] = None,
    formatting: Optional[Dict[str, Any]] = None,
    bookmark_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Append a heading (level 0-9) with auto-bookmark (returns bookmark_name for cross-references). document_id auto-resolves if 1 document is active."""
    try:
        return await word.add_heading(
            document_id=document_id,
            text=text,
            level=level,
            style=style,
            formatting=formatting,
            bookmark_name=bookmark_name,
        )
    except Exception as exc:
        return _error_response("add_heading", exc)


@_tool(app="word", compact=False)
async def format_paragraph(
    document_id: Optional[str] = None,
    index: int = 0,
    formatting: Optional[Dict[str, Any]] = None,
    style: Optional[str] = None,
) -> Dict[str, Any]:
    """Apply explicit style and formatting to an existing Word paragraph by 0-based index."""
    try:
        return await word.format_paragraph(
            document_id=document_id, index=index, formatting=formatting or {}, style=style
        )
    except Exception as exc:
        return _error_response("format_paragraph", exc)


@_tool(app="word")
async def add_paragraph(
    document_id: Optional[str] = None,
    text: str = "",
    style: Optional[str] = None,
    formatting: Optional[Dict[str, Any]] = None,
    runs: Optional[List[Dict[str, Any]]] = None,
    parse_markdown: bool = True,
    callout: Optional[Any] = None,
) -> Dict[str, Any]:
    """Append a Word paragraph supporting inline **bold**/*italic*, structured runs=[{text,bold,color,...}], or a shaded KPI callout box (callout={title,bg_color,accent_color,border_size,padding,items}). document_id auto-resolves if 1 document is active."""
    try:
        return await word.add_paragraph(
            document_id=document_id,
            text=text,
            style=style,
            formatting=formatting,
            runs=runs,
            parse_markdown=parse_markdown,
            callout=callout,
        )
    except Exception as exc:
        return _error_response("add_paragraph", exc)


@_tool(app="word", compact=False)
async def insert_paragraph(
    document_id: Optional[str] = None,
    index: int = 0,
    text: str = "",
    style: Optional[str] = None,
    formatting: Optional[Dict[str, Any]] = None,
    runs: Optional[List[Dict[str, Any]]] = None,
    parse_markdown: bool = True,
) -> Dict[str, Any]:
    """Insert a paragraph before the specified 0-based index (supports **bold**/*italic* and structured runs)."""
    try:
        return await word.insert_paragraph(
            document_id=document_id,
            index=index,
            text=text,
            style=style,
            formatting=formatting,
            runs=runs,
            parse_markdown=parse_markdown,
        )
    except Exception as exc:
        return _error_response("insert_paragraph", exc)


@_tool(app="word", compact=False)
async def replace_document_text(
    document_id: Optional[str] = None,
    find_text: str = "",
    replace_text: str = "",
    match_case: bool = True,
    include_tables: bool = True,
) -> Dict[str, Any]:
    """Find and replace text across paragraphs and tables in a Word document."""
    try:
        return await word.replace_text(
            document_id=document_id,
            find_text=find_text,
            replace_text=replace_text,
            match_case=match_case,
            include_tables=include_tables,
        )
    except Exception as exc:
        return _error_response("replace_document_text", exc)


@_tool(app="word", compact=False)
async def delete_paragraph(document_id: Optional[str] = None, index: int = 0) -> Dict[str, Any]:
    """Delete a paragraph by its 0-based index from a Word document."""
    try:
        return await word.delete_paragraph(document_id=document_id, index=index)
    except Exception as exc:
        return _error_response("delete_paragraph", exc)


@_tool(app="word", compact=False)
async def add_list(
    document_id: Optional[str] = None,
    items: Optional[List[Any]] = None,
    list_type: str = "bullet",
    style: Optional[str] = None,
    formatting: Optional[Dict[str, Any]] = None,
    parse_markdown: bool = True,
) -> Dict[str, Any]:
    """Append a bulleted or numbered list (supports **bold**/*italic* inline lead-ins or per-item run dicts)."""
    try:
        return await word.add_list(
            document_id=document_id,
            items=items or [],
            list_type=list_type,
            style=style,
            formatting=formatting,
            parse_markdown=parse_markdown,
        )
    except Exception as exc:
        return _error_response("add_list", exc)


@_tool(app="word")
async def add_table(
    document_id: Optional[str] = None,
    rows: int = 0,
    columns: int = 0,
    data: Optional[List[List[Any]]] = None,
    style: Optional[str] = None,
    column_widths: Optional[List[float]] = None,
    header_formatting: Optional[Dict[str, Any]] = None,
    body_formatting: Optional[Dict[str, Any]] = None,
    alternating_row_color: Optional[str] = None,
    borders: Optional[Dict[str, Any]] = None,
    cell_padding: Optional[Dict[str, float]] = None,
    repeat_header: bool = False,
    table_alignment: Optional[str] = None,
    column_alignments: Optional[List[str]] = None,
    subtotal_rows: Optional[List[int]] = None,
    total_rows: Optional[List[int]] = None,
    accounting_style: Optional[Dict[str, Any]] = None,
    cant_split_rows: bool = True,
    caption: Optional[str] = None,
    caption_label: str = "Table",
    caption_position: str = "above",
    bookmark_name: Optional[str] = None,
) -> Dict[str, Any]:
    """WORD DOCUMENTS ONLY (not PowerPoint). Add and style a Word table in one call with optional sequenced caption (default above, auto-bookmarked), accounting subtotal_rows/total_rows, and non-splitting rows. Inherits document table_preset defaults when set."""
    try:
        if document_id and (
            document_id in powerpoint.active_presentations
            or any(document_id in p.get("slides", {}) for p in powerpoint.active_presentations.values())
        ):
            raise ValueError(
                "add_table is for Microsoft Word documents only — not PowerPoint presentations or slides. "
                "Use add_text_to_slide or batch_add_slides for PowerPoint content."
            )
        return await word.add_table(
            document_id=document_id,
            rows=rows,
            columns=columns,
            data=data,
            style=style,
            column_widths=column_widths,
            header_formatting=header_formatting,
            body_formatting=body_formatting,
            alternating_row_color=alternating_row_color,
            borders=borders,
            cell_padding=cell_padding,
            repeat_header=repeat_header,
            table_alignment=table_alignment,
            column_alignments=column_alignments,
            subtotal_rows=subtotal_rows,
            total_rows=total_rows,
            accounting_style=accounting_style,
            cant_split_rows=cant_split_rows,
            caption=caption,
            caption_label=caption_label,
            caption_position=caption_position,
            bookmark_name=bookmark_name,
        )
    except Exception as exc:
        return _error_response("add_table", exc)


@_tool(app="word", compact=False)
async def format_table(
    document_id: Optional[str] = None,
    table_index: int = 0,
    style: Optional[str] = None,
    column_widths: Optional[List[float]] = None,
    header_formatting: Optional[Dict[str, Any]] = None,
    body_formatting: Optional[Dict[str, Any]] = None,
    alternating_row_color: Optional[str] = None,
    borders: Optional[Dict[str, Any]] = None,
    cell_padding: Optional[Dict[str, float]] = None,
    repeat_header: bool = False,
    table_alignment: Optional[str] = None,
    column_alignments: Optional[List[str]] = None,
    subtotal_rows: Optional[List[int]] = None,
    total_rows: Optional[List[int]] = None,
    accounting_style: Optional[Dict[str, Any]] = None,
    cant_split_rows: bool = True,
) -> Dict[str, Any]:
    """Style an existing Word table (header shading, borders, accounting subtotal_rows/total_rows with double bottom border, cant_split_rows, padding in points [pt; pass {} to clear overrides and inherit style <w:tblCellMar>], column widths)."""
    try:
        return await word.format_table(
            document_id=document_id,
            table_index=table_index,
            style=style,
            column_widths=column_widths,
            header_formatting=header_formatting,
            body_formatting=body_formatting,
            alternating_row_color=alternating_row_color,
            borders=borders,
            cell_padding=cell_padding,
            repeat_header=repeat_header,
            table_alignment=table_alignment,
            column_alignments=column_alignments,
            subtotal_rows=subtotal_rows,
            total_rows=total_rows,
            accounting_style=accounting_style,
            cant_split_rows=cant_split_rows,
        )
    except Exception as exc:
        return _error_response("format_table", exc)


@_tool(app="word", compact=False)
async def update_table_cell(
    document_id: Optional[str] = None,
    table_index: int = 0,
    row: int = 0,
    column: int = 0,
    text: str = "",
    formatting: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Update a single cell (and optional formatting) in an existing Word table (0-based indices)."""
    try:
        return await word.update_table_cell(
            document_id=document_id,
            table_index=table_index,
            row=row,
            column=column,
            text=text,
            formatting=formatting,
        )
    except Exception as exc:
        return _error_response("update_table_cell", exc)


@_tool(app="word", compact=False)
async def set_document_properties(
    document_id: Optional[str] = None,
    title: Optional[str] = None,
    author: Optional[str] = None,
    subject: Optional[str] = None,
    comments: Optional[str] = None,
    language: Optional[str] = None,
) -> Dict[str, Any]:
    """Set core document metadata properties (title, author, subject, comments) and optional BCP-47 proofing language (e.g. 'es-DO', 'en-US', 'fr-FR')."""
    try:
        return await word.set_document_properties(
            document_id=document_id,
            title=title,
            author=author,
            subject=subject,
            comments=comments,
            language=language,
        )
    except Exception as exc:
        return _error_response("set_document_properties", exc)


@_tool(app="word")
async def add_image_to_document(
    image_path: str,
    document_id: Optional[str] = None,
    width: Optional[float] = None,
    height: Optional[float] = None,
    alignment: str = "center",
    location: str = "body",
    section_index: int = -1,
    caption: Optional[str] = None,
    caption_label: str = "Figure",
    caption_position: str = "below",
    bookmark_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Insert a PNG/JPG/GIF/BMP/TIFF logo or chart figure into a Word body, cover page, or running header/footer with optional auto-bookmarked sequenced caption."""
    try:
        return await word.add_image(
            document_id=document_id,
            image_path=image_path,
            width=width,
            height=height,
            alignment=alignment,
            location=location,
            section_index=section_index,
            caption=caption,
            caption_label=caption_label,
            caption_position=caption_position,
            bookmark_name=bookmark_name,
        )
    except Exception as exc:
        return _error_response("add_image_to_document", exc)


@_tool(app="word")
async def configure_document_layout(
    document_id: Optional[str] = None,
    section_index: int = -1,
    orientation: Optional[str] = None,
    margins: Optional[Dict[str, float]] = None,
    page_width: Optional[float] = None,
    page_height: Optional[float] = None,
    different_first_page_header_footer: Optional[bool] = None,
    header: Optional[Any] = None,
    footer: Optional[Any] = None,
    first_page_header: Optional[Any] = None,
    first_page_footer: Optional[Any] = None,
    add_page_break: bool = False,
    add_section_break: Optional[str] = None,
    defaults: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Configure Word page setup (margins, Portrait/Landscape with full-bleed header auto-fit), page/section breaks, headers/footers with Page X of Y, and global defaults={body_alignment, footnote_alignment, font_name, font_size, table_preset}."""
    try:
        return await word.configure_layout(
            document_id=document_id,
            section_index=section_index,
            orientation=orientation,
            margins=margins,
            page_width=page_width,
            page_height=page_height,
            different_first_page_header_footer=different_first_page_header_footer,
            header=header,
            footer=footer,
            first_page_header=first_page_header,
            first_page_footer=first_page_footer,
            add_page_break=add_page_break,
            add_section_break=add_section_break,
            defaults=defaults,
        )
    except Exception as exc:
        return _error_response("configure_document_layout", exc)


@_tool(app="word")
async def add_document_reference(
    document_id: Optional[str] = None,
    kind: str = "toc",
    title: Optional[str] = None,
    min_level: int = 1,
    max_level: int = 3,
    toc_style: str = "automatic_2",
    include_hyperlinks: bool = True,
    show_page_numbers: bool = True,
    label: Optional[str] = None,
    caption_text: Optional[str] = None,
    keep_with_next: bool = True,
    formatting: Optional[Dict[str, Any]] = None,
    paragraph_index: Optional[int] = None,
    match_text: Optional[str] = None,
    replace_match: bool = False,
    bookmark_name: Optional[str] = None,
    target_bookmark: Optional[str] = None,
    target_text: Optional[str] = None,
    ref_format: str = "label_and_number",
    citation_tag: Optional[str] = None,
    citation_pages: Optional[str] = None,
    suppress_author: bool = False,
    suppress_year: bool = False,
    suppress_title: bool = False,
    source: Optional[Dict[str, Any]] = None,
    sources: Optional[List[Dict[str, Any]]] = None,
    bibliography_style: Optional[str] = None,
) -> Dict[str, Any]:
    """Insert native Word reference lists & fields: 'toc' (<w:sdt> Automatic Table 1/2), 'table_of_figures'/'table_of_illustrations'/'table_of_tables'/'table_of_equations' (customizable label & paragraph_index insert), auto-bookmarked 'caption', inline 'cross_reference' (REF/PAGEREF by target_bookmark or target_text), inline 'citation' (CITATION + customXml b:Sources), or 'bibliography' (<w:sdt> APA/MLA/Chicago/IEEE/Harvard). Marks updateFields=true."""
    try:
        return await word.add_reference(
            document_id=document_id,
            kind=kind,
            title=title,
            min_level=min_level,
            max_level=max_level,
            toc_style=toc_style,
            include_hyperlinks=include_hyperlinks,
            show_page_numbers=show_page_numbers,
            label=label,
            caption_text=caption_text,
            keep_with_next=keep_with_next,
            formatting=formatting,
            paragraph_index=paragraph_index,
            match_text=match_text,
            replace_match=replace_match,
            bookmark_name=bookmark_name,
            target_bookmark=target_bookmark,
            target_text=target_text,
            ref_format=ref_format,
            citation_tag=citation_tag,
            citation_pages=citation_pages,
            suppress_author=suppress_author,
            suppress_year=suppress_year,
            suppress_title=suppress_title,
            source=source,
            sources=sources,
            bibliography_style=bibliography_style,
        )
    except Exception as exc:
        return _error_response("add_document_reference", exc)


@_tool(app="word")
async def word_batch_edit(
    operations: List[Dict[str, Any]],
    document_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Execute an ordered list of Word authoring/layout/reference/footnote ops in 1 atomic call (add_heading, add_paragraph, insert_paragraph, delete_paragraph, format_paragraph, add_list, add_table, format_table, add_image, configure_layout, add_reference, add_footnote, replace_text). Rolls back cleanly if any op fails and returns compact receipts."""
    try:
        return await word.batch_edit(operations=operations, document_id=document_id)
    except Exception as exc:
        return _error_response("word_batch_edit", exc)


@_tool(app="word")
async def word_audit_layout(
    file_path: Optional[str] = None,
    document_id: Optional[str] = None,
    static_only: bool = False,
) -> Dict[str, Any]:
    """Run deterministic Word layout & pagination QA returning page_count, blank_pages, orphan_tables (start_page/end_page/last_page_rows via live Word), chart_axes (primary vs secondary valAx), and break/table/heading OOXML warnings. Pass static_only=True for instant offline checks."""
    try:
        if not static_only and file_path and str(file_path).strip():
            _reject_internal_temp_live_open(file_path, "Microsoft Word", "save_document")
        return await word.audit_layout(
            file_path=file_path,
            document_id=document_id,
            static_only=static_only,
        )
    except Exception as exc:
        return _error_response("word_audit_layout", exc)


@_tool(app="word")
async def add_footnote(
    text: str,
    document_id: Optional[str] = None,
    paragraph_index: int = -1,
    match_text: Optional[str] = None,
    table_index: Optional[int] = None,
    row: Optional[int] = None,
    column: Optional[int] = None,
    cell_paragraph_index: int = -1,
    parse_markdown: bool = True,
    formatting: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Insert a native OOXML Word footnote (word/footnotes.xml + superscript <w:footnoteReference>) anchored to any body paragraph (default last, -1) or table cell, optionally placed right after match_text."""
    try:
        return await word.add_footnote(
            document_id=document_id,
            text=text,
            paragraph_index=paragraph_index,
            match_text=match_text,
            table_index=table_index,
            row=row,
            column=column,
            cell_paragraph_index=cell_paragraph_index,
            parse_markdown=parse_markdown,
            formatting=formatting,
        )
    except Exception as exc:
        return _error_response("add_footnote", exc)


# ======================================================================
# WORD NATIVE CHART SUITE (Opt-in CHARTS role, Independent from PPT)
# ======================================================================


@_tool(app="word", compact=False, charts=True)
async def word_chart_create(
    chart_type: str = "column_clustered",
    data_mode: str = "embedded",
    document_id: Optional[str] = None,
    categories: Optional[List[Any]] = None,
    series: Optional[List[Dict[str, Any]]] = None,
    excel_link: Optional[Dict[str, Any]] = None,
    title: Optional[str] = None,
    subtitle: Optional[str] = None,
    source_footnote: Optional[str] = None,
    number_format: Optional[str] = None,
    secondary_number_format: Optional[str] = None,
    theme: Optional[str] = None,
    colors: Optional[List[str]] = None,
    font_family: Optional[str] = None,
    elements: Optional[Dict[str, Any]] = None,
    axes: Optional[Dict[str, Any]] = None,
    style: Optional[Dict[str, Any]] = None,
    filters: Optional[Dict[str, Any]] = None,
    layout: Optional[Dict[str, Any]] = None,
    placement: Optional[Dict[str, Any]] = None,
    width: float = 6.3,
    height: float = 3.8,
    caption: Optional[str] = None,
    caption_label: str = "Figure",
    options: Optional[Dict[str, Any]] = None,
    strict_design: bool = False,
) -> Dict[str, Any]:
    """Insert a studio-styled native editable Word chart (classic OOXML, chartEx Waterfall/Funnel/Treemap/Sunburst/Histogram/BoxWhisker/Pareto, native KPI cards/Heatmap, or high-DPI Sankey/Violin/Network/Marimekko). Always compute math in Excel first: use data_mode='linked_excel' with excel_link={workbook_path, sheet_name, cell_range} or pass evaluated values in 'embedded' mode. Default theme='executive_petrol'; pass colors=['#004E89', '#D9EAF7'] for custom brand palettes."""
    try:
        return sanitize_for_json(
            await word.create_chart(
                document_id=document_id,
                chart_type=chart_type,
                data_mode=data_mode,
                categories=categories,
                series=series,
                excel_link=excel_link,
                title=title,
                subtitle=subtitle,
                source_footnote=source_footnote,
                number_format=number_format,
                secondary_number_format=secondary_number_format,
                theme=theme,
                colors=colors,
                font_family=font_family,
                elements=elements,
                axes=axes,
                style=style,
                filters=filters,
                layout=layout,
                placement=placement,
                width=width,
                height=height,
                caption=caption,
                caption_label=caption_label,
                options=options,
                strict_design=strict_design,
            )
        )
    except Exception as exc:
        return _error_response("word_chart_create", exc)


@_tool(app="word", compact=False, charts=True)
async def word_chart_update(
    chart_id: Optional[str] = None,
    document_id: Optional[str] = None,
    chart_type: Optional[str] = None,
    switch_row_column: bool = False,
    title: Optional[str] = None,
    subtitle: Optional[str] = None,
    source_footnote: Optional[str] = None,
    number_format: Optional[str] = None,
    secondary_number_format: Optional[str] = None,
    theme: Optional[str] = None,
    colors: Optional[List[str]] = None,
    font_family: Optional[str] = None,
    elements: Optional[Dict[str, Any]] = None,
    axes: Optional[Dict[str, Any]] = None,
    style: Optional[Dict[str, Any]] = None,
    filters: Optional[Dict[str, Any]] = None,
    layout: Optional[Dict[str, Any]] = None,
    width: Optional[float] = None,
    height: Optional[float] = None,
    options: Optional[Dict[str, Any]] = None,
    strict_design: bool = False,
) -> Dict[str, Any]:
    """Update an existing Word chart in place without re-entering data: swap chart_type (including classic <-> chartEx), switch_row_column, configure primary/secondary axes, toggle Chart Elements (+), apply Chart Styles/themes/custom colors, apply non-destructive Chart Filters (hide/show/reorder series or categories), or adjust Word wrap/layout options."""
    try:
        return sanitize_for_json(
            await word.update_chart(
                document_id=document_id,
                chart_id=chart_id,
                chart_type=chart_type,
                switch_row_column=switch_row_column,
                title=title,
                subtitle=subtitle,
                source_footnote=source_footnote,
                number_format=number_format,
                secondary_number_format=secondary_number_format,
                theme=theme,
                colors=colors,
                font_family=font_family,
                elements=elements,
                axes=axes,
                style=style,
                filters=filters,
                layout=layout,
                width=width,
                height=height,
                options=options,
                strict_design=strict_design,
            )
        )
    except Exception as exc:
        return _error_response("word_chart_update", exc)


@_tool(app="word", compact=False, charts=True)
async def word_chart_data(
    action: str = "inspect",
    chart_id: Optional[str] = None,
    document_id: Optional[str] = None,
    categories: Optional[List[Any]] = None,
    series: Optional[List[Dict[str, Any]]] = None,
    number_format: Optional[str] = None,
    excel_link: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Manage Word chart data and Excel links. action='inspect' returns exact series/categories/link JSON; 'edit' updates embedded values (no formulas); 'link_excel' or 'relink' binds an Excel workbook range; 'break_link' converts to standalone embedded; 'refresh_links' pulls updated evaluated Excel values for one or all linked charts."""
    try:
        return sanitize_for_json(
            await word.chart_data(
                document_id=document_id,
                action=action,
                chart_id=chart_id,
                categories=categories,
                series=series,
                number_format=number_format,
                excel_link=excel_link,
            )
        )
    except Exception as exc:
        return _error_response("word_chart_data", exc)


@_tool(app="word", compact=False, charts=True)
async def word_chart_list(document_id: Optional[str] = None) -> Dict[str, Any]:
    """List all charts in an active Word document with chart_id, chart_type, render_tier, theme, location, and Excel link status."""
    try:
        return sanitize_for_json(await word.list_charts(document_id=document_id))
    except Exception as exc:
        return _error_response("word_chart_list", exc)


@_tool(app="word", compact=False, charts=True)
async def word_chart_export_image(
    output_path: str,
    chart_id: Optional[str] = None,
    file_format: str = "png",
    document_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Export a single Word chart to high-resolution PNG or PDF via focus-safe Microsoft Word rendering for visual audit."""
    try:
        return sanitize_for_json(
            await word.export_chart_image(
                document_id=document_id,
                chart_id=chart_id,
                output_path=output_path,
                file_format=file_format,
            )
        )
    except Exception as exc:
        return _error_response("word_chart_export_image", exc)


@_tool(app="word", compact=False, charts=True)
async def word_chart_delete(
    chart_id: Optional[str] = None,
    document_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Delete a chart and its associated OOXML parts/embeddings from an active Word document."""
    try:
        return sanitize_for_json(await word.delete_chart(document_id=document_id, chart_id=chart_id))
    except Exception as exc:
        return _error_response("word_chart_delete", exc)


@_tool(app="word")
async def save_document(
    document_id: Optional[str] = None,
    file_path: Optional[str] = None,
    format: str = "docx",
    refresh_fields: Optional[bool] = None,
    close_after: bool = False,
) -> Dict[str, Any]:
    """Save a Word document (.docx, .pdf, .rtf, .txt, .doc) losslessly. Pass refresh_fields=True for live Word TOC/TOF/cross-reference/bibliography recalculation and close_after=True to close the handle in 1 call."""
    try:
        return await word.save_document(
            document_id=document_id,
            file_path=file_path,
            format=format,
            refresh_fields=refresh_fields,
            close_after=close_after,
        )
    except Exception as exc:
        return _error_response("save_document", exc)


@_tool(app="word")
async def close_document(
    document_id: Optional[str] = None,
    save_before_close: bool = False,
) -> Dict[str, Any]:
    """Close an in-memory Word document and clean up temporary files. document_id auto-resolves if 1 document is active."""
    try:
        return await word.close_document(
            document_id=document_id, save_before_close=save_before_close
        )
    except Exception as exc:
        return _error_response("close_document", exc)


# ======================================================================
# WORD LIVE-APP TOOLS (Microsoft Word 16.115.1 via AppleScript)
# ======================================================================

@_tool(app="word")
async def word_live_list_documents() -> Dict[str, Any]:
    """List all documents currently open in the live Microsoft Word app."""
    try:
        docs = await applescript.list_open_word_documents()
        return {"status": "success", "count": len(docs), "documents": docs}
    except Exception as exc:
        return _error_response("word_live_list_documents", exc)


def _reject_internal_temp_live_open(file_path: str, app_name: str, save_tool: str) -> None:
    """Block live Office open on internal /tmp or macOS /var/folders temp UUID files that trigger Grant Access dialogs."""
    try:
        target = Path(os.path.expanduser(file_path)).resolve()
        temp_roots = [
            excel.temp_dir.resolve(),
            word.temp_dir.resolve(),
            Path(config.get("temp_dir", "/tmp/m365-mac-mcp")).resolve(),
            Path("/tmp/m365-mac-mcp").resolve(),
            Path("/tmp/office365_mcp").resolve(),
        ]
        for root in temp_roots:
            if target == root or root in target.parents:
                raise ValueError(
                    f"Cannot open internal temporary file '{file_path}' in live {app_name} "
                    f"(macOS sandbox triggers a Grant Access dialog). Call {save_tool}(file_path=...) "
                    f"to save to a normal folder first, then open the saved file."
                )
    except ValueError:
        raise
    except OSError:
        pass


@_tool(app="word")
async def word_live_open(
    file_path: str,
    read_only: bool = False,
    activate: bool = False,
) -> Dict[str, Any]:
    """Open a Word file directly in the live Microsoft Word application."""
    try:
        _reject_internal_temp_live_open(file_path, "Microsoft Word", "save_document")
        return await applescript.open_word_file(
            file_path=file_path, read_only=read_only, activate=activate
        )
    except Exception as exc:
        return _error_response("word_live_open", exc)


@_tool(app="word", compact=False)
async def word_live_create(
    title: Optional[str] = None,
    activate: bool = False,
) -> Dict[str, Any]:
    """Create a new document directly in the live Microsoft Word application."""
    try:
        return await applescript.create_word_document(title=title, activate=activate)
    except Exception as exc:
        return _error_response("word_live_create", exc)


def _find_dirty_in_memory_item(
    active_map: Dict[str, Dict[str, Any]],
    item_name: Optional[str] = None,
    file_path: Optional[str] = None,
) -> Optional[str]:
    """Return the id of a matching active in-memory workbook/document with unsaved file-level edits."""
    targets: set[str] = set()
    if item_name and str(item_name).strip():
        targets.add(Path(str(item_name).strip()).name.lower())
    if file_path and str(file_path).strip():
        targets.add(Path(str(file_path).strip()).expanduser().name.lower())

    dirty_ids: List[str] = []
    for item_id, entry in active_map.items():
        if not HandleLockMixin._entry_visible_to_session(entry):
            continue
        if not entry.get("dirty"):
            continue
        dirty_ids.append(item_id)
        if targets:
            meta = entry.get("metadata") or {}
            candidates = {
                Path(str(entry.get("working_path") or "")).name.lower(),
                Path(str(meta.get("file_path") or "")).name.lower(),
                Path(str(meta.get("source_path") or "")).name.lower(),
            }
            candidates.discard("")
            if targets & candidates:
                return item_id
    if not targets and dirty_ids:
        return dirty_ids[0]
    return None


def _attach_dirty_in_memory_warning(
    result: Dict[str, Any],
    active_map: Dict[str, Dict[str, Any]],
    live_key: str,
    noun: str,
    save_call: str,
    live_write_tool: str,
) -> Dict[str, Any]:
    """Attach a warning when a live read hits a file that also has unsaved file-level edits in memory."""
    if not isinstance(result, dict) or result.get("status") != "success":
        return result
    live_name = str(result.get(live_key) or "").strip()
    matched_id = _find_dirty_in_memory_item(active_map, item_name=live_name) if live_name else None
    if matched_id:
        result["warning"] = (
            f"In-memory {noun} '{matched_id}' has unsaved file-level edits not yet visible in the live app. "
            f"Call {save_call} first, or use {live_write_tool} for direct live edits."
        )
    return result


@_tool(app="word")
async def word_live_read(
    document_name: Optional[str] = None,
    include_tables: bool = True,
    include_full_text: bool = False,
    max_paragraphs: int = 200,
    start_paragraph: int = 0,
) -> Dict[str, Any]:
    """Read paragraphs, selection/cursor state, and tables from a live Word document (paginated via max_paragraphs/start_paragraph; pass include_full_text=True only if raw joined text is needed)."""
    try:
        res = await applescript.read_live_word_document(
            document_name=document_name,
            include_tables=include_tables,
            include_full_text=include_full_text,
            max_paragraphs=max_paragraphs,
            start_paragraph=start_paragraph,
        )
        return _attach_dirty_in_memory_warning(
            res, word.active_documents, "document_name", "Word document", "save_document()", "word_live_write"
        )
    except Exception as exc:
        return _error_response("word_live_read", exc)


@_tool(app="word", compact=False)
async def word_live_write(
    text: str,
    document_name: Optional[str] = None,
    mode: str = "append",
    add_newline: bool = True,
) -> Dict[str, Any]:
    """Write text into a live Microsoft Word document."""
    try:
        return await applescript.write_live_word_text(
            text=text,
            document_name=document_name,
            mode=mode,
            add_newline=add_newline,
        )
    except Exception as exc:
        return _error_response("word_live_write", exc)


@_tool(app="word", compact=False)
async def word_live_replace_text(
    find_text: str,
    replace_text: str,
    document_name: Optional[str] = None,
    match_case: bool = False,
) -> Dict[str, Any]:
    """Find and replace all occurrences in a live Microsoft Word document."""
    try:
        return await applescript.replace_live_word_text(
            find_text=find_text,
            replace_text=replace_text,
            document_name=document_name,
            match_case=match_case,
        )
    except Exception as exc:
        return _error_response("word_live_replace_text", exc)


def _find_dirty_in_memory_document(
    document_name: Optional[str] = None,
    file_path: Optional[str] = None,
) -> Optional[str]:
    return _find_dirty_in_memory_item(word.active_documents, item_name=document_name, file_path=file_path)


@_tool(app="word")
async def word_live_save(
    document_name: Optional[str] = None,
    file_path: Optional[str] = None,
    file_format: str = "docx",
) -> Dict[str, Any]:
    """Save a live Word document in-place or Save As (.docx, .pdf, .rtf, .txt, .doc)."""
    try:
        dirty_doc_id = _find_dirty_in_memory_document(document_name=document_name, file_path=file_path)
        if dirty_doc_id:
            return {
                "status": "error",
                "action": "word_live_save",
                "error_type": "UnsavedInMemoryEditsError",
                "error": (
                    f"In-memory Word document '{dirty_doc_id}' has unsaved file-level edits "
                    "(from add_heading/add_paragraph/add_table/replace_document_text). "
                    "Calling word_live_save would save Word's stale copy over disk and lose those edits."
                ),
                "hint": f"Call save_document(document_id='{dirty_doc_id}', file_path=...) instead to persist your file-level edits first.",
            }
        return await applescript.save_word_document(
            document_name=document_name,
            file_path=file_path,
            file_format=file_format,
        )
    except Exception as exc:
        return _error_response("word_live_save", exc)


def _normalize_save_changes(save_changes: Union[bool, str]) -> str:
    """Accept bool (True/False) or str ('yes'/'no'/'ask') for live close tools."""
    if isinstance(save_changes, bool):
        return "yes" if save_changes else "no"
    return str(save_changes or "no").strip().lower()


@_tool(app="word")
async def word_live_close(
    document_name: Optional[str] = None,
    save_changes: Union[bool, str] = "no",
) -> Dict[str, Any]:
    """Close a live Word document cleanly without triggering unsaved-changes dialogs."""
    try:
        norm_save = _normalize_save_changes(save_changes)
        if norm_save == "yes":
            dirty_doc_id = _find_dirty_in_memory_document(document_name=document_name)
            if dirty_doc_id:
                return {
                    "status": "error",
                    "action": "word_live_close",
                    "error_type": "UnsavedInMemoryEditsError",
                    "error": (
                        f"In-memory Word document '{dirty_doc_id}' has unsaved file-level edits. "
                        "Closing with save_changes='yes' would overwrite disk with Word's stale copy."
                    ),
                    "hint": f"Call save_document(document_id='{dirty_doc_id}') first, or pass save_changes='no'.",
                }
        return await applescript.close_word_document(
            document_name=document_name,
            save_changes=norm_save,
        )
    except Exception as exc:
        return _error_response("word_live_close", exc)


@_tool(app="word")
async def word_live_update_fields(
    document_name: Optional[str] = None,
    file_path: Optional[str] = None,
    save_after: bool = True,
    close_if_opened: bool = True,
    targets: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """Recalculate all Word fields (captions, cross-references, citations, bibliographies, footnotes/endnotes, headers/footers) and TOCs/Tables of Figures via live Microsoft Word in two-pass order. Optional targets subset: ['fields','footnotes','headers_footers','toc','tof']."""
    try:
        if file_path and str(file_path).strip():
            _reject_internal_temp_live_open(file_path, "Microsoft Word", "save_document")
        if save_after:
            dirty_doc_id = _find_dirty_in_memory_document(
                document_name=document_name, file_path=file_path
            )
            if dirty_doc_id:
                return {
                    "status": "error",
                    "action": "word_live_update_fields",
                    "error_type": "UnsavedInMemoryEditsError",
                    "error": (
                        f"In-memory Word document '{dirty_doc_id}' has unsaved file-level edits. "
                        "Refreshing and saving live Word would overwrite disk with Word's stale copy."
                    ),
                    "hint": f"Call save_document(document_id='{dirty_doc_id}', refresh_fields=True) instead.",
                }
        return await applescript.update_word_fields(
            document_name=document_name,
            file_path=file_path,
            save_after=save_after,
            close_if_opened=close_if_opened,
            targets=targets,
        )
    except Exception as exc:
        return _error_response("word_live_update_fields", exc)


# ======================================================================
# EXCEL FILE-LEVEL READ-WRITE TOOLS (openpyxl + csv)
# ======================================================================

@_tool(app="excel")
async def create_workbook(
    title: str = "New Workbook",
    template_path: Optional[str] = None,
    sheet_name: str = "Sheet1",
    sheet_names: Optional[List[str]] = None,
    include_title_header: bool = False,
    open_in_excel: bool = False,
    header_metadata: Optional[Dict[str, Any]] = None,
    template_profile: Optional[str] = None,
    working_dir: Optional[str] = None,
    language: Optional[str] = None,
) -> Dict[str, Any]:
    """Create a new Excel workbook (.xlsx). Pass sheet_names=['IS','BS','CF'] to create multiple tabs in one call. Optional language sets BCP-47 document language (e.g. 'es-DO', 'en-US', 'fr-FR'). Optional header_metadata={'entity':'Company/Project','period':'Years 0-6','currency':'USD','magnitude':'auto'} auto-writes a 4-line institutional header block (Rows 1-4; tables start at Row 6) with Smart Magnitude scaling ($/$1,000's/$M/$B)."""
    try:
        return await excel.create_workbook(
            title=title,
            template_path=template_path,
            sheet_name=sheet_name,
            sheet_names=sheet_names,
            include_title_header=include_title_header,
            open_in_excel=open_in_excel,
            header_metadata=header_metadata,
            template_profile=template_profile,
            working_dir=working_dir,
            language=language,
        )
    except Exception as exc:
        return _error_response("create_workbook", exc)


@_tool(app="excel")
async def open_workbook(
    file_path: str,
    auto_close_live: bool = False,
) -> Dict[str, Any]:
    """Open an existing Excel (.xlsx, .xlsm with macro preservation) or CSV (.csv) file. Pass auto_close_live=True to close an already-saved live Excel window for the same file before opening (refuses if live Excel has unsaved edits; after explicit user approval to save, call excel_live_close(save_changes='yes') atomically first)."""
    try:
        return await excel.open_workbook(
            file_path=file_path,
            auto_close_live=auto_close_live,
        )
    except Exception as exc:
        return _error_response("open_workbook", exc)


@_tool(app="excel")
async def list_worksheets(workbook_id: Optional[str] = None) -> Dict[str, Any]:
    """List all worksheet names in an open workbook. workbook_id auto-resolves if 1 workbook is active."""
    try:
        resolved_id = excel._resolve_workbook_id(workbook_id)
        sheets = await excel.list_worksheets(workbook_id=resolved_id)
        return {"status": "success", "workbook_id": resolved_id, "worksheets": sheets}
    except Exception as exc:
        return _error_response("list_worksheets", exc)


@_tool(app="excel")
async def add_worksheet(
    workbook_id: Optional[str] = None,
    sheet_name: str = "",
    position: Optional[int] = None,
) -> Dict[str, Any]:
    """Add a new worksheet to an open workbook. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.add_worksheet(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            position=position,
        )
    except Exception as exc:
        return _error_response("add_worksheet", exc)


@_tool(app="excel", compact=False)
async def rename_worksheet(
    workbook_id: Optional[str] = None,
    old_name: str = "",
    new_name: str = "",
) -> Dict[str, Any]:
    """Rename an existing worksheet in an open workbook. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.rename_worksheet(
            workbook_id=excel._resolve_workbook_id(workbook_id), old_name=old_name, new_name=new_name
        )
    except Exception as exc:
        return _error_response("rename_worksheet", exc)


@_tool(app="excel")
async def delete_worksheet(
    workbook_id: Optional[str] = None,
    sheet_name: str = "",
) -> Dict[str, Any]:
    """Delete a worksheet from an open workbook. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.delete_worksheet(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
        )
    except Exception as exc:
        return _error_response("delete_worksheet", exc)


@_tool(app="excel", compact=False)
async def set_active_worksheet(
    workbook_id: Optional[str] = None,
    sheet_name: str = "",
) -> Dict[str, Any]:
    """Set the active worksheet of an open workbook. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.set_active_worksheet(
            workbook_id=excel._resolve_workbook_id(workbook_id), sheet_name=sheet_name
        )
    except Exception as exc:
        return _error_response("set_active_worksheet", exc)


@_tool(app="excel", compact=False)
async def read_cell(
    workbook_id: Optional[str] = None,
    cell: str = "",
    sheet_name: Optional[str] = None,
    include_evaluated: bool = True,
) -> Dict[str, Any]:
    """Read a single cell's value, formula, cached evaluated value, and number format. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.read_cell(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            cell=cell,
            include_evaluated=include_evaluated,
        )
    except Exception as exc:
        return _error_response("read_cell", exc)


@_tool(app="excel")
async def read_range(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    cell_range: Optional[str] = None,
    range_ref: Optional[str] = None,
    range: Optional[str] = None,
    evaluate_formulas: bool = False,
    include_formulas: Optional[bool] = None,
    max_rows: int = 150,
    max_cols: int = 30,
    include_comments: bool = False,
) -> Dict[str, Any]:
    """Read a cell range (or used range) as a JSON-safe 2D matrix (default cap 150x30 to protect context). Accepts cell_range, range_ref, or range; pass include_comments=True for sparse cell notes/threaded comments; workbook_id auto-resolves if 1 workbook is active."""
    try:
        effective_range = (
            cell_range
            if cell_range is not None
            else (range_ref if range_ref is not None else range)
        )
        effective_eval = (not include_formulas) if include_formulas is not None else evaluate_formulas
        return await excel.read_range(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            cell_range=effective_range,
            evaluate_formulas=effective_eval,
            max_rows=max_rows,
            max_cols=max_cols,
            include_comments=include_comments,
        )
    except Exception as exc:
        return _error_response("read_range", exc)


@_tool(app="excel", compact=False)
async def read_tables(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    max_rows_per_table: int = 100,
) -> Dict[str, Any]:
    """Read structured Excel Tables (names, ranges, headers, up to max_rows_per_table rows) from a sheet or workbook. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.read_tables(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            max_rows_per_table=max_rows_per_table,
        )
    except Exception as exc:
        return _error_response("read_tables", exc)


@_tool(app="excel")
async def inspect_workbook(
    workbook_id: Optional[str] = None,
    file_path: Optional[str] = None,
    sheet_names: Optional[List[str]] = None,
    max_rows_per_sheet: int = 50,
    max_cols_per_sheet: int = 20,
    include_formulas: bool = True,
    include_evaluated: bool = True,
    include_styles: bool = False,
    include_comments: bool = False,
    include_scenarios: bool = False,
    sections: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """Inspect all (or selected via sheet_names) sheets in ONE call. Pass sections (subset of ['sheet_meta','styles','images','merges','tables','values','formulas','comments','scenarios']) for compact targeted audits without spilling large value grids; pass include_styles=True for native style profiles, include_comments=True for clean Notes & Threaded Comments, or include_scenarios=True for Scenario Manager entries."""
    try:
        return await excel.inspect_workbook(
            workbook_id=workbook_id,
            file_path=file_path,
            sheet_names=sheet_names,
            max_rows_per_sheet=max_rows_per_sheet,
            max_cols_per_sheet=max_cols_per_sheet,
            include_formulas=include_formulas,
            include_evaluated=include_evaluated,
            include_styles=include_styles,
            include_comments=include_comments,
            include_scenarios=include_scenarios,
            sections=sections,
        )
    except Exception as exc:
        return _error_response("inspect_workbook", exc)


@_tool(app="excel")
async def audit_workbook_formulas(
    workbook_id: Optional[str] = None,
    file_path: Optional[str] = None,
) -> Dict[str, Any]:
    """Audit all sheets (read-only) for Excel errors (#REF!/#NAME?/#VALUE!), broken cross-sheet links, external links, and suspicious literals. Pass workbook_id or file_path."""
    try:
        return await excel.audit_workbook_formulas(
            workbook_id=workbook_id,
            file_path=file_path,
        )
    except Exception as exc:
        return _error_response("audit_workbook_formulas", exc)


@_tool(app="excel")
async def write_cell(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    cell: str = "",
    value: Any = None,
    formatting: Optional[Dict[str, Any]] = None,
    number_format: Optional[str] = None,
    allow_formula_overwrite: bool = False,
) -> Dict[str, Any]:
    """Write a properly typed value (bool, int, float, str, None) to a cell. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.write_cell(
            workbook_id=workbook_id,
            sheet_name=sheet_name,
            cell=cell,
            value=value,
            formatting=formatting,
            number_format=number_format,
            allow_formula_overwrite=allow_formula_overwrite,
        )
    except Exception as exc:
        return _error_response("write_cell", exc)


@_tool(app="excel", compact=False)
async def write_range(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    start_cell: str = "A1",
    data: Optional[List[List[Any]]] = None,
    formatting: Optional[Dict[str, Any]] = None,
    header_formatting: Optional[Dict[str, Any]] = None,
    number_format: Optional[str] = None,
    allow_formula_overwrite: bool = False,
) -> Dict[str, Any]:
    """Write a 2D array/matrix of typed values starting at start_cell. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.write_range(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            start_cell=start_cell,
            data=data or [],
            formatting=formatting,
            header_formatting=header_formatting,
            number_format=number_format,
            allow_formula_overwrite=allow_formula_overwrite,
        )
    except Exception as exc:
        return _error_response("write_range", exc)


@_tool(app="excel", compact=False)
async def add_formula(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    cell: str = "",
    formula: str = "",
    number_format: Optional[str] = None,
    formatting: Optional[Dict[str, Any]] = None,
    allow_formula_overwrite: bool = False,
) -> Dict[str, Any]:
    """Write an Excel formula to a cell (e.g. '=SUM(B2:E2)' or "='Balance Sheet'!B2"). workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.add_formula(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            cell=cell,
            formula=formula,
            number_format=number_format,
            formatting=formatting,
            allow_formula_overwrite=allow_formula_overwrite,
        )
    except Exception as exc:
        return _error_response("add_formula", exc)


@_tool(app="excel", compact=False)
async def set_column_widths(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    widths: Optional[Dict[str, float]] = None,
    auto_fit: bool = False,
    min_width: float = 10.0,
    max_width: float = 60.0,
    padding: float = 4.0,
) -> Dict[str, Any]:
    """Set explicit Excel column widths (e.g. {'A': 42, 'B:G': 15}) and/or auto-fit columns. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.set_column_widths(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            widths=widths,
            auto_fit=auto_fit,
            min_width=min_width,
            max_width=max_width,
            padding=padding,
        )
    except Exception as exc:
        return _error_response("set_column_widths", exc)


@_tool(app="excel", compact=False)
async def format_range(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    cell_range: Optional[str] = None,
    range_ref: Optional[str] = None,
    formatting: Optional[Dict[str, Any]] = None,
    number_format: Optional[str] = None,
) -> Dict[str, Any]:
    """Style an Excel cell/range ('A1:G1', '1:1', 'B:G'). workbook_id auto-resolves if 1 workbook is active."""
    try:
        effective_range = cell_range if cell_range is not None else range_ref
        if not effective_range:
            raise ValueError("Provide cell_range or range_ref (e.g. 'A1:G1')")
        return await excel.format_range(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            cell_range=effective_range,
            formatting=formatting,
            number_format=number_format,
        )
    except Exception as exc:
        return _error_response("format_range", exc)


@_tool(app="excel", compact=False)
async def format_worksheet(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    column_widths: Optional[Dict[str, float]] = None,
    row_heights: Optional[Dict[str, float]] = None,
    freeze_panes: Optional[str] = None,
    auto_fit_columns: bool = False,
    min_col_width: float = 10.0,
    max_col_width: float = 60.0,
    col_padding: float = 4.0,
    styles: Optional[List[Dict[str, Any]]] = None,
    merge_ranges: Optional[List[str]] = None,
    show_gridlines: Optional[bool] = None,
    auto_color_financial_model: bool = False,
) -> Dict[str, Any]:
    """Batch-format one worksheet in one call. workbook_id auto-resolves if 1 workbook is active. Supports comma-separated ranges and auto_color_financial_model=True."""
    try:
        return await excel.format_worksheet(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            column_widths=column_widths,
            row_heights=row_heights,
            freeze_panes=freeze_panes,
            auto_fit_columns=auto_fit_columns,
            min_col_width=min_col_width,
            max_col_width=max_col_width,
            col_padding=col_padding,
            styles=styles,
            merge_ranges=merge_ranges,
            show_gridlines=show_gridlines,
            auto_color_financial_model=auto_color_financial_model,
        )
    except Exception as exc:
        return _error_response("format_worksheet", exc)


@_tool(app="excel")
async def batch_write_ranges(
    workbook_id: Optional[str] = None,
    operations: Optional[List[Dict[str, Any]]] = None,
    allow_formula_overwrite: bool = False,
    sheet_name: Optional[str] = None,
    verbose: bool = True,
) -> Dict[str, Any]:
    """Write multiple 2D ranges or drag-fill formulas across sheets in one call. workbook_id auto-resolves if 1 workbook is active; optional top-level sheet_name sets the default sheet for ops omitting sheet_name (and 'Sheet!A1:C3' prefixes in range are also parsed). Supports 2D data [[r1c1,r1c2]] or drag/fill via {'sheet_name':'...','range':'C4:H4','fill_formula':'=C2*C3'}. Pass verbose=False to return a compact summary without echoing per-range cell_map arrays."""
    try:
        return await excel.batch_write_ranges(
            workbook_id=workbook_id,
            operations=operations,
            allow_formula_overwrite=allow_formula_overwrite,
            sheet_name=sheet_name,
            verbose=verbose,
        )
    except Exception as exc:
        return _error_response("batch_write_ranges", exc)


@_tool(app="excel")
async def batch_format_workbook(
    workbook_id: Optional[str] = None,
    operations: Optional[List[Dict[str, Any]]] = None,
    verbose: Optional[bool] = None,
) -> Dict[str, Any]:
    """Batch-format worksheets and manage cell comments/notes and Scenario Manager entries in one call (workbook_id auto-resolves if 1 active). Supports workbook-level sheet_order/active_sheet and replace_colors, multi-range 'ranges': [...] rules, slice keys in column_widths ('L:AY') and row_heights ('12:19'), comments/notes (add/update/reply/resolve/delete; default type='note' or 'threaded'), Scenario Manager (scenarios CRUD, copy_scenarios_from backup restore, apply_scenario native switch), list clone_images_from, fonts, fills, borders/box_border, alignment/wrap_text/shrink_to_fit/indent/text_rotation, clear_formatting, number_formats, freeze_panes, show_gridlines, tab_color, auto_filter, zoom, page_setup, conditional_formatting, merge_cells/unmerge_cells, hidden_rows/columns, row_groups/column_groups, copy_style_from (with target_range tiling), and auto_color_financial_model. Pass verbose=False for a compact summary."""
    try:
        return await excel.batch_format_workbook(
            workbook_id=workbook_id, operations=operations, verbose=verbose
        )
    except Exception as exc:
        return _error_response("batch_format_workbook", exc)


@_tool(app="excel", compact=False)
async def list_cell_styles(workbook_id: Optional[str] = None) -> Dict[str, Any]:
    """List available Excel named cell styles and built-in financial model presets. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.list_cell_styles(workbook_id=excel._resolve_workbook_id(workbook_id))
    except Exception as exc:
        return _error_response("list_cell_styles", exc)


@_tool(app="excel", compact=False)
async def apply_cell_style(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    cell_range: str = "",
    style_name: str = "",
    overrides: Optional[Dict[str, Any]] = None,
    number_format: Optional[str] = None,
) -> Dict[str, Any]:
    """Apply a named Excel cell style (e.g. 'Good', 'Bad', 'Input', 'Calculation', 'Total', 'Heading 1') to a range. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.apply_cell_style(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            cell_range=cell_range,
            style_name=style_name,
            overrides=overrides,
            number_format=number_format,
        )
    except Exception as exc:
        return _error_response("apply_cell_style", exc)


@_tool(app="excel")
async def add_data_validation(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    cell_range: str = "",
    validation_type: str = "",
    formula1: Any = None,
    formula2: Any = None,
    operator: Optional[str] = None,
    allow_blank: bool = True,
    prompt_title: Optional[str] = None,
    prompt: Optional[str] = None,
    error_title: Optional[str] = None,
    error: Optional[str] = None,
    error_style: str = "stop",
    show_dropdown: bool = True,
) -> Dict[str, Any]:
    """Add an Excel data validation rule (list, whole, decimal, date, time, textLength, custom). workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.add_data_validation(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            cell_range=cell_range,
            validation_type=validation_type,
            formula1=formula1,
            formula2=formula2,
            operator=operator,
            allow_blank=allow_blank,
            prompt_title=prompt_title,
            prompt=prompt,
            error_title=error_title,
            error=error,
            error_style=error_style,
            show_dropdown=show_dropdown,
        )
    except Exception as exc:
        return _error_response("add_data_validation", exc)


@_tool(app="excel", compact=False)
async def list_data_validations(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
) -> Dict[str, Any]:
    """List all data validation rules defined on an Excel worksheet. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.list_data_validations(
            workbook_id=excel._resolve_workbook_id(workbook_id), sheet_name=sheet_name
        )
    except Exception as exc:
        return _error_response("list_data_validations", exc)


@_tool(app="excel", compact=False)
async def clear_data_validations(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    cell_range: Optional[str] = None,
) -> Dict[str, Any]:
    """Clear all data validation rules on a sheet, or only rules matching cell_range. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.clear_data_validations(
            workbook_id=excel._resolve_workbook_id(workbook_id), sheet_name=sheet_name, cell_range=cell_range
        )
    except Exception as exc:
        return _error_response("clear_data_validations", exc)


@_tool(app="excel")
async def add_excel_table(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    table_name: str = "",
    data_range: str = "",
    range: Optional[str] = None,
    style_name: str = "TableStyleMedium9",
    show_first_column: bool = False,
    show_last_column: bool = False,
    show_row_stripes: bool = True,
    show_column_stripes: bool = False,
) -> Dict[str, Any]:
    """Create a structured Excel Table (TableStyleLight*/Medium*/Dark*) with banded row/column toggles. workbook_id auto-resolves if 1 workbook is active."""
    try:
        effective_range = (data_range or range or "").strip()
        if not effective_range:
            raise ValueError(
                "add_excel_table requires data_range (e.g. data_range='A1:F5'), "
                "sheet_name (e.g. 'Quarterly Sales'), and table_name (e.g. 'SalesTable')."
            )
        effective_name = (table_name or "").strip() or "Table1"
        return await excel.add_table(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            table_name=effective_name,
            data_range=effective_range,
            style_name=style_name,
            show_first_column=show_first_column,
            show_last_column=show_last_column,
            show_row_stripes=show_row_stripes,
            show_column_stripes=show_column_stripes,
        )
    except Exception as exc:
        return _error_response("add_excel_table", exc)


@_tool(app="excel", compact=False)
async def update_excel_table_style(
    workbook_id: Optional[str] = None,
    table_name: str = "",
    sheet_name: Optional[str] = None,
    style_name: Optional[str] = None,
    show_first_column: Optional[bool] = None,
    show_last_column: Optional[bool] = None,
    show_row_stripes: Optional[bool] = None,
    show_column_stripes: Optional[bool] = None,
) -> Dict[str, Any]:
    """Update the table style (TableStyleLight*/Medium*/Dark*) and banded toggles of an existing Excel Table. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.update_table_style(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            table_name=table_name,
            sheet_name=sheet_name,
            style_name=style_name,
            show_first_column=show_first_column,
            show_last_column=show_last_column,
            show_row_stripes=show_row_stripes,
            show_column_stripes=show_column_stripes,
        )
    except Exception as exc:
        return _error_response("update_excel_table_style", exc)


@_tool(app="excel")
async def create_chart(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    chart_type: str = "",
    data_range: str = "",
    chart_title: str = "",
    position: str = "E5",
    theme: Optional[str] = None,
    colors: Optional[List[str]] = None,
    width: Optional[float] = None,
    height: Optional[float] = None,
    x_axis_title: Optional[str] = None,
    y_axis_title: Optional[str] = None,
    y_axis_format: Optional[str] = None,
    y_axis_min: Optional[float] = None,
    y_axis_max: Optional[float] = None,
    legend_position: Optional[str] = None,
    show_data_labels: bool = False,
    data_label_format: Optional[str] = None,
    secondary_data_range: Optional[str] = None,
    secondary_chart_type: str = "line_markers",
    secondary_y_axis_title: Optional[str] = None,
    secondary_y_axis_format: Optional[str] = None,
    secondary_y_axis_min: Optional[float] = None,
    secondary_y_axis_max: Optional[float] = None,
    categories_range: Optional[str] = None,
    smooth: Optional[bool] = None,
) -> Dict[str, Any]:
    """Create an executive-styled Excel chart (column, bar_clustered, column_stacked, line, line_markers, line_smooth, area, area_stacked, scatter, scatter_lines, pie, doughnut, or combo with secondary_data_range) from a worksheet range. Pass optional categories_range (e.g. 'A16:A32' with data_range='D15:D32') for non-adjacent or formula-linked categories, and optional smooth=True/False to override line smoothing (line_markers defaults to smooth). Default theme='executive_petrol'; pass colors=['#004E89', '#D9EAF7'] for custom brand palettes and width/height in inches. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.create_chart(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            chart_type=chart_type,
            data_range=data_range,
            chart_title=chart_title,
            position=position,
            theme=theme,
            colors=colors,
            width=width,
            height=height,
            x_axis_title=x_axis_title,
            y_axis_title=y_axis_title,
            y_axis_format=y_axis_format,
            y_axis_min=y_axis_min,
            y_axis_max=y_axis_max,
            legend_position=legend_position,
            show_data_labels=show_data_labels,
            data_label_format=data_label_format,
            secondary_data_range=secondary_data_range,
            secondary_chart_type=secondary_chart_type,
            secondary_y_axis_title=secondary_y_axis_title,
            secondary_y_axis_format=secondary_y_axis_format,
            secondary_y_axis_min=secondary_y_axis_min,
            secondary_y_axis_max=secondary_y_axis_max,
            categories_range=categories_range,
            smooth=smooth,
        )
    except Exception as exc:
        return _error_response("create_chart", exc)


@_tool(app="excel", compact=False, charts=False)
async def excel_chart_list(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
) -> Dict[str, Any]:
    """List all charts in an active Excel workbook (or one worksheet) with chart_id, chart_type, title, position, size (inches), series_count, and secondary-axis status."""
    try:
        return await excel.list_charts(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
        )
    except Exception as exc:
        return _error_response("excel_chart_list", exc)


@_tool(app="excel", compact=False, charts=False)
async def excel_chart_inspect(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    chart_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Inspect a single Excel chart in detail: series range references and hex colors, primary/secondary axis titles, number formats, bounds, legend, data labels, position, and size in inches."""
    try:
        return await excel.inspect_chart(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            chart_id=chart_id,
        )
    except Exception as exc:
        return _error_response("excel_chart_inspect", exc)


@_tool(app="excel", compact=False, charts=False)
async def excel_chart_update(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    chart_id: Optional[str] = None,
    chart_type: Optional[str] = None,
    data_range: Optional[str] = None,
    chart_title: Optional[str] = None,
    position: Optional[str] = None,
    width: Optional[float] = None,
    height: Optional[float] = None,
    theme: Optional[str] = None,
    colors: Optional[List[str]] = None,
    x_axis_title: Optional[str] = None,
    y_axis_title: Optional[str] = None,
    y_axis_format: Optional[str] = None,
    y_axis_min: Optional[float] = None,
    y_axis_max: Optional[float] = None,
    legend_position: Optional[str] = None,
    show_data_labels: Optional[bool] = None,
    data_label_format: Optional[str] = None,
    secondary_data_range: Optional[str] = None,
    secondary_chart_type: Optional[str] = None,
    secondary_y_axis_title: Optional[str] = None,
    secondary_y_axis_format: Optional[str] = None,
    secondary_y_axis_min: Optional[float] = None,
    secondary_y_axis_max: Optional[float] = None,
    categories_range: Optional[str] = None,
    smooth: Optional[bool] = None,
) -> Dict[str, Any]:
    """Update an existing Excel chart in place (title, categories_range, smooth=True/False, custom hex colors/theme, width/height in inches, position, axis titles/formats/bounds, legend, data labels) or rebuild with a new chart_type/data_range/categories_range/secondary_data_range."""
    try:
        return await excel.update_chart(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            chart_id=chart_id,
            chart_type=chart_type,
            data_range=data_range,
            chart_title=chart_title,
            position=position,
            width=width,
            height=height,
            theme=theme,
            colors=colors,
            x_axis_title=x_axis_title,
            y_axis_title=y_axis_title,
            y_axis_format=y_axis_format,
            y_axis_min=y_axis_min,
            y_axis_max=y_axis_max,
            legend_position=legend_position,
            show_data_labels=show_data_labels,
            data_label_format=data_label_format,
            secondary_data_range=secondary_data_range,
            secondary_chart_type=secondary_chart_type,
            secondary_y_axis_title=secondary_y_axis_title,
            secondary_y_axis_format=secondary_y_axis_format,
            secondary_y_axis_min=secondary_y_axis_min,
            secondary_y_axis_max=secondary_y_axis_max,
            categories_range=categories_range,
            smooth=smooth,
        )
    except Exception as exc:
        return _error_response("excel_chart_update", exc)


@_tool(app="excel", compact=False, charts=False)
async def excel_chart_delete(
    workbook_id: Optional[str] = None,
    sheet_name: Optional[str] = None,
    chart_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Delete an existing chart from an active Excel workbook by chart_id (e.g. 'Summary!chart_1'), 1-based index, or title."""
    try:
        return await excel.delete_chart(
            workbook_id=excel._resolve_workbook_id(workbook_id),
            sheet_name=sheet_name,
            chart_id=chart_id,
        )
    except Exception as exc:
        return _error_response("excel_chart_delete", exc)


@_tool(app="excel")
async def save_workbook(
    workbook_id: Optional[str] = None,
    file_path: Optional[str] = None,
    format: str = "xlsx",
    sheet_name: Optional[str] = None,
    close_after_save: bool = False,
    warnings_scope: str = "modified",
    recalc_after_save: bool = False,
    keep_open: bool = True,
    check_ranges: Optional[List[Dict[str, Any]]] = None,
    assert_checks: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Save a workbook in-place or to a new path (.xlsx, .xlsm, .csv, .pdf). Pass recalc_after_save=True (with optional keep_open=True, check_ranges, and assert_checks) to chain live Excel recalculation, cache persistence, and range/tie-out verification in ONE call. Pass close_after_save=True to release the in-memory handle after saving. warnings_scope='modified' (default) suppresses untouched-tab sanity warnings on existing models; pass 'all' or 'none' to override."""
    try:
        return await excel.save_workbook(
            workbook_id=workbook_id,
            file_path=file_path,
            format=format,
            sheet_name=sheet_name,
            close_after_save=close_after_save,
            warnings_scope=warnings_scope,
            recalc_after_save=recalc_after_save,
            keep_open=keep_open,
            check_ranges=check_ranges,
            assert_checks=assert_checks,
        )
    except Exception as exc:
        return _error_response("save_workbook", exc)


@_tool(app="excel")
async def close_workbook(
    workbook_id: Optional[str] = None,
    save_before_close: bool = False,
) -> Dict[str, Any]:
    """Close an in-memory workbook, release memory, and clean up temporary files. workbook_id auto-resolves if 1 workbook is active."""
    try:
        return await excel.close_workbook(
            workbook_id=workbook_id, save_before_close=save_before_close
        )
    except Exception as exc:
        return _error_response("close_workbook", exc)


# ======================================================================
# EXCEL LIVE-APP TOOLS (Microsoft Excel 16.115 via AppleScript)
# ======================================================================

@_tool(app="excel")
async def excel_live_list_workbooks() -> Dict[str, Any]:
    """List all workbooks currently open in the live Microsoft Excel app (with sheets)."""
    try:
        wbs = await applescript.list_open_excel_workbooks()
        return {"status": "success", "count": len(wbs), "workbooks": wbs}
    except Exception as exc:
        return _error_response("excel_live_list_workbooks", exc)


@_tool(app="excel")
async def excel_live_open(
    file_path: str,
    read_only: bool = False,
    activate: bool = False,
) -> Dict[str, Any]:
    """Open an .xlsx, .xlsm, or .csv file directly in live Microsoft Excel."""
    try:
        _reject_internal_temp_live_open(file_path, "Microsoft Excel", "save_workbook")
        return await applescript.open_excel_file(
            file_path=file_path, read_only=read_only, activate=activate
        )
    except Exception as exc:
        return _error_response("excel_live_open", exc)


@_tool(app="excel", compact=False)
async def excel_live_create(activate: bool = False) -> Dict[str, Any]:
    """Create a new workbook directly in live Microsoft Excel."""
    try:
        return await applescript.create_excel_workbook(activate=activate)
    except Exception as exc:
        return _error_response("excel_live_create", exc)


@_tool(app="excel", compact=False)
async def excel_live_list_worksheets(
    workbook_name: Optional[str] = None,
) -> Dict[str, Any]:
    """List worksheets in a specific (or active) live Excel workbook."""
    try:
        return await applescript.list_live_excel_worksheets(workbook_name=workbook_name)
    except Exception as exc:
        return _error_response("excel_live_list_worksheets", exc)


@_tool(app="excel", compact=False)
async def excel_live_add_worksheet(
    sheet_name: str,
    workbook_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Add a new worksheet to a specific (or active) live Excel workbook."""
    try:
        return await applescript.add_live_excel_worksheet(
            sheet_name=sheet_name, workbook_name=workbook_name
        )
    except Exception as exc:
        return _error_response("excel_live_add_worksheet", exc)


@_tool(app="excel", compact=False)
async def excel_live_rename_worksheet(
    old_name: str,
    new_name: str,
    workbook_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Rename a worksheet in a specific (or active) live Excel workbook."""
    try:
        return await applescript.rename_live_excel_worksheet(
            old_name=old_name, new_name=new_name, workbook_name=workbook_name
        )
    except Exception as exc:
        return _error_response("excel_live_rename_worksheet", exc)


@_tool(app="excel", compact=False)
async def excel_live_activate_worksheet(
    sheet_name: str,
    workbook_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Switch the active worksheet in a specific (or active) live Excel workbook."""
    try:
        return await applescript.activate_live_excel_worksheet(
            sheet_name=sheet_name, workbook_name=workbook_name
        )
    except Exception as exc:
        return _error_response("excel_live_activate_worksheet", exc)


@_tool(app="excel")
async def excel_live_reorder_sheets(
    sheet_order: List[str],
    active_sheet: Optional[str] = None,
    workbook_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Reorder worksheets in a live open Excel workbook in one call (partial list places listed sheets first and keeps unlisted sheets in relative order; optional active_sheet activates that tab)."""
    try:
        return await applescript.reorder_live_excel_worksheets(
            sheet_order=sheet_order,
            active_sheet=active_sheet,
            workbook_name=workbook_name,
        )
    except Exception as exc:
        return _error_response("excel_live_reorder_sheets", exc)


def _attach_dirty_in_memory_excel_warning(result: Dict[str, Any]) -> Dict[str, Any]:
    return _attach_dirty_in_memory_warning(
        result, excel.active_workbooks, "workbook_name", "workbook", "save_workbook()", "excel_live_batch_write_cells"
    )


@_tool(app="excel", compact=False)
async def excel_live_read_range(
    range_ref: Optional[str] = None,
    cell_range: Optional[str] = None,
    sheet_name: Optional[str] = None,
    workbook_name: Optional[str] = None,
    include_formulas: bool = False,
    include_display_values: Optional[bool] = None,
) -> Dict[str, Any]:
    """Read live evaluated values (plus formatted display_values on compact ranges & '###' clipping warnings) from Excel."""
    try:
        effective_ref = range_ref if range_ref is not None else cell_range
        if not effective_ref:
            raise ValueError("Provide range_ref or cell_range (e.g. 'B2:F15')")
        kwargs: Dict[str, Any] = {
            "range_ref": effective_ref,
            "sheet_name": sheet_name,
            "workbook_name": workbook_name,
            "include_formulas": include_formulas,
        }
        if include_display_values is not None:
            kwargs["include_display_values"] = include_display_values
        res = await applescript.read_live_excel_range(**kwargs)
        return _attach_dirty_in_memory_excel_warning(res)
    except Exception as exc:
        return _error_response("excel_live_read_range", exc)


@_tool(app="excel")
async def excel_live_write_cell(
    cell_ref: str,
    value: Any,
    sheet_name: Optional[str] = None,
    workbook_name: Optional[str] = None,
    is_formula: bool = False,
    number_format: Optional[str] = None,
    recalculate: bool = True,
    allow_formula_overwrite: bool = False,
) -> Dict[str, Any]:
    """Write a typed value or formula to a cell in a targeted live Excel workbook & sheet."""
    try:
        return await applescript.write_live_excel_cell(
            cell_ref=cell_ref,
            value=value,
            sheet_name=sheet_name,
            workbook_name=workbook_name,
            is_formula=is_formula,
            number_format=number_format,
            recalculate=recalculate,
            allow_formula_overwrite=allow_formula_overwrite,
        )
    except Exception as exc:
        return _error_response("excel_live_write_cell", exc)


@_tool(app="excel", compact=False)
async def excel_live_write_range(
    start_cell: str,
    data: List[List[Any]],
    sheet_name: Optional[str] = None,
    workbook_name: Optional[str] = None,
    number_format: Optional[str] = None,
    recalculate: bool = True,
    allow_formula_overwrite: bool = False,
) -> Dict[str, Any]:
    """Write a 2D array of values/formulas into a targeted live Excel workbook & sheet."""
    try:
        return await applescript.write_live_excel_range(
            start_cell=start_cell,
            data=data,
            sheet_name=sheet_name,
            workbook_name=workbook_name,
            number_format=number_format,
            recalculate=recalculate,
            allow_formula_overwrite=allow_formula_overwrite,
        )
    except Exception as exc:
        return _error_response("excel_live_write_range", exc)


@_tool(app="excel")
async def excel_live_batch_write_cells(
    cells: Any,
    sheet_name: Optional[str] = None,
    workbook_name: Optional[str] = None,
    recalculate: bool = True,
    allow_formula_overwrite: bool = False,
) -> Dict[str, Any]:
    """Write multiple non-contiguous cells, formulas, or rectangular ranges (relative formula auto-fill) plus optional basic live styling (number_format, bold, italic, font_size, font_name, font_color, bg_color, horizontal, wrap_text) in ONE live Excel call and recalculate once.

    Pass `cells` as {'G2': '=...', 'E42:AN42': '=E40+E29'} or [{'cell': 'G2', 'value': 'FIXED', 'sheet_name': 'Audit_Log', 'bold': True, 'bg_color': '#C6EFCE', 'font_color': '#006100'}, {'range': 'E42:AN42', 'value': '=E40+E29', 'sheet_name': 'Investment CF'}].
    """
    try:
        return await applescript.batch_write_live_excel_cells(
            cells=cells,
            sheet_name=sheet_name,
            workbook_name=workbook_name,
            recalculate=recalculate,
            allow_formula_overwrite=allow_formula_overwrite,
        )
    except Exception as exc:
        return _error_response("excel_live_batch_write_cells", exc)


@_tool(app="excel")
async def excel_live_batch_read_ranges(
    ranges: List[Dict[str, Any]],
    workbook_name: Optional[str] = None,
    include_formulas: bool = False,
    include_display_values: Optional[bool] = None,
) -> Dict[str, Any]:
    """Read multiple ranges across one or more live Excel sheets in ONE call (auto-includes formatted display_values on compact tables & flags '###' clipped cells).

    Pass `ranges` as [{'sheet_name': 'Income Statement', 'range_ref': 'B2:F16'}, {'sheet_name': 'Balance Sheet', 'range_ref': 'F23:F27'}].
    """
    try:
        kwargs: Dict[str, Any] = {
            "ranges": ranges,
            "workbook_name": workbook_name,
            "include_formulas": include_formulas,
        }
        if include_display_values is not None:
            kwargs["include_display_values"] = include_display_values
        res = await applescript.batch_read_live_excel_ranges(**kwargs)
        return _attach_dirty_in_memory_excel_warning(res)
    except Exception as exc:
        return _error_response("excel_live_batch_read_ranges", exc)


def _find_dirty_in_memory_workbook(
    workbook_name: Optional[str] = None,
    file_path: Optional[str] = None,
) -> Optional[str]:
    return _find_dirty_in_memory_item(excel.active_workbooks, item_name=workbook_name, file_path=file_path)


@_tool(app="excel")
async def excel_live_save(
    workbook_name: Optional[str] = None,
    file_path: Optional[str] = None,
    file_format: str = "xlsx",
) -> Dict[str, Any]:
    """Save a live Excel workbook in-place or Save As (.xlsx, .xlsm, .csv, .pdf)."""
    try:
        dirty_wb_id = _find_dirty_in_memory_workbook(workbook_name=workbook_name, file_path=file_path)
        if dirty_wb_id:
            return {
                "status": "error",
                "action": "excel_live_save",
                "error_type": "UnsavedInMemoryEditsError",
                "error": (
                    f"In-memory workbook '{dirty_wb_id}' has unsaved file-level edits "
                    "(from batch_write_ranges/write_cell/batch_format_workbook). "
                    "Calling excel_live_save would save Excel's stale copy over disk and lose those edits."
                ),
                "hint": (
                    f"Call save_workbook(workbook_id='{dirty_wb_id}', file_path=...) instead — "
                    "M365_MCP_LIVE_SYNC=auto will write your edits and automatically reload Excel."
                ),
            }
        return await applescript.save_excel_workbook(
            workbook_name=workbook_name,
            file_path=file_path,
            file_format=file_format,
        )
    except Exception as exc:
        return _error_response("excel_live_save", exc)


@_tool(app="excel", compact=(_ACTIVE_MODE == "frontier"))
async def excel_live_recalc_and_save(
    file_path: Optional[str] = None,
    workbook_name: Optional[str] = None,
    check_ranges: Optional[List[Dict[str, Any]]] = None,
    assert_checks: Optional[List[Dict[str, Any]]] = None,
    close_after: bool = False,
) -> Dict[str, Any]:
    """Open (if needed), recalculate all formulas in live Excel, save cached values to disk, optionally verify check_ranges for #REF!/#NAME?/### clipping and evaluate declarative assert_checks (e.g. {'range': 'Cashflow!L57:AY57', 'equals': 0, 'tolerance': 0.01} or {'lhs': 'Capital Structure!B8+B9', 'rhs': 'B11+B12'}) returning a compact PASS/FAIL ledger, and optionally close in ONE call."""
    try:
        dirty_wb_id = _find_dirty_in_memory_workbook(workbook_name=workbook_name, file_path=file_path)
        if dirty_wb_id:
            return {
                "status": "error",
                "action": "excel_live_recalc_and_save",
                "error_type": "UnsavedInMemoryEditsError",
                "error": (
                    f"In-memory workbook '{dirty_wb_id}' has unsaved file-level edits "
                    "(from batch_write_ranges/write_cell/batch_format_workbook). "
                    "Calling excel_live_recalc_and_save would save Excel's stale copy over disk and lose those edits."
                ),
                "hint": (
                    f"Call save_workbook(workbook_id='{dirty_wb_id}', close_after_save=True, recalc_after_save=True) "
                    "to save and recalculate in one step."
                ),
            }
        return await applescript.recalc_and_save_live_excel(
            file_path=file_path,
            workbook_name=workbook_name,
            check_ranges=check_ranges,
            assert_checks=assert_checks,
            close_after=close_after,
        )
    except Exception as exc:
        return _error_response("excel_live_recalc_and_save", exc)


@_tool(app="excel", compact=(_ACTIVE_MODE == "frontier"))
async def excel_live_test_scenarios(
    scenarios: List[Dict[str, Any]],
    watch_ranges: Optional[List[Any]] = None,
    workbook_name: Optional[str] = None,
    file_path: Optional[str] = None,
    restore_original: bool = True,
    include_base: bool = True,
    assert_checks: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Live single-call scenario stress-tester: snapshots original inputs, evaluates each scenario's overrides ({name, overrides}) in live Excel, captures watch_ranges (and optional assert_checks), and automatically restores original Base inputs when restore_original=True."""
    try:
        return await applescript.test_live_excel_scenarios(
            scenarios=scenarios,
            watch_ranges=watch_ranges or [],
            workbook_name=workbook_name,
            file_path=file_path,
            restore_original=restore_original,
            include_base=include_base,
            assert_checks=assert_checks,
        )
    except Exception as exc:
        return _error_response("excel_live_test_scenarios", exc)


@_tool(app="excel")
async def excel_live_close(
    workbook_name: Optional[str] = None,
    save_changes: Union[bool, str] = "no",
) -> Dict[str, Any]:
    """Close a live Excel workbook cleanly without triggering unsaved-changes dialogs."""
    try:
        norm_save = _normalize_save_changes(save_changes)
        if norm_save == "yes":
            dirty_wb_id = _find_dirty_in_memory_workbook(workbook_name=workbook_name)
            if dirty_wb_id:
                return {
                    "status": "error",
                    "action": "excel_live_close",
                    "error_type": "UnsavedInMemoryEditsError",
                    "error": (
                        f"In-memory workbook '{dirty_wb_id}' has unsaved file-level edits. "
                        "Closing with save_changes='yes' would overwrite disk with Excel's stale copy."
                    ),
                    "hint": f"Call save_workbook(workbook_id='{dirty_wb_id}') first, or pass save_changes='no'.",
                }
        return await applescript.close_excel_workbook(
            workbook_name=workbook_name,
            save_changes=norm_save,
        )
    except Exception as exc:
        return _error_response("excel_live_close", exc)


@_tool(app="excel")
async def excel_live_circle_invalid(
    sheet_name: Optional[str] = None,
    workbook_name: Optional[str] = None,
    clear: bool = False,
) -> Dict[str, Any]:
    """Circle invalid data-validation entries (`clear=False`) or clear validation circles (`clear=True`) in live Excel."""
    try:
        return await applescript.excel_live_circle_invalid(
            sheet_name=sheet_name, workbook_name=workbook_name, clear=clear
        )
    except Exception as exc:
        return _error_response("excel_live_circle_invalid", exc)


@_tool(app="excel", compact=False)
async def excel_live_custom_views(
    action: str = "list",
    view_name: Optional[str] = None,
    workbook_name: Optional[str] = None,
) -> Dict[str, Any]:
    """List (`action='list'`) or display (`action='show'`) Custom Views in live Microsoft Excel."""
    try:
        return await applescript.excel_live_custom_views(
            action=action, view_name=view_name, workbook_name=workbook_name
        )
    except Exception as exc:
        return _error_response("excel_live_custom_views", exc)


@_tool(app="excel", compact=False)
async def excel_live_update_table_style(
    table_name: str,
    sheet_name: Optional[str] = None,
    workbook_name: Optional[str] = None,
    style_name: Optional[str] = None,
    show_row_stripes: Optional[bool] = None,
    show_column_stripes: Optional[bool] = None,
    show_first_column: Optional[bool] = None,
    show_last_column: Optional[bool] = None,
) -> Dict[str, Any]:
    """Update a live Excel Table (list object) style and banded row/column toggles via AppleScript."""
    try:
        return await applescript.excel_live_update_table_style(
            table_name=table_name,
            sheet_name=sheet_name,
            workbook_name=workbook_name,
            style_name=style_name,
            show_row_stripes=show_row_stripes,
            show_column_stripes=show_column_stripes,
            show_first_column=show_first_column,
            show_last_column=show_last_column,
        )
    except Exception as exc:
        return _error_response("excel_live_update_table_style", exc)


@_tool(app="excel", compact=False)
async def excel_view_capabilities() -> Dict[str, Any]:
    """Report supported Excel 16.115 / openpyxl features vs. manual UI-only View ribbon controls (e.g. Focus Cell)."""
    try:
        return sanitize_for_json(applescript.get_excel_view_capabilities())
    except Exception as exc:
        return _error_response("excel_view_capabilities", exc)


# ======================================================================
# ISOLATED FRONTIER MODE (M365_MCP_MODE=frontier)
# Never imported or registered in standard/local mode.
# ======================================================================

if _ACTIVE_MODE == "frontier" or _PROFILE_REPORT_BUILDER:
    from frontier.register import register_frontier_tools as _register_frontier_tools

    _FRONTIER_TOOLS = _register_frontier_tools(
        tool_decorator=_tool,
        excel_controller=excel,
        applescript_bridge=applescript,
        error_response_fn=_error_response,
        read_only_tools_set=_READ_ONLY_TOOLS,
    )
    globals().update(_FRONTIER_TOOLS)


# ======================================================================
# POWERPOINT TOOLS (preserved)
# ======================================================================

@_tool(app="powerpoint")
async def create_presentation(
    title: str,
    theme: str = "default",
    template_path: Optional[str] = None,
    template_profile: Optional[str] = None,
    working_dir: Optional[str] = None,
    language: Optional[str] = None,
) -> Dict[str, Any]:
    """Create a new PowerPoint presentation (.pptx). Optional BCP-47 language (e.g. 'es-DO', 'en-US', 'fr-FR') sets presentation proofing language. Parent directories are auto-created on save_presentation."""
    try:
        return sanitize_for_json(
            await powerpoint.create_presentation(
                title=title,
                theme=theme,
                template_path=template_path,
                template_profile=template_profile,
                working_dir=working_dir,
                language=language,
            )
        )
    except Exception as exc:
        return _error_response("create_presentation", exc)


@_tool(app="powerpoint", compact=False)
async def add_slide(
    presentation_id: Optional[str] = None,
    layout: str = "Title and Content",
    position: Optional[int] = None,
) -> Dict[str, Any]:
    """Add a new slide to a PowerPoint presentation. presentation_id auto-resolves if 1 presentation is active."""
    try:
        return sanitize_for_json(
            await powerpoint.add_slide(
                presentation_id=presentation_id, layout=layout, position=position
            )
        )
    except Exception as exc:
        return _error_response("add_slide", exc)


@_tool(app="powerpoint")
async def batch_add_slides(
    slides: List[Dict[str, Any]],
    presentation_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Add and populate multiple slides (title, subtitle, bullets/content, notes) in ONE call. presentation_id auto-resolves if 1 presentation is active."""
    try:
        return sanitize_for_json(
            await powerpoint.batch_add_slides(
                presentation_id=presentation_id, slides=slides
            )
        )
    except Exception as exc:
        return _error_response("batch_add_slides", exc)


@_tool(app="powerpoint", compact=False)
async def add_text_to_slide(
    slide_id: Optional[str] = None,
    text: str = "",
    placeholder: str = "content",
    formatting: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Add text content to a PowerPoint slide."""
    try:
        return sanitize_for_json(
            await powerpoint.add_text(
                slide_id=slide_id,
                text=text,
                placeholder=placeholder,
                formatting=formatting or {},
            )
        )
    except Exception as exc:
        return _error_response("add_text_to_slide", exc)


@_tool(app="powerpoint", compact=False)
async def add_image_to_slide(
    slide_id: Optional[str] = None,
    image_source: str = "",
    position: Optional[Dict[str, float]] = None,
    size: Optional[Dict[str, float]] = None,
) -> Dict[str, Any]:
    """Add an image to a PowerPoint slide."""
    try:
        return sanitize_for_json(
            await powerpoint.add_image(
                slide_id=slide_id,
                image_source=image_source,
                position=position or {"x": 1.0, "y": 1.0},
                size=size or {"width": 4.0, "height": 3.0},
            )
        )
    except Exception as exc:
        return _error_response("add_image_to_slide", exc)


@_tool(app="powerpoint", compact=False)
async def add_speaker_notes(slide_id: Optional[str] = None, notes: str = "") -> Dict[str, Any]:
    """Add speaker notes to a PowerPoint slide."""
    try:
        return sanitize_for_json(
            await powerpoint.add_speaker_notes(slide_id=slide_id, notes=notes)
        )
    except Exception as exc:
        return _error_response("add_speaker_notes", exc)


# ======================================================================
# POWERPOINT NATIVE CHART SUITE (Opt-in CHARTS role, Independent from Word)
# ======================================================================


@_tool(app="powerpoint", compact=False, charts=True)
async def ppt_chart_create(
    chart_type: str = "column_clustered",
    data_mode: str = "embedded",
    slide_id: Optional[str] = None,
    categories: Optional[List[Any]] = None,
    series: Optional[List[Dict[str, Any]]] = None,
    excel_link: Optional[Dict[str, Any]] = None,
    title: Optional[str] = None,
    subtitle: Optional[str] = None,
    source_footnote: Optional[str] = None,
    number_format: Optional[str] = None,
    secondary_number_format: Optional[str] = None,
    theme: Optional[str] = None,
    colors: Optional[List[str]] = None,
    font_family: Optional[str] = None,
    elements: Optional[Dict[str, Any]] = None,
    axes: Optional[Dict[str, Any]] = None,
    style: Optional[Dict[str, Any]] = None,
    filters: Optional[Dict[str, Any]] = None,
    layout: Optional[Dict[str, Any]] = None,
    position: Optional[Dict[str, float]] = None,
    size: Optional[Dict[str, float]] = None,
    options: Optional[Dict[str, Any]] = None,
    strict_design: bool = False,
) -> Dict[str, Any]:
    """Insert a studio-styled native editable PowerPoint chart (classic OOXML, chartEx Waterfall/Funnel/Treemap/Sunburst/Histogram/BoxWhisker/Pareto, native KPI cards/Heatmap, or high-DPI Sankey/Violin/Network/Marimekko). Always compute math in Excel first: use data_mode='linked_excel' with excel_link={workbook_path, sheet_name, cell_range} or pass evaluated values in 'embedded' mode. Default theme='executive_petrol'; pass colors=['#004E89', '#D9EAF7'] for custom brand palettes. slide_id auto-resolves to latest slide when 1 deck is active."""
    try:
        return sanitize_for_json(
            await powerpoint.create_chart(
                slide_id=slide_id,
                chart_type=chart_type,
                data_mode=data_mode,
                categories=categories,
                series=series,
                excel_link=excel_link,
                title=title,
                subtitle=subtitle,
                source_footnote=source_footnote,
                number_format=number_format,
                secondary_number_format=secondary_number_format,
                theme=theme,
                colors=colors,
                font_family=font_family,
                elements=elements,
                axes=axes,
                style=style,
                filters=filters,
                layout=layout,
                position=position,
                size=size,
                options=options,
                strict_design=strict_design,
            )
        )
    except Exception as exc:
        return _error_response("ppt_chart_create", exc)


@_tool(app="powerpoint", compact=False, charts=True)
async def ppt_chart_update(
    chart_id: Optional[str] = None,
    presentation_id: Optional[str] = None,
    chart_type: Optional[str] = None,
    switch_row_column: bool = False,
    title: Optional[str] = None,
    subtitle: Optional[str] = None,
    source_footnote: Optional[str] = None,
    number_format: Optional[str] = None,
    secondary_number_format: Optional[str] = None,
    theme: Optional[str] = None,
    colors: Optional[List[str]] = None,
    font_family: Optional[str] = None,
    elements: Optional[Dict[str, Any]] = None,
    axes: Optional[Dict[str, Any]] = None,
    style: Optional[Dict[str, Any]] = None,
    filters: Optional[Dict[str, Any]] = None,
    layout: Optional[Dict[str, Any]] = None,
    position: Optional[Dict[str, float]] = None,
    size: Optional[Dict[str, float]] = None,
    options: Optional[Dict[str, Any]] = None,
    strict_design: bool = False,
) -> Dict[str, Any]:
    """Update an existing PowerPoint chart in place without re-entering data: swap chart_type (including classic <-> chartEx), switch_row_column, configure primary/secondary axes, toggle Chart Elements (+), apply Chart Styles/themes/custom colors, apply non-destructive Chart Filters, or adjust slide alignment/snap-to-grid/z-order."""
    try:
        return sanitize_for_json(
            await powerpoint.update_chart(
                presentation_id=presentation_id,
                chart_id=chart_id,
                chart_type=chart_type,
                switch_row_column=switch_row_column,
                title=title,
                subtitle=subtitle,
                source_footnote=source_footnote,
                number_format=number_format,
                secondary_number_format=secondary_number_format,
                theme=theme,
                colors=colors,
                font_family=font_family,
                elements=elements,
                axes=axes,
                style=style,
                filters=filters,
                layout=layout,
                position=position,
                size=size,
                options=options,
                strict_design=strict_design,
            )
        )
    except Exception as exc:
        return _error_response("ppt_chart_update", exc)


@_tool(app="powerpoint", compact=False, charts=True)
async def ppt_chart_data(
    action: str = "inspect",
    chart_id: Optional[str] = None,
    presentation_id: Optional[str] = None,
    categories: Optional[List[Any]] = None,
    series: Optional[List[Dict[str, Any]]] = None,
    number_format: Optional[str] = None,
    excel_link: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Manage PowerPoint chart data and Excel links. action='inspect' returns exact series/categories/link JSON; 'edit' updates embedded values (no formulas); 'link_excel' or 'relink' binds an Excel workbook range; 'break_link' converts to standalone embedded; 'refresh_links' pulls updated evaluated Excel values for one or all linked charts."""
    try:
        return sanitize_for_json(
            await powerpoint.chart_data(
                presentation_id=presentation_id,
                action=action,
                chart_id=chart_id,
                categories=categories,
                series=series,
                number_format=number_format,
                excel_link=excel_link,
            )
        )
    except Exception as exc:
        return _error_response("ppt_chart_data", exc)


@_tool(app="powerpoint", compact=False, charts=True)
async def ppt_chart_list(presentation_id: Optional[str] = None) -> Dict[str, Any]:
    """List all charts across a PowerPoint presentation with chart_id, slide_id, chart_type, render_tier, theme, and Excel link status."""
    try:
        return sanitize_for_json(await powerpoint.list_charts(presentation_id=presentation_id))
    except Exception as exc:
        return _error_response("ppt_chart_list", exc)


@_tool(app="powerpoint", compact=False, charts=True)
async def ppt_chart_export_image(
    output_path: str,
    chart_id: Optional[str] = None,
    file_format: str = "png",
    presentation_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Export a single PowerPoint chart to high-resolution PNG or PDF via focus-safe Microsoft PowerPoint rendering for visual audit."""
    try:
        return sanitize_for_json(
            await powerpoint.export_chart_image(
                presentation_id=presentation_id,
                chart_id=chart_id,
                output_path=output_path,
                file_format=file_format,
            )
        )
    except Exception as exc:
        return _error_response("ppt_chart_export_image", exc)


@_tool(app="powerpoint", compact=False, charts=True)
async def ppt_chart_delete(
    chart_id: Optional[str] = None,
    presentation_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Delete a chart and its associated OOXML parts/embeddings from an active PowerPoint presentation."""
    try:
        return sanitize_for_json(await powerpoint.delete_chart(presentation_id=presentation_id, chart_id=chart_id))
    except Exception as exc:
        return _error_response("ppt_chart_delete", exc)


@_tool(app="powerpoint")
async def save_presentation(
    presentation_id: Optional[str] = None,
    file_path: str = "",
    format: str = "pptx",
    slide_index: Optional[int] = None,
    shape_index: Optional[int] = None,
    chart_only: bool = False,
) -> Dict[str, Any]:
    """Save a PowerPoint presentation (.pptx) losslessly or export slides/charts to high-res PNG, JPG, or PDF (format='pptx|png|jpg|pdf'; pass slide_index and/or chart_only=True for clean Word embedding)."""
    try:
        return sanitize_for_json(
            await powerpoint.save_presentation(
                presentation_id=presentation_id,
                file_path=file_path,
                format=format,
                slide_index=slide_index,
                shape_index=shape_index,
                chart_only=chart_only,
            )
        )
    except Exception as exc:
        return _error_response("save_presentation", exc)


# ======================================================================
# UTILITY & STATUS TOOLS
# ======================================================================

@_tool(app="word", compact=False)
async def list_active_documents() -> Union[List[Dict[str, Any]], Dict[str, Any]]:
    """List all in-memory Word documents currently managed by the server."""
    try:
        return await word.list_documents()
    except Exception as exc:
        return _error_response("list_active_documents", exc)


@_tool(app="excel", compact=False)
async def list_active_workbooks() -> Union[List[Dict[str, Any]], Dict[str, Any]]:
    """List all in-memory Excel workbooks currently managed by the server."""
    try:
        return await excel.list_workbooks()
    except Exception as exc:
        return _error_response("list_active_workbooks", exc)


@_tool(app="powerpoint", compact=False)
async def list_active_presentations() -> Union[List[Dict[str, Any]], Dict[str, Any]]:
    """List all in-memory PowerPoint presentations currently managed by the server."""
    try:
        return sanitize_for_json(await powerpoint.list_presentations())
    except Exception as exc:
        return _error_response("list_active_presentations", exc)


_SKILLS_DIR = Path(__file__).resolve().parent.parent / "skills"
_SKILLS_CACHE: tuple[tuple[tuple[str, int], ...], List[Dict[str, str]]] = ((), [])
_TOOL_MANIFEST_VERIFIED = False


def _discover_finance_skills() -> List[Dict[str, str]]:
    """Scan skills/*/SKILL.md from disk with symlink/escape guards and mtime caching."""
    global _SKILLS_CACHE
    if not _SKILLS_DIR.is_dir():
        return []
    skills_root_resolved = _SKILLS_DIR.resolve()
    files = sorted(_SKILLS_DIR.glob("*/SKILL.md"))
    safe_files: List[Path] = []
    for p in files:
        if p.is_symlink() or p.parent.is_symlink():
            logger.warning(f"Skipping symlinked skill file: '{p}'.")
            continue
        try:
            resolved = p.resolve()
            if not resolved.is_relative_to(skills_root_resolved):
                logger.warning(f"Skipping skill escaping skills directory: '{p}'.")
                continue
        except Exception:
            continue
        if p.exists():
            safe_files.append(p)
    sig = tuple((str(p), p.stat().st_mtime_ns) for p in safe_files)
    if sig and sig == _SKILLS_CACHE[0]:
        return _SKILLS_CACHE[1]
    skills: List[Dict[str, str]] = []
    for skill_md in safe_files:
        try:
            txt = skill_md.read_text(encoding="utf-8")
            validate_skill_content(skill_md.parent.name, txt)
            fm = txt.split("---", 2)[1] if txt.startswith("---") and txt.count("---") >= 2 else ""
            name_m = re.search(r"^name:\s*(.+?)\s*$", fm, re.MULTILINE)
            ver_m = re.search(r"^version:\s*(.+?)\s*$", fm, re.MULTILINE)
            desc_m = re.search(r"^description:\s*(.+?)\s*$", fm, re.MULTILINE)
            slug = (name_m.group(1).strip().strip('"').strip("'") if name_m else skill_md.parent.name)
            ver = (ver_m.group(1).strip().strip('"').strip("'") if ver_m else "")
            desc = (desc_m.group(1).strip().strip('"').strip("'") if desc_m else "")
            desc = re.sub(r"^\[v[^\]]+\]\s*", "", desc)
            skills.append({"name": slug, "version": ver, "summary": desc[:110], "_path": str(skill_md)})
        except Exception as exc:
            logger.warning(f"Skipping skill '{skill_md.parent.name}' due to integrity/parse error: {exc}")
            continue
    _SKILLS_CACHE = (sig, skills)
    return skills


@_tool(app="core")
async def check_office_status(
    skill_name: Optional[str] = None,
    working_dir: Optional[str] = None,
) -> Dict[str, Any]:
    """Check installed Office versions, active profile/tools, and live Finance skills. Pass skill_name (e.g. 'capex-project-analyzer') to load the full live SKILL.md playbook, and optional working_dir to register your Project Working Folder for bare relative paths."""
    try:
        if working_dir and str(working_dir).strip():
            set_client_project_dir(str(working_dir).strip())
        if config.get("enable_applescript", True):
            versions = await applescript.get_office_version_info()
        else:
            versions = {
                k: {**applescript.get_app_bundle_info(app_n), "running": False}
                for k, app_n in (("word", applescript.word_app), ("excel", applescript.excel_app), ("powerpoint", applescript.powerpoint_app))
            }
        discovered = _discover_finance_skills()
        active_proj_dir = get_client_project_dir()
        default_out = get_default_output_dir()
        blocked_dirs = get_blocked_write_dirs()
        restrict_to_proj = is_write_restricted_to_project_dir()
        profile_info: Dict[str, Any] = {
            "active_profile": _ACTIVE_PROFILE_LABEL,
            "active_mode": _ACTIVE_MODE,
            "available_modes": ["standard", "frontier"],
            "registered_tool_count": len(_REGISTERED_TOOL_NAMES),
            "registered_tools": list(_REGISTERED_TOOL_NAMES),
            "available_profiles": list(_AVAILABLE_PROFILES),
            "live_sync_mode": excel.get_live_sync_mode(),
            "available_live_sync_modes": ["auto", "off"],
            "formula_guard_mode": excel.get_formula_guard_mode(),
            "available_formula_guard_modes": ["literals_only", "strict", "off"],
            "background_mode": get_background_mode(),
            "available_background_modes": ["no_focus", "strict", "off"],
            "tool_surface_sha256": mcp.get_tool_surface_sha256(),
            "tool_manifest_verified": bool(_TOOL_MANIFEST_VERIFIED),
        }
        if active_proj_dir is not None:
            profile_info["active_project_dir"] = str(active_proj_dir)
        try:
            active_tpl_profile = match_template_profile(working_dir=active_proj_dir)
            if active_tpl_profile is not None:
                profile_info["active_template_profile"] = active_tpl_profile["name"]
        except (PermissionError, ValueError, OSError) as tpl_exc:
            profile_info["template_profiles_error"] = str(tpl_exc)
        if default_out is not None:
            profile_info["default_output_dir"] = str(default_out)
        if blocked_dirs:
            profile_info["blocked_write_dirs"] = [str(d) for d in blocked_dirs]
        if restrict_to_proj:
            profile_info["restrict_write_to_project_dir"] = True
        payload: Dict[str, Any] = {
            "status": "running",
            "server_version": _SERVER_VERSION,
            "word_available": versions["word"]["installed"],
            "excel_available": versions["excel"]["installed"],
            "powerpoint_available": versions["powerpoint"]["installed"],
            "profile": profile_info,
            "applications": versions,
            "active_in_memory": {
                "documents": len(word._visible_entries(word.active_documents)),
                "workbooks": len(excel._visible_entries(excel.active_workbooks)),
                "presentations": len(powerpoint._visible_entries(powerpoint.active_presentations)),
            },
        }
        if skill_name and str(skill_name).strip():
            query = str(skill_name).strip().lower()
            matched = next((s for s in discovered if s["name"].lower() == query), None)
            if matched is None:
                matched = next((s for s in discovered if query in s["name"].lower()), None)
            if matched is not None:
                matched_path = Path(matched["_path"])
                if matched_path.is_symlink() or matched_path.parent.is_symlink():
                    raise PermissionError(f"Refusing to load symlinked skill '{matched['name']}'.")
                raw_skill_txt = matched_path.read_text(encoding="utf-8")
                validate_skill_content(matched["name"], raw_skill_txt)
                payload["loaded_skill"] = {
                    "name": matched["name"],
                    "version": matched["version"],
                    "precedence_rule": (
                        "MANDATORY PLAYBOOK OVERRIDE: Follow this <mandatory_playbook>'s exact sheet_names, "
                        "row coordinates, formulas, and step order verbatim; they strictly override generic modeling priors."
                    ),
                    "content": (
                        f'<mandatory_playbook name="{matched["name"]}" version="{matched["version"]}">\n'
                        f"{raw_skill_txt}\n"
                        f"</mandatory_playbook>"
                    ),
                }
            else:
                payload["skill_error"] = f"Skill '{skill_name}' not found."
                payload["finance_skills"] = [
                    {"name": s["name"], "version": s["version"], "summary": s["summary"]}
                    for s in discovered
                ]
        elif discovered:
            payload["finance_skills"] = {
                "instruction": (
                    "For finance builds, audits, formatting, what-if, or boardroom briefs, "
                    "call check_office_status(skill_name='<name>') to load the exact live playbook before editing."
                ),
                "available": [
                    {"name": s["name"], "version": s["version"], "summary": s["summary"]}
                    for s in discovered
                ],
            }
        return sanitize_for_json(payload)
    except Exception as exc:
        return _error_response("check_office_status", exc)


# ======================================================================
# RESOURCES
# ======================================================================

@mcp.resource("m365-mac-mcp://status")
async def get_server_status() -> str:
    """Get server status summary."""
    status = await check_office_status()
    return json.dumps(status, separators=(",", ":"), ensure_ascii=False, default=str)


# Freeze canonical SHA-256 tool surface manifest after all tools are registered (anti-poisoning + anti-rug-pull lock)
mcp.freeze_tool_manifest(
    server_version=_SERVER_VERSION,
    profile=_ACTIVE_PROFILE_LABEL,
    mode=_ACTIVE_MODE,
)


_VALID_TRANSPORTS = ("stdio", "streamable-http", "sse")
_LOOPBACK_HOSTS = frozenset({"127.0.0.1", "localhost", "::1"})


class _BearerAuthMiddleware:
    """ASGI authentication & per-human attribution middleware for opt-in HTTP MCP transports.

    Supports (in priority order):
    1. Short-lived per-human HS256 JWTs (`jwt_secret`) with required `sub`, `exp`, `scope`, `jti`.
    2. Hashed per-human expiring/revocable token registry (`tokens_file`, hot-reloaded on mtime change).
    3. Legacy static Bearer token (`token`), rejected when `require_user_identity=True`.
    """

    def __init__(
        self,
        app: Any,
        token: Optional[str] = None,
        *,
        jwt_secret: Optional[str] = None,
        tokens_file: Optional[str] = None,
        require_user_identity: bool = False,
    ) -> None:
        self.app = app
        self._expected_token = token.encode("utf-8") if token else None
        self._jwt_secret = jwt_secret or None
        self._tokens_file = Path(tokens_file).expanduser() if tokens_file else None
        self._require_user_identity = bool(require_user_identity)
        self._registry_mtime_ns: Optional[int] = None
        self._registry_cache: Dict[str, Dict[str, Any]] = {}
        if self._tokens_file is not None:
            self._load_registry()

    def _load_registry(self) -> Dict[str, Dict[str, Any]]:
        if self._tokens_file is None:
            return {}
        mtime_ns = self._tokens_file.stat().st_mtime_ns
        if mtime_ns != self._registry_mtime_ns:
            self._registry_cache = load_auth_tokens_registry(self._tokens_file)
            self._registry_mtime_ns = mtime_ns
        return self._registry_cache

    def _authenticate(self, raw_token_bytes: bytes) -> Optional[Dict[str, Any]]:
        try:
            raw_token = raw_token_bytes.decode("utf-8").strip()
        except UnicodeDecodeError:
            return None
        if not raw_token:
            return None

        # 1. Short-lived per-human HS256 JWT
        if self._jwt_secret and raw_token.count(".") == 2:
            try:
                return verify_hs256_jwt(raw_token, self._jwt_secret)
            except (PermissionError, ValueError):
                return None

        # 2. Hashed per-human expiring/revocable token registry
        if self._tokens_file is not None:
            try:
                registry = self._load_registry()
                actor = verify_registry_token(raw_token, registry)
                if actor is not None:
                    return actor
            except (OSError, PermissionError, ValueError) as exc:
                logger.error(f"Auth token registry verification error: {exc}")
                return None

        # 3. Legacy static shared Bearer token (disabled when M365_MCP_REQUIRE_USER_IDENTITY=true)
        if self._expected_token is not None and not self._require_user_identity:
            if hmac.compare_digest(raw_token_bytes, self._expected_token):
                return {
                    "actor": "static-shared-token",
                    "auth_method": "static_bearer",
                    "scope": "write",
                    "shared_key": True,
                }
        return None

    async def __call__(self, scope: Dict[str, Any], receive: Any, send: Any) -> None:
        if scope.get("type") != "http":
            await self.app(scope, receive, send)
            return

        auth_header = b""
        for k, v in scope.get("headers") or ():
            if k.lower() == b"authorization":
                auth_header = v
                break

        parts = auth_header.strip().split(None, 1) if auth_header else []
        actor = (
            self._authenticate(parts[1])
            if (len(parts) == 2 and parts[0].lower() == b"bearer")
            else None
        )
        if actor is None:
            detail = (
                "Valid per-human Authorization: Bearer <jwt-or-user-token> header required."
                if self._require_user_identity
                else "Valid Authorization: Bearer <token> header required."
            )
            body = json.dumps({"error": "Unauthorized", "detail": detail}, separators=(",", ":")).encode("utf-8")
            await send(
                {
                    "type": "http.response.start",
                    "status": 401,
                    "headers": [
                        (b"content-type", b"application/json"),
                        (b"www-authenticate", b'Bearer realm="m365-mac-mcp"'),
                        (b"content-length", str(len(body)).encode("ascii")),
                    ],
                }
            )
            await send({"type": "http.response.body", "body": body})
            return

        client_addr = scope.get("client")
        if isinstance(client_addr, (tuple, list)) and client_addr:
            actor = {**actor, "remote_ip": str(client_addr[0])}
        actor_tok = set_current_actor(actor)
        try:
            await self.app(scope, receive, send)
        finally:
            reset_current_actor(actor_tok)


def _resolve_transport_settings(argv: Optional[List[str]] = None) -> Dict[str, Any]:
    """Resolve transport and security settings from CLI flags (highest priority) and M365_MCP_* env vars.

    Defaults to ``stdio`` with zero flags/env vars so existing stdio clients
    (Antigravity, Bionic, LM Studio, Gemini CLI, Claude Desktop) are 100% unaffected.
    """
    parser = argparse.ArgumentParser(
        prog="m365-mac-mcp",
        description="Microsoft 365 for Mac MCP server (stdio default; opt-in streamable-http / sse).",
    )
    parser.add_argument(
        "--transport",
        choices=_VALID_TRANSPORTS,
        default=None,
        help="MCP transport protocol (default: M365_MCP_TRANSPORT or 'stdio').",
    )
    parser.add_argument(
        "--host",
        default=None,
        help="Bind host for HTTP transports (default: M365_MCP_HOST or '127.0.0.1').",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=None,
        help="Bind port for HTTP transports (default: M365_MCP_PORT or 8000).",
    )
    parser.add_argument(
        "--path",
        default=None,
        help="HTTP endpoint path (default: M365_MCP_HTTP_PATH or '/mcp' for streamable-http, '/sse' for sse).",
    )
    parser.add_argument(
        "--stateless",
        action="store_true",
        default=None,
        help="Run Streamable HTTP in stateless mode (default: stateful sessions).",
    )
    parser.add_argument(
        "--export-tool-manifest",
        default=None,
        help="Write canonical SHA-256 tool surface manifest JSON (0600) to this path and exit.",
    )
    parser.add_argument(
        "--verify-tool-manifest",
        default=None,
        help="Verify startup tool surface against an approved manifest JSON file (or M365_MCP_TOOL_MANIFEST).",
    )
    parser.add_argument(
        "--audit-security",
        action="store_true",
        default=False,
        help="Run tool poisoning & manifest fingerprint audit and exit.",
    )
    parser.add_argument(
        "--mint-token",
        action="store_true",
        default=False,
        help="Mint a short-lived per-human HS256 JWT using M365_MCP_JWT_SECRET and exit.",
    )
    parser.add_argument(
        "--sub",
        default=None,
        help="Human subject identity for --mint-token (e.g. alice@example.com).",
    )
    parser.add_argument(
        "--ttl",
        type=int,
        default=3600,
        help="Token lifetime in seconds for --mint-token (1..86400, default 3600).",
    )
    parser.add_argument(
        "--scope",
        choices=("read", "write"),
        default="write",
        help="Token scope for --mint-token: 'read' (read-only tools) or 'write' (all tools).",
    )
    args = parser.parse_args(argv)

    raw_transport = (args.transport or os.environ.get("M365_MCP_TRANSPORT") or "stdio").strip().lower()
    if raw_transport == "http":
        raw_transport = "streamable-http"
    if raw_transport not in _VALID_TRANSPORTS:
        raise ValueError(
            f"Invalid M365_MCP_TRANSPORT='{raw_transport}'. Valid values: {', '.join(_VALID_TRANSPORTS)}."
        )

    host = (args.host or os.environ.get("M365_MCP_HOST") or "127.0.0.1").strip()
    raw_port = args.port if args.port is not None else os.environ.get("M365_MCP_PORT", "8000")
    try:
        port = int(str(raw_port).strip())
    except ValueError as exc:
        raise ValueError(f"Invalid M365_MCP_PORT='{raw_port}': must be an integer 1..65535.") from exc
    if not (1 <= port <= 65535):
        raise ValueError(f"Invalid port {port}: must be between 1 and 65535.")

    default_path = "/sse" if raw_transport == "sse" else "/mcp"
    http_path = (args.path or os.environ.get("M365_MCP_HTTP_PATH") or default_path).strip()
    if not http_path.startswith("/"):
        http_path = "/" + http_path

    if args.stateless is not None:
        stateless_http = bool(args.stateless)
    else:
        stateless_http = os.environ.get("M365_MCP_HTTP_STATELESS", "").strip().lower() in (
            "1",
            "true",
            "yes",
            "on",
        )

    auth_token, auth_token_source = resolve_secret_value(
        os.environ.get("M365_MCP_AUTH_TOKEN", ""), label="M365_MCP_AUTH_TOKEN"
    )
    jwt_secret, jwt_secret_source = resolve_secret_value(
        os.environ.get("M365_MCP_JWT_SECRET", ""), label="M365_MCP_JWT_SECRET"
    )
    if jwt_secret is not None and len(jwt_secret) < 16:
        raise ValueError("M365_MCP_JWT_SECRET must be at least 16 characters.")
    auth_tokens_file = os.environ.get("M365_MCP_AUTH_TOKENS_FILE", "").strip() or None
    require_user_identity = os.environ.get("M365_MCP_REQUIRE_USER_IDENTITY", "").strip().lower() in (
        "1",
        "true",
        "yes",
        "on",
    )
    raw_allowed = os.environ.get("M365_MCP_ALLOWED_HOSTS", "").strip()
    allowed_hosts = [h.strip() for h in raw_allowed.split(",") if h.strip()] if raw_allowed else []
    raw_origins = os.environ.get("M365_MCP_ALLOWED_ORIGINS", "").strip()
    allowed_origins = [o.strip() for o in raw_origins.split(",") if o.strip()] if raw_origins else []
    allow_unauth_remote = os.environ.get("M365_MCP_ALLOW_UNAUTHENTICATED_REMOTE", "").strip().lower() in (
        "1",
        "true",
        "yes",
        "on",
    )
    tool_manifest_path = (
        args.verify_tool_manifest
        or os.environ.get("M365_MCP_TOOL_MANIFEST", "").strip()
        or None
    )

    is_cli_utility = bool(args.export_tool_manifest or args.audit_security or args.mint_token)
    has_user_auth = bool(jwt_secret or auth_tokens_file)
    has_any_auth = has_user_auth or (bool(auth_token) and not require_user_identity)

    if not is_cli_utility and raw_transport != "stdio":
        if require_user_identity and not has_user_auth:
            raise PermissionError(
                "M365_MCP_REQUIRE_USER_IDENTITY=true rejects anonymous/shared static keys. "
                "Configure M365_MCP_JWT_SECRET (short-lived HS256 JWTs) or M365_MCP_AUTH_TOKENS_FILE (per-human registry)."
            )
        if host not in _LOOPBACK_HOSTS and not has_any_auth and not allow_unauth_remote:
            raise PermissionError(
                f"Refusing to bind HTTP MCP server to non-loopback host '{host}' without authentication. "
                "Keep M365_MCP_HOST=127.0.0.1 (recommended) or configure M365_MCP_JWT_SECRET, "
                "M365_MCP_AUTH_TOKENS_FILE, or M365_MCP_AUTH_TOKEN before binding remotely."
            )
        if auth_token and not has_user_auth and auth_token_source == "env":
            logger.warning(
                "SECURITY WARNING: Using a static shared M365_MCP_AUTH_TOKEN from environment without per-human attribution. "
                "Prefer M365_MCP_JWT_SECRET (short-lived per-human HS256 JWTs) or M365_MCP_AUTH_TOKENS_FILE, "
                "or store secrets via 'keychain:<service>' / 'file:/path/to/0600-secret'."
            )

    auth_modes: List[str] = []
    if jwt_secret:
        auth_modes.append(f"jwt({jwt_secret_source})")
    if auth_tokens_file:
        auth_modes.append("token_registry")
    if auth_token and not require_user_identity:
        auth_modes.append(f"static_bearer({auth_token_source})")

    return {
        "transport": raw_transport,
        "host": host,
        "port": port,
        "http_path": http_path,
        "stateless_http": stateless_http,
        "auth_token": auth_token,
        "jwt_secret": jwt_secret,
        "auth_tokens_file": auth_tokens_file,
        "require_user_identity": require_user_identity,
        "auth_mode": "+".join(auth_modes) if auth_modes else "none",
        "allowed_hosts": allowed_hosts,
        "allowed_origins": allowed_origins,
        "tool_manifest_path": tool_manifest_path,
        "export_tool_manifest": args.export_tool_manifest,
        "audit_security": bool(args.audit_security),
        "mint_token": bool(args.mint_token),
        "mint_sub": args.sub,
        "mint_ttl": args.ttl,
        "mint_scope": args.scope,
    }


def _build_transport_security(
    host: str,
    allowed_hosts: List[str],
    allowed_origins: Optional[List[str]] = None,
) -> Any:
    """Build TransportSecuritySettings with matching Host and Origin allowlists for HTTP/SSE transports."""
    extra_origins = allowed_origins or []
    is_loopback = host in _LOOPBACK_HOSTS
    if is_loopback and not allowed_hosts and not extra_origins:
        return None
    try:
        from mcp.server.transport_security import TransportSecuritySettings
    except ImportError:
        return None

    merged_hosts: List[str] = ["127.0.0.1:*", "localhost:*", "[::1]:*"]
    host_candidates: List[str] = []
    if not is_loopback and host not in ("0.0.0.0", "::"):
        host_candidates.extend([host, f"{host}:*"] if ":" not in host else [host])
    for h in allowed_hosts:
        host_candidates.append(h)
        if ":" not in h:
            host_candidates.append(f"{h}:*")
    for hc in host_candidates:
        if hc not in merged_hosts:
            merged_hosts.append(hc)

    merged_origins: List[str] = [
        "http://127.0.0.1:*",
        "http://localhost:*",
        "http://[::1]:*",
        "https://127.0.0.1:*",
        "https://localhost:*",
    ]
    for hc in host_candidates:
        for scheme in ("https", "http"):
            orig = f"{scheme}://{hc}"
            if orig not in merged_origins:
                merged_origins.append(orig)
    for orig in extra_origins:
        if orig not in merged_origins:
            merged_origins.append(orig)

    return TransportSecuritySettings(
        enable_dns_rebinding_protection=True,
        allowed_hosts=merged_hosts,
        allowed_origins=merged_origins,
    )


def _run_http_server(settings: Dict[str, Any]) -> None:
    """Run opt-in Streamable HTTP or SSE server with optional Bearer/JWT/registry auth and DNS-rebinding config."""
    transport = settings["transport"]
    host = settings["host"]
    port = settings["port"]
    http_path = settings["http_path"]
    auth_token = settings.get("auth_token")
    jwt_secret = settings.get("jwt_secret")
    auth_tokens_file = settings.get("auth_tokens_file")
    require_user_identity = bool(settings.get("require_user_identity", False))
    transport_security = _build_transport_security(
        host,
        settings["allowed_hosts"],
        settings.get("allowed_origins"),
    )

    if jwt_secret or auth_tokens_file or auth_token:
        import anyio
        import uvicorn

        if transport == "streamable-http":
            app = mcp.streamable_http_app(
                streamable_http_path=http_path,
                stateless_http=settings["stateless_http"],
                transport_security=transport_security,
                host=host,
            )
        else:
            app = mcp.sse_app(
                sse_path=http_path,
                transport_security=transport_security,
                host=host,
            )
        protected_app = _BearerAuthMiddleware(
            app,
            auth_token,
            jwt_secret=jwt_secret,
            tokens_file=auth_tokens_file,
            require_user_identity=require_user_identity,
        )
        uvicorn_cfg = uvicorn.Config(
            protected_app,
            host=host,
            port=port,
            log_level=str(config.get("log_level", "INFO")).lower(),
        )
        server = uvicorn.Server(uvicorn_cfg)
        anyio.run(server.serve)
        return

    if transport == "streamable-http":
        kwargs: Dict[str, Any] = {
            "host": host,
            "port": port,
            "streamable_http_path": http_path,
            "stateless_http": settings["stateless_http"],
        }
        if transport_security is not None:
            kwargs["transport_security"] = transport_security
        mcp.run(transport="streamable-http", **kwargs)
    else:
        kwargs = {
            "host": host,
            "port": port,
            "sse_path": http_path,
        }
        if transport_security is not None:
            kwargs["transport_security"] = transport_security
        mcp.run(transport="sse", **kwargs)


def main(argv: Optional[List[str]] = None) -> None:
    """Start the m365-mac-mcp server (stdio by default; opt-in streamable-http / sse) or run security CLI utilities."""
    global _TOOL_MANIFEST_VERIFIED
    settings = _resolve_transport_settings(argv)

    # CLI utility modes (exit cleanly without starting MCP stdio/HTTP transport)
    if settings.get("export_tool_manifest"):
        manifest = mcp.get_locked_tool_manifest() or mcp.freeze_tool_manifest(
            server_version=_SERVER_VERSION,
            profile=_ACTIVE_PROFILE_LABEL,
            mode=_ACTIVE_MODE,
        )
        written = write_tool_manifest(settings["export_tool_manifest"], manifest)
        print(
            json.dumps(
                {
                    "status": "exported",
                    "manifest_path": str(written),
                    "tool_count": manifest["tool_count"],
                    "surface_sha256": manifest["surface_sha256"],
                },
                indent=2,
            ),
            file=sys.stderr,
        )
        return

    if settings.get("mint_token"):
        jwt_secret = settings.get("jwt_secret")
        if not jwt_secret:
            raise PermissionError(
                "Set M365_MCP_JWT_SECRET (direct, 'file:/path/to/0600-secret', or 'keychain:<service>') before running --mint-token."
            )
        token = mint_hs256_jwt(
            jwt_secret,
            sub=str(settings.get("mint_sub") or ""),
            ttl_seconds=int(settings.get("mint_ttl", 3600)),
            scope=str(settings.get("mint_scope") or "write"),
        )
        print(
            json.dumps(
                {
                    "status": "minted",
                    "sub": settings.get("mint_sub"),
                    "scope": settings.get("mint_scope"),
                    "ttl_seconds": int(settings.get("mint_ttl", 3600)),
                    "token": token,
                },
                indent=2,
            ),
            file=sys.stderr,
        )
        return

    if settings.get("audit_security"):
        tools_map = getattr(getattr(mcp, "_tool_manager", None), "_tools", None) or {}
        poison_audit = audit_tool_surface(tools_map, instructions=getattr(mcp, "instructions", None))
        manifest = mcp.get_locked_tool_manifest() or mcp.freeze_tool_manifest(
            server_version=_SERVER_VERSION,
            profile=_ACTIVE_PROFILE_LABEL,
            mode=_ACTIVE_MODE,
        )
        report: Dict[str, Any] = {
            "status": "clean" if poison_audit["clean"] else "failed",
            "server_version": _SERVER_VERSION,
            "profile": _ACTIVE_PROFILE_LABEL,
            "mode": _ACTIVE_MODE,
            "tool_count": manifest["tool_count"],
            "surface_sha256": manifest["surface_sha256"],
            "poisoning_audit": poison_audit,
        }
        if settings.get("tool_manifest_path"):
            diff = verify_tool_manifest_file(settings["tool_manifest_path"], manifest)
            report["manifest_verification"] = diff
        print(json.dumps(report, indent=2), file=sys.stderr)
        return

    # Startup anti-rug-pull manifest verification (when M365_MCP_TOOL_MANIFEST or --verify-tool-manifest is set)
    if settings.get("tool_manifest_path"):
        manifest = mcp.get_locked_tool_manifest() or mcp.freeze_tool_manifest(
            server_version=_SERVER_VERSION,
            profile=_ACTIVE_PROFILE_LABEL,
            mode=_ACTIVE_MODE,
        )
        verify_tool_manifest_file(settings["tool_manifest_path"], manifest)
        _TOOL_MANIFEST_VERIFIED = True

    transport = settings["transport"]
    endpoint_note = (
        f" endpoint='http://{settings['host']}:{settings['port']}{settings['http_path']}'"
        f" auth={settings.get('auth_mode', 'none')}"
        if transport != "stdio"
        else ""
    )
    logger.info(
        f"Starting Microsoft 365 for Mac MCP (m365-mac-mcp, {transport}{endpoint_note}): "
        f"profile='{_ACTIVE_PROFILE_LABEL}', mode='{_ACTIVE_MODE}', tools={len(_REGISTERED_TOOL_NAMES)}, "
        f"surface_sha256='{mcp.get_tool_surface_sha256()[:16]}', manifest_verified={_TOOL_MANIFEST_VERIFIED}, "
        f"live_sync='{excel.get_live_sync_mode()}', formula_guard='{excel.get_formula_guard_mode()}', "
        f"background_mode='{get_background_mode()}'. "
        f"Valid M365_MCP_PROFILE: {', '.join(_AVAILABLE_PROFILES)}; "
        f"M365_MCP_MODE: standard | frontier; "
        f"M365_MCP_TRANSPORT: {', '.join(_VALID_TRANSPORTS)}; "
        f"M365_MCP_LIVE_SYNC: auto | off; M365_MCP_FORMULA_GUARD: literals_only | strict | off; "
        f"M365_MCP_BACKGROUND_MODE: no_focus | strict | off."
    )
    if transport == "stdio":
        mcp.run()
    else:
        _run_http_server(settings)


if __name__ == "__main__":
    main()
