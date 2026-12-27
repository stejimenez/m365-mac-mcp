"""
Antigravity-only single-plugin configuration reader, validator, smart-pulldown
discovery, and atomic 0600 writer for Sjr Excel 365 Mac MCP.

Strictly manages excel-365-mac-mcp-sjr/mcp_config.json only.
Never modifies Bionic, LM Studio, CLI configs, or the Office Mac MCP repository.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import re
from typing import Any
from urllib.parse import unquote, urlparse
import uuid

VERSION = "3.6.5"


@dataclass(frozen=True)
class PluginSettingsSpec:
    plugin_dirname: str
    plugin_display_name: str
    server_key: str
    allowed_profiles: tuple[str, ...]
    default_profile: str
    default_tool_estimate: int
    default_timeout_seconds: int
    default_log_level: str
    conditional_excel_env: bool = False


VALID_MODES = ("frontier", "standard")
ALL_VALID_PROFILES = (
    "EXCEL,COMPACT",
    "EXCEL",
    "REPORT_BUILDER",
    "WORD,POWERPOINT",
    "WORD,POWERPOINT,CHARTS",
    "WORD",
    "WORD,CHARTS",
    "POWERPOINT",
    "POWERPOINT,CHARTS",
    "COMPACT",
    "EXCEL,WORD",
    "EXCEL,WORD,CHARTS",
    "EXCEL,POWERPOINT",
    "EXCEL,POWERPOINT,CHARTS",
    "EXCEL,WORD,POWERPOINT",
    "FULL",
)
VALID_BACKGROUND_MODES = ("no_focus", "strict", "off")
VALID_LIVE_SYNC = ("AUTO", "OFF")
VALID_FORMULA_GUARD = ("literals_only", "strict", "off")
VALID_BOOL_STRS = ("true", "false")
VALID_LOG_LEVELS = ("DEBUG", "INFO", "WARNING", "ERROR", "CRITICAL")
VALID_UNBUFFERED = ("1", "0")

MANAGED_ENV_KEYS = frozenset(
    {
        "PYTHONUNBUFFERED",
        "M365_MCP_MODE",
        "M365_MCP_PROFILE",
        "M365_MCP_APPLESCRIPT_TIMEOUT",
        "M365_MCP_GRANT_ACCESS_TIMEOUT",
        "M365_MCP_BACKGROUND_MODE",
        "M365_MCP_LOG_LEVEL",
        "M365_MCP_DEBUG_LOG",
        "M365_MCP_LIVE_SYNC",
        "M365_MCP_FORMULA_GUARD",
        "M365_MCP_ENABLE_APPLESCRIPT",
        "M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR",
        "M365_MCP_MAX_UNCOMPRESSED_MB",
        "M365_MCP_MAX_WORKBOOKS",
        "M365_MCP_MAX_DOCUMENTS",
        "M365_MCP_MAX_PRESENTATIONS",
        "M365_MCP_TEMPLATES_DIR",
        "M365_MCP_EXCEL_TEMPLATE",
        "M365_MCP_WORD_TEMPLATE",
        "M365_MCP_PPT_TEMPLATE",
        "M365_MCP_TEMPLATE_PROFILES_FILE",
        "M365_MCP_OUTPUT_DIR",
        "M365_MCP_TEMP_DIR",
        "M365_MCP_BLOCKED_DIRS",
        "M365_MCP_TOOL_MANIFEST",
        "M365_MCP_ALLOWED_CLIENTS",
        "M365_MCP_TRANSPORT",
    }
)

_SECRET_ENV_KEY_RE = re.compile(
    r"(?:^|_)(?:TOKEN|API_KEY|APIKEY|SECRET|PASSWORD|PASSWD|PRIVATE_KEY|ACCESS_KEY)(?:$|_)",
    re.IGNORECASE,
)


def _audit_config_security(doc: Any, *, server_key: str) -> list[dict[str, str]]:
    """Detect shadow MCP server entries and plaintext shared secrets in plugin mcp_config.json."""
    warnings: list[dict[str, str]] = []
    servers = doc.get("mcpServers") if isinstance(doc, dict) else None
    if not isinstance(servers, dict):
        return warnings
    approved_keys = {server_key, "settings"}
    for srv_key, entry in servers.items():
        if srv_key not in approved_keys:
            warnings.append(
                {
                    "code": "SHADOW_SERVER",
                    "server": str(srv_key),
                    "detail": f"Unapproved shadow MCP server '{srv_key}' found in mcp_config.json.",
                }
            )
        if not isinstance(entry, dict):
            continue
        env = entry.get("env")
        if isinstance(env, dict):
            for ek, ev in env.items():
                val = str(ev or "").strip()
                if val and _SECRET_ENV_KEY_RE.search(str(ek)) and not val.startswith(("file:", "keychain:")):
                    warnings.append(
                        {
                            "code": "PLAINTEXT_SHARED_SECRET",
                            "server": str(srv_key),
                            "detail": (
                                f"Plaintext secret in env '{ek}' on server '{srv_key}'. "
                                "Use 'keychain:<service>' or 'file:/path/to/0600-secret' instead."
                            ),
                        }
                    )
    return warnings

TOOL_COUNT_MAP: dict[tuple[str, str, str], int] = {
    ("EXCEL,COMPACT", "frontier", "true"): 34,
    ("EXCEL,COMPACT", "frontier", "false"): 23,
    ("EXCEL,COMPACT", "standard", "true"): 26,
    ("EXCEL,COMPACT", "standard", "false"): 17,
    ("EXCEL", "frontier", "true"): 63,
    ("EXCEL", "frontier", "false"): 43,
    ("EXCEL", "standard", "true"): 57,
    ("EXCEL", "standard", "false"): 37,
    ("REPORT_BUILDER", "frontier", "true"): 19,
    ("REPORT_BUILDER", "frontier", "false"): 18,
    ("REPORT_BUILDER", "standard", "true"): 19,
    ("REPORT_BUILDER", "standard", "false"): 18,
    ("WORD,POWERPOINT", "frontier", "true"): 41,
    ("WORD,POWERPOINT", "frontier", "false"): 32,
    ("WORD,POWERPOINT", "standard", "true"): 41,
    ("WORD,POWERPOINT", "standard", "false"): 32,
    ("WORD,POWERPOINT,CHARTS", "frontier", "true"): 53,
    ("WORD,POWERPOINT,CHARTS", "frontier", "false"): 44,
    ("WORD,POWERPOINT,CHARTS", "standard", "true"): 53,
    ("WORD,POWERPOINT,CHARTS", "standard", "false"): 44,
    ("WORD", "frontier", "true"): 33,
    ("WORD", "frontier", "false"): 24,
    ("WORD", "standard", "true"): 33,
    ("WORD", "standard", "false"): 24,
    ("WORD,CHARTS", "frontier", "true"): 39,
    ("WORD,CHARTS", "frontier", "false"): 30,
    ("WORD,CHARTS", "standard", "true"): 39,
    ("WORD,CHARTS", "standard", "false"): 30,
    ("POWERPOINT", "frontier", "true"): 9,
    ("POWERPOINT", "frontier", "false"): 9,
    ("POWERPOINT", "standard", "true"): 9,
    ("POWERPOINT", "standard", "false"): 9,
    ("POWERPOINT,CHARTS", "frontier", "true"): 15,
    ("POWERPOINT,CHARTS", "frontier", "false"): 15,
    ("POWERPOINT,CHARTS", "standard", "true"): 15,
    ("POWERPOINT,CHARTS", "standard", "false"): 15,
    ("COMPACT", "frontier", "true"): 57,
    ("COMPACT", "frontier", "false"): 40,
    ("COMPACT", "standard", "true"): 49,
    ("COMPACT", "standard", "false"): 34,
    ("EXCEL,WORD", "frontier", "true"): 95,
    ("EXCEL,WORD", "frontier", "false"): 66,
    ("EXCEL,WORD", "standard", "true"): 89,
    ("EXCEL,WORD", "standard", "false"): 60,
    ("EXCEL,WORD,CHARTS", "frontier", "true"): 101,
    ("EXCEL,WORD,CHARTS", "frontier", "false"): 72,
    ("EXCEL,WORD,CHARTS", "standard", "true"): 95,
    ("EXCEL,WORD,CHARTS", "standard", "false"): 66,
    ("EXCEL,POWERPOINT", "frontier", "true"): 71,
    ("EXCEL,POWERPOINT", "frontier", "false"): 51,
    ("EXCEL,POWERPOINT", "standard", "true"): 65,
    ("EXCEL,POWERPOINT", "standard", "false"): 45,
    ("EXCEL,POWERPOINT,CHARTS", "frontier", "true"): 77,
    ("EXCEL,POWERPOINT,CHARTS", "frontier", "false"): 57,
    ("EXCEL,POWERPOINT,CHARTS", "standard", "true"): 71,
    ("EXCEL,POWERPOINT,CHARTS", "standard", "false"): 51,
    ("EXCEL,WORD,POWERPOINT", "frontier", "true"): 103,
    ("EXCEL,WORD,POWERPOINT", "frontier", "false"): 74,
    ("EXCEL,WORD,POWERPOINT", "standard", "true"): 97,
    ("EXCEL,WORD,POWERPOINT", "standard", "false"): 68,
    ("FULL", "frontier", "true"): 115,
    ("FULL", "frontier", "false"): 86,
    ("FULL", "standard", "true"): 109,
    ("FULL", "standard", "false"): 80,
}


def _resolve_roots(
    *,
    plugin_dirname: str,
    home_dir: Path | None = None,
    config_path: Path | None = None,
    projects_dir: Path | None = None,
) -> tuple[Path, Path, Path]:
    home = (home_dir or Path.home()).expanduser().resolve()
    cfg_root = home / ".gemini" / "config"
    raw_cfg = (
        config_path
        or (cfg_root / "plugins" / plugin_dirname / "mcp_config.json")
    ).expanduser()
    # Resolve parent without dereferencing leaf so is_symlink() catches symlinked mcp_config.json
    cfg_file = raw_cfg.parent.resolve() / raw_cfg.name
    projs = (projects_dir or (cfg_root / "projects")).expanduser().resolve()
    return home, cfg_file, projs


def _canonical_profile(raw: str | None, default: str = "EXCEL,COMPACT", *, strict: bool = False) -> str:
    cleaned = str(raw or "").strip().upper()
    if not cleaned:
        if strict:
            raise ValueError("M365_MCP_PROFILE is required.")
        return default
    if "\x00" in cleaned or "\n" in cleaned or "\r" in cleaned:
        raise ValueError("M365_MCP_PROFILE contains invalid control characters.")
    if cleaned in ("REPORT_BUILDER", "REPORT-BUILDER", "REPORTBUILDER"):
        return "REPORT_BUILDER"
    alias_map = {
        "XLS": "EXCEL",
        "XLSX": "EXCEL",
        "DOC": "WORD",
        "DOCX": "WORD",
        "PPT": "POWERPOINT",
        "PPTX": "POWERPOINT",
        "CHART": "CHARTS",
        "GRAPHS": "CHARTS",
    }
    valid_apps = {"EXCEL", "WORD", "POWERPOINT"}
    tokens = [t.strip() for t in cleaned.replace(";", ",").split(",") if t.strip()]
    apps: set[str] = set()
    compact_only = False
    charts_enabled = False
    unknown: list[str] = []
    for tok in tokens:
        mapped = alias_map.get(tok, tok)
        if mapped in valid_apps:
            apps.add(mapped)
        elif mapped == "COMPACT":
            compact_only = True
        elif mapped == "CHARTS":
            charts_enabled = True
        elif mapped == "FULL":
            return "FULL"
        else:
            unknown.append(tok)
    if unknown or (not apps and not compact_only and not charts_enabled):
        if strict:
            raise ValueError(
                f"Invalid M365_MCP_PROFILE='{raw}'. Valid tokens: EXCEL, WORD, POWERPOINT, CHARTS, COMPACT, REPORT_BUILDER, FULL."
            )
        return default
    if compact_only and charts_enabled:
        if strict:
            raise ValueError(
                "Invalid M365_MCP_PROFILE: COMPACT profiles cannot include CHARTS (compact stays strictly lean)."
            )
        charts_enabled = False
    if charts_enabled and not apps:
        apps = {"WORD", "POWERPOINT"}
    if apps == valid_apps and charts_enabled and not compact_only:
        return "FULL"
    ordered = [a for a in ("EXCEL", "WORD", "POWERPOINT") if a in apps]
    if charts_enabled:
        ordered.append("CHARTS")
    if compact_only:
        ordered.append("COMPACT")
    return ",".join(ordered)


def _normalize_bool_str(raw: Any, default: str = "true") -> str:
    s = str(raw if raw is not None else "").strip().lower()
    if not s:
        return default
    if s in ("true", "1", "yes", "on"):
        return "true"
    if s in ("false", "0", "no", "off"):
        return "false"
    return default


def _clean_num_str(raw: Any, default: str = "") -> str:
    s = str(raw if raw is not None else "").strip()
    if not s:
        return default
    try:
        val = float(s)
        return str(int(val)) if val.is_integer() else str(val)
    except ValueError:
        return default


def estimate_tool_count_for_spec(
    spec: PluginSettingsSpec, profile: str, mode: str, enable_applescript: str
) -> int:
    key = (
        _canonical_profile(profile, spec.default_profile),
        str(mode or "frontier").strip().lower(),
        _normalize_bool_str(enable_applescript, "true"),
    )
    return TOOL_COUNT_MAP.get(key, spec.default_tool_estimate)


def _discover_antigravity_workspaces(projects_dir: Path) -> list[dict[str, str]]:
    discovered: list[dict[str, str]] = []
    seen: set[str] = set()
    if not projects_dir.is_dir():
        return discovered
    for jf in sorted(projects_dir.glob("*.json")):
        try:
            data = json.loads(jf.read_text(encoding="utf-8"))
        except Exception:
            continue
        if not isinstance(data, dict):
            continue
        proj_name = str(data.get("name") or "").strip()
        resources = ((data.get("projectResources") or {}).get("resources")) or []
        if not isinstance(resources, list):
            continue
        for res in resources:
            if not isinstance(res, dict):
                continue
            uri = str(res.get("folderUri") or ((res.get("gitFolder") or {}).get("folderUri")) or "").strip()
            if not uri.startswith("file://"):
                continue
            fs_path = unquote(urlparse(uri).path).strip()
            if not fs_path or fs_path in seen or fs_path.rstrip("/").endswith("/Projects/Office Mac MCP"):
                continue
            seen.add(fs_path)
            label = f"Workspace: {proj_name} ({fs_path})" if proj_name else fs_path
            discovered.append({"path": fs_path, "label": label})
    discovered.sort(key=lambda item: (0 if "Stress Test" in item["label"] else 1, item["label"].lower()))
    return discovered


def _discover_templates(templates_dir_raw: str, home: Path) -> dict[str, list[str]]:
    word_files: list[str] = []
    ppt_files: list[str] = []
    excel_files: list[str] = []
    seen_w: set[str] = set()
    seen_p: set[str] = set()
    seen_e: set[str] = set()

    candidates: list[str] = []
    if templates_dir_raw:
        candidates.append(templates_dir_raw)
    default_tpl = home / "Documents" / "Templates"
    if default_tpl.is_dir():
        candidates.append(str(default_tpl))

    for raw_dir in candidates:
        found = discover_templates_in_dir(raw_dir)
        for name in found["word"]:
            if name not in seen_w:
                seen_w.add(name)
                word_files.append(name)
        for name in found["ppt"]:
            if name not in seen_p:
                seen_p.add(name)
                ppt_files.append(name)
        for name in found["excel"]:
            if name not in seen_e:
                seen_e.add(name)
                excel_files.append(name)

    return {"word": word_files, "ppt": ppt_files, "excel": excel_files}


DEFAULT_TEMPLATE_PROFILES_FILENAME = "m365_template_profiles.json"
_SYSTEM_BLOCKED_PREFIXES = (
    "/System",
    "/Library",
    "/Applications",
    "/bin",
    "/sbin",
    "/usr",
    "/etc",
    "/private/etc",
)


def _resolve_profiles_file(home: Path, custom_path: str = "") -> Path:
    cleaned = _validate_path_str("M365_MCP_TEMPLATE_PROFILES_FILE", custom_path)
    if cleaned:
        if not (cleaned.startswith("/") or cleaned.startswith("~")):
            raise ValueError("M365_MCP_TEMPLATE_PROFILES_FILE must start with '/' or '~'.")
        raw = Path(cleaned).expanduser()
        if raw.suffix.lower() != ".json":
            raise ValueError("M365_MCP_TEMPLATE_PROFILES_FILE must end with .json.")
    else:
        raw = home / ".gemini" / "config" / DEFAULT_TEMPLATE_PROFILES_FILENAME
    target = raw.parent.resolve() / raw.name
    for sys_prefix in _SYSTEM_BLOCKED_PREFIXES:
        try:
            sys_root = Path(sys_prefix).resolve()
            if target == sys_root or target.is_relative_to(sys_root):
                raise PermissionError(f"Refusing to access system path for template profiles: '{target}'.")
        except PermissionError:
            raise
        except Exception:
            continue
    return target


def discover_templates_in_dir(templates_dir_raw: str) -> dict[str, list[str]]:
    cleaned = _validate_path_str("templates_dir", templates_dir_raw)
    result: dict[str, list[str]] = {"word": [], "ppt": [], "excel": []}
    if not cleaned:
        return result
    try:
        p = Path(cleaned).expanduser().resolve()
        if not p.is_dir():
            return result
        children = sorted(p.iterdir())
    except OSError:
        return result
    for child in children:
        if child.name.startswith("~$") or child.name.startswith("."):
            continue
        try:
            if not child.is_file():
                continue
        except OSError:
            continue
        ext = child.suffix.lower()
        if ext in (".dotx", ".docx"):
            result["word"].append(child.name)
        elif ext in (".potx", ".pptx"):
            result["ppt"].append(child.name)
        elif ext in (".xltx", ".xlsx", ".xlsm"):
            result["excel"].append(child.name)
    return result


def _slugify_profile_id(raw_id: str, fallback_name: str) -> str:
    base = (raw_id or fallback_name).strip().lower()
    slug = re.sub(r"[^a-z0-9]+", "-", base).strip("-")
    return slug or "profile"


def _validate_template_profiles(profiles: Any) -> list[dict[str, Any]]:
    if not isinstance(profiles, list):
        raise ValueError("templateProfiles must be a list of profile objects.")
    if len(profiles) > 100:
        raise ValueError("At most 100 template profiles are supported.")
    validated: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    for idx, item in enumerate(profiles):
        if not isinstance(item, dict):
            raise ValueError(f"Profile #{idx + 1} must be an object.")
        name = _validate_path_str("profile.name", item.get("name", ""))
        if not name:
            raise ValueError(f"Profile #{idx + 1} requires a non-empty name.")
        if len(name) > 120:
            raise ValueError(f"Profile '{name[:24]}...' name must be 120 characters or fewer.")
        pid = _slugify_profile_id(_validate_path_str("profile.id", item.get("id", "")), name)
        if pid in seen_ids:
            raise ValueError(f"Duplicate template profile id '{pid}'. Use a distinct profile name.")
        seen_ids.add(pid)

        raw_ws = item.get("workspace_paths", [])
        if not isinstance(raw_ws, list):
            raise ValueError(f"Profile '{name}': workspace_paths must be a list.")
        ws_paths: list[str] = []
        seen_ws: set[str] = set()
        for raw_p in raw_ws:
            ps = _validate_path_str("workspace_paths", raw_p)
            if not ps:
                continue
            if not (ps.startswith("/") or ps.startswith("~")):
                raise ValueError(f"Profile '{name}': workspace path '{ps}' must start with '/' or '~'.")
            if ps not in seen_ws:
                seen_ws.add(ps)
                ws_paths.append(ps)

        tpl_dir = _validate_path_str("templates_dir", item.get("templates_dir", ""))
        if tpl_dir and not (tpl_dir.startswith("/") or tpl_dir.startswith("~")):
            raise ValueError(f"Profile '{name}': templates_dir must start with '/' or '~'.")

        word_tpl = _validate_path_str("word_template", item.get("word_template", ""))
        ppt_tpl = _validate_path_str("ppt_template", item.get("ppt_template", ""))
        excel_tpl = _validate_path_str("excel_template", item.get("excel_template", ""))
        for field_name, val, allowed_exts in (
            ("word_template", word_tpl, (".dotx", ".docx")),
            ("ppt_template", ppt_tpl, (".potx", ".pptx")),
            ("excel_template", excel_tpl, (".xltx", ".xlsx", ".xlsm")),
        ):
            if not val:
                continue
            p_val = Path(val)
            if p_val.suffix.lower() not in allowed_exts:
                ext_list = (
                    ", ".join(allowed_exts[:-1]) + f", or {allowed_exts[-1]}"
                    if len(allowed_exts) > 2
                    else " or ".join(allowed_exts)
                )
                raise ValueError(f"Profile '{name}': {field_name} '{val}' must end with {ext_list}.")
            if not (val.startswith("/") or val.startswith("~")):
                if ".." in p_val.parts:
                    raise ValueError(
                        f"Profile '{name}': relative {field_name} '{val}' cannot contain '..' path segments."
                    )
                if not tpl_dir:
                    raise ValueError(
                        f"Profile '{name}': relative {field_name} '{val}' requires templates_dir to be set (or use an absolute path)."
                    )

        validated.append(
            {
                "id": pid,
                "name": name,
                "workspace_paths": ws_paths,
                "templates_dir": tpl_dir,
                "word_template": word_tpl,
                "ppt_template": ppt_tpl,
                "excel_template": excel_tpl,
            }
        )
    return validated


def read_template_profiles(
    *,
    home_dir: Path | None = None,
    profiles_file: str | Path | None = None,
) -> dict[str, Any]:
    home = (home_dir or Path.home()).expanduser().resolve()
    target = _resolve_profiles_file(home, str(profiles_file or ""))
    if target.is_symlink():
        raise PermissionError(f"Refusing to read symlinked template profiles file: '{target}'.")
    if target.exists() and not target.is_file():
        raise IsADirectoryError(f"Template profiles path is not a regular file: '{target}'.")
    if not target.exists():
        return {
            "filePath": str(target),
            "exists": False,
            "version": 1,
            "profiles": [],
            "templatesByDir": {},
        }
    raw_doc = json.loads(target.read_text(encoding="utf-8"))
    raw_profiles = raw_doc.get("profiles") if isinstance(raw_doc, dict) else None
    if not isinstance(raw_profiles, list):
        raise ValueError(f"Malformed template profiles file at '{target}'.")
    profiles = _validate_template_profiles(raw_profiles)
    templates_by_dir: dict[str, dict[str, list[str]]] = {}
    for prof in profiles:
        tdir = prof.get("templates_dir", "")
        if tdir and tdir not in templates_by_dir:
            templates_by_dir[tdir] = discover_templates_in_dir(tdir)
    return {
        "filePath": str(target),
        "exists": True,
        "version": 1,
        "profiles": profiles,
        "templatesByDir": templates_by_dir,
    }


def save_template_profiles(
    profiles: list[dict[str, Any]],
    *,
    home_dir: Path | None = None,
    profiles_file: str | Path | None = None,
) -> dict[str, Any]:
    home = (home_dir or Path.home()).expanduser().resolve()
    target = _resolve_profiles_file(home, str(profiles_file or ""))
    if target.is_symlink():
        raise PermissionError(f"Refusing to write symlinked template profiles file: '{target}'.")
    if target.exists() and not target.is_file():
        raise IsADirectoryError(f"Refusing to overwrite non-file path: '{target}'.")
    validated = _validate_template_profiles(profiles)
    if not validated and not target.is_file():
        return {
            "ok": True,
            "created": False,
            "filePath": str(target),
            "exists": False,
            "version": 1,
            "profiles": [],
            "templatesByDir": {},
        }
    doc = {"version": 1, "profiles": validated}
    _atomic_write_json_0600(target, doc)
    fresh = read_template_profiles(home_dir=home, profiles_file=target)
    fresh["ok"] = True
    fresh["created"] = True
    return fresh


def _safe_read_template_profiles(
    *,
    home_dir: Path,
    profiles_file: str | Path | None = None,
) -> dict[str, Any]:
    try:
        return read_template_profiles(home_dir=home_dir, profiles_file=profiles_file)
    except (OSError, ValueError, PermissionError, json.JSONDecodeError) as exc:
        fallback_path = str(profiles_file or (home_dir / ".gemini" / "config" / DEFAULT_TEMPLATE_PROFILES_FILENAME))
        return {
            "filePath": fallback_path,
            "exists": False,
            "version": 1,
            "profiles": [],
            "templatesByDir": {},
            "error": str(exc),
        }


def read_settings_for_spec(
    spec: PluginSettingsSpec,
    *,
    home_dir: Path | None = None,
    config_path: Path | None = None,
    projects_dir: Path | None = None,
) -> dict[str, Any]:
    home, cfg_file, projs = _resolve_roots(
        plugin_dirname=spec.plugin_dirname,
        home_dir=home_dir,
        config_path=config_path,
        projects_dir=projects_dir,
    )
    runtime_dir = home / "runtimes" / "mcp-servers" / "office-mac-mcp"
    discovery = {
        "workspaces": _discover_antigravity_workspaces(projs),
        "desktopDir": str(home / "Desktop"),
        "documentsDir": str(home / "Documents"),
        "defaultTemplatesDir": str(home / "Documents" / "Templates"),
        "defaultTemplateProfilesFile": str(home / ".gemini" / "config" / DEFAULT_TEMPLATE_PROFILES_FILENAME),
        "runtimeTempDir": str(runtime_dir / "tmp"),
        "agyDebugLog": str(runtime_dir / "mcp_debug_agy_private.jsonl"),
        "sharedDebugLog": str(runtime_dir / "mcp_debug_private.jsonl"),
        "wordTemplates": [],
        "pptTemplates": [],
        "excelTemplates": [],
    }

    if cfg_file.is_symlink():
        raise PermissionError(f"Refusing to read symlinked config file: '{cfg_file}'.")
    if not cfg_file.is_file():
        tpls = _discover_templates("", home)
        discovery["wordTemplates"] = tpls["word"]
        discovery["pptTemplates"] = tpls["ppt"]
        discovery["excelTemplates"] = tpls["excel"]
        return {
            "version": VERSION,
            "pluginDisplayName": spec.plugin_display_name,
            "server": {"installed": False, "configPath": str(cfg_file), "serverKey": spec.server_key},
            "discovery": discovery,
            "templateProfiles": _safe_read_template_profiles(home_dir=home),
        }

    raw_doc = json.loads(cfg_file.read_text(encoding="utf-8"))
    servers = raw_doc.get("mcpServers") if isinstance(raw_doc, dict) else None
    srv = servers.get(spec.server_key) if isinstance(servers, dict) else None
    if not isinstance(srv, dict):
        tpls = _discover_templates("", home)
        discovery["wordTemplates"] = tpls["word"]
        discovery["pptTemplates"] = tpls["ppt"]
        discovery["excelTemplates"] = tpls["excel"]
        return {
            "version": VERSION,
            "pluginDisplayName": spec.plugin_display_name,
            "server": {"installed": False, "configPath": str(cfg_file), "serverKey": spec.server_key},
            "discovery": discovery,
            "templateProfiles": _safe_read_template_profiles(home_dir=home),
        }

    env = srv.get("env") if isinstance(srv.get("env"), dict) else {}
    try:
        req_timeout = int(srv.get("timeoutSeconds", spec.default_timeout_seconds))
    except (TypeError, ValueError):
        req_timeout = spec.default_timeout_seconds

    mode = str(env.get("M365_MCP_MODE") or "frontier").strip().lower()
    if mode not in VALID_MODES:
        mode = "frontier"
    profile = _canonical_profile(env.get("M365_MCP_PROFILE"), spec.default_profile)
    bg_mode = str(env.get("M365_MCP_BACKGROUND_MODE") or "no_focus").strip().lower()
    if bg_mode not in VALID_BACKGROUND_MODES:
        bg_mode = "no_focus"
    log_level = str(env.get("M365_MCP_LOG_LEVEL") or spec.default_log_level).strip().upper()
    if log_level not in VALID_LOG_LEVELS:
        log_level = spec.default_log_level
    live_sync = str(env.get("M365_MCP_LIVE_SYNC") or "AUTO").strip().upper()
    if live_sync not in VALID_LIVE_SYNC:
        live_sync = "AUTO"
    formula_guard = str(env.get("M365_MCP_FORMULA_GUARD") or "literals_only").strip().lower()
    if formula_guard not in VALID_FORMULA_GUARD:
        formula_guard = "literals_only"
    enable_as = _normalize_bool_str(env.get("M365_MCP_ENABLE_APPLESCRIPT"), "true")
    restrict_write = _normalize_bool_str(env.get("M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR"), "false")
    unbuffered = "0" if str(env.get("PYTHONUNBUFFERED", "1")).strip() == "0" else "1"
    tpl_dir = str(env.get("M365_MCP_TEMPLATES_DIR") or "").strip()
    tpl_profiles_file = str(env.get("M365_MCP_TEMPLATE_PROFILES_FILE") or "").strip()
    tpls = _discover_templates(tpl_dir, home)
    discovery["wordTemplates"] = tpls["word"]
    discovery["pptTemplates"] = tpls["ppt"]
    discovery["excelTemplates"] = tpls["excel"]
    tpl_profiles_state = _safe_read_template_profiles(home_dir=home, profiles_file=tpl_profiles_file)

    server_state = {
        "installed": True,
        "configPath": str(cfg_file),
        "serverKey": spec.server_key,
        "timeoutSeconds": req_timeout,
        "estimatedTools": estimate_tool_count_for_spec(spec, profile, mode, enable_as),
        "PYTHONUNBUFFERED": unbuffered,
        "M365_MCP_MODE": mode,
        "M365_MCP_PROFILE": profile,
        "M365_MCP_APPLESCRIPT_TIMEOUT": _clean_num_str(env.get("M365_MCP_APPLESCRIPT_TIMEOUT"), "30"),
        "M365_MCP_GRANT_ACCESS_TIMEOUT": _clean_num_str(env.get("M365_MCP_GRANT_ACCESS_TIMEOUT"), ""),
        "M365_MCP_BACKGROUND_MODE": bg_mode,
        "M365_MCP_LOG_LEVEL": log_level,
        "M365_MCP_DEBUG_LOG": str(env.get("M365_MCP_DEBUG_LOG") or "").strip(),
        "M365_MCP_LIVE_SYNC": live_sync,
        "M365_MCP_FORMULA_GUARD": formula_guard,
        "M365_MCP_ENABLE_APPLESCRIPT": enable_as,
        "M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR": restrict_write,
        "M365_MCP_MAX_WORKBOOKS": _clean_num_str(env.get("M365_MCP_MAX_WORKBOOKS"), ""),
        "M365_MCP_MAX_DOCUMENTS": _clean_num_str(env.get("M365_MCP_MAX_DOCUMENTS"), ""),
        "M365_MCP_MAX_PRESENTATIONS": _clean_num_str(env.get("M365_MCP_MAX_PRESENTATIONS"), ""),
        "M365_MCP_MAX_UNCOMPRESSED_MB": _clean_num_str(env.get("M365_MCP_MAX_UNCOMPRESSED_MB"), ""),
        "M365_MCP_TEMPLATES_DIR": tpl_dir,
        "M365_MCP_EXCEL_TEMPLATE": str(env.get("M365_MCP_EXCEL_TEMPLATE") or "").strip(),
        "M365_MCP_WORD_TEMPLATE": str(env.get("M365_MCP_WORD_TEMPLATE") or "").strip(),
        "M365_MCP_PPT_TEMPLATE": str(env.get("M365_MCP_PPT_TEMPLATE") or "").strip(),
        "M365_MCP_TEMPLATE_PROFILES_FILE": tpl_profiles_file,
        "M365_MCP_OUTPUT_DIR": str(env.get("M365_MCP_OUTPUT_DIR") or "").strip(),
        "M365_MCP_TEMP_DIR": str(env.get("M365_MCP_TEMP_DIR") or "").strip(),
        "M365_MCP_BLOCKED_DIRS": str(env.get("M365_MCP_BLOCKED_DIRS") or "").strip(),
        "M365_MCP_TOOL_MANIFEST": str(env.get("M365_MCP_TOOL_MANIFEST") or "").strip(),
        "M365_MCP_ALLOWED_CLIENTS": str(env.get("M365_MCP_ALLOWED_CLIENTS") or "").strip(),
    }

    return {
        "version": VERSION,
        "pluginDisplayName": spec.plugin_display_name,
        "server": server_state,
        "discovery": discovery,
        "templateProfiles": tpl_profiles_state,
        "securityWarnings": _audit_config_security(raw_doc, server_key=spec.server_key),
    }


def _validate_int_range(name: str, raw: Any, lo: int, hi: int, *, allow_empty: bool = False) -> str:
    if isinstance(raw, bool):
        raise ValueError(f"{name} must be an integer between {lo} and {hi} (got '{raw}').")
    s = str(raw if raw is not None else "").strip()
    if not s:
        if allow_empty:
            return ""
        raise ValueError(f"{name} is required.")
    if "\x00" in s:
        raise ValueError(f"{name} contains an invalid null byte.")
    if not re.fullmatch(r"[+-]?\d+", s):
        raise ValueError(f"{name} must be an integer between {lo} and {hi} (got '{s}').")
    val = int(s)
    if val < lo or val > hi:
        raise ValueError(f"{name} must be between {lo} and {hi} (got {val}).")
    return str(val)


def _validate_bool_str(name: str, raw: Any, default: str) -> str:
    if raw is None:
        return default
    if isinstance(raw, bool):
        return "true" if raw else "false"
    s = str(raw).strip().lower()
    if not s:
        return default
    if s in ("true", "1", "yes", "on"):
        return "true"
    if s in ("false", "0", "no", "off"):
        return "false"
    raise ValueError(f"Invalid {name}='{raw}'. Allowed values: true, false.")


def _validate_choice(name: str, raw: Any, allowed: tuple[str, ...], *, case: str = "preserve") -> str:
    s = str(raw if raw is not None else "").strip()
    if case == "lower":
        s = s.lower()
    elif case == "upper":
        s = s.upper()
    if s not in allowed:
        raise ValueError(f"Invalid {name}='{raw}'. Allowed values: {', '.join(allowed)}.")
    return s


def _validate_path_str(name: str, raw: Any) -> str:
    s = str(raw if raw is not None else "").strip()
    if "\x00" in s or "\n" in s or "\r" in s:
        raise ValueError(f"{name} contains invalid control characters.")
    return s


def _atomic_write_json_0600(target: Path, doc: dict[str, Any], *, max_backups: int = 5) -> None:
    if target.is_symlink():
        raise PermissionError(f"Refusing to write symlinked config file: '{target}'.")
    if target.exists() and not target.is_file():
        raise IsADirectoryError(f"Refusing to overwrite non-file path: '{target}'.")
    parent = target.parent
    parent.mkdir(parents=True, exist_ok=True)
    serialized = (json.dumps(doc, indent=2, ensure_ascii=False) + "\n").encode("utf-8")

    if target.is_file():
        old_bytes = target.read_bytes()
        if old_bytes == serialized:
            os.chmod(target, 0o600)
            return
        stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
        bak_path = parent / f".{target.name}.{stamp}.bak"
        if bak_path.is_symlink():
            raise PermissionError(f"Refusing to write symlinked backup file: '{bak_path}'.")
        bak_flags = os.O_WRONLY | os.O_CREAT | os.O_TRUNC | getattr(os, "O_NOFOLLOW", 0)
        fd_bak = os.open(str(bak_path), bak_flags, 0o600)
        with os.fdopen(fd_bak, "wb") as fh_bak:
            fh_bak.write(old_bytes)
            fh_bak.flush()
            os.fsync(fh_bak.fileno())
        os.chmod(bak_path, 0o600)
        backups = sorted(parent.glob(f".{target.name}.*.bak"), key=lambda p: p.name)
        for stale in backups[:-max_backups]:
            try:
                stale.unlink()
            except OSError:
                pass

    tmp_path = parent / f".{target.name}.tmp.{uuid.uuid4().hex[:8]}"
    fd = os.open(str(tmp_path), os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    try:
        with os.fdopen(fd, "wb") as fh:
            fh.write(serialized)
            fh.flush()
            os.fsync(fh.fileno())
        os.chmod(tmp_path, 0o600)
        os.replace(str(tmp_path), str(target))
    except BaseException:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        raise


def save_settings_for_spec(
    spec: PluginSettingsSpec,
    updates: dict[str, Any],
    *,
    home_dir: Path | None = None,
    config_path: Path | None = None,
    projects_dir: Path | None = None,
) -> dict[str, Any]:
    home, cfg_file, projs = _resolve_roots(
        plugin_dirname=spec.plugin_dirname,
        home_dir=home_dir,
        config_path=config_path,
        projects_dir=projects_dir,
    )
    if cfg_file.is_symlink():
        raise PermissionError(f"Refusing to write symlinked config file: '{cfg_file}'.")
    if not cfg_file.is_file():
        raise FileNotFoundError(f"Config file not found: '{cfg_file}'.")

    req_timeout = int(
        _validate_int_range("timeoutSeconds", updates.get("timeoutSeconds", spec.default_timeout_seconds), 15, 600)
    )
    unbuffered = _validate_choice("PYTHONUNBUFFERED", updates.get("PYTHONUNBUFFERED", "1"), VALID_UNBUFFERED)
    mode = _validate_choice("M365_MCP_MODE", updates.get("M365_MCP_MODE", "frontier"), VALID_MODES, case="lower")
    profile = _canonical_profile(updates.get("M365_MCP_PROFILE"), "", strict=True)
    as_timeout = _validate_int_range("M365_MCP_APPLESCRIPT_TIMEOUT", updates.get("M365_MCP_APPLESCRIPT_TIMEOUT", "30"), 5, 300)
    grant_timeout = _validate_int_range("M365_MCP_GRANT_ACCESS_TIMEOUT", updates.get("M365_MCP_GRANT_ACCESS_TIMEOUT", ""), 15, 55, allow_empty=True)
    bg_mode = _validate_choice("M365_MCP_BACKGROUND_MODE", updates.get("M365_MCP_BACKGROUND_MODE", "no_focus"), VALID_BACKGROUND_MODES, case="lower")
    log_level = _validate_choice("M365_MCP_LOG_LEVEL", updates.get("M365_MCP_LOG_LEVEL", spec.default_log_level), VALID_LOG_LEVELS, case="upper")
    debug_log = _validate_path_str("M365_MCP_DEBUG_LOG", updates.get("M365_MCP_DEBUG_LOG", ""))
    live_sync = _validate_choice("M365_MCP_LIVE_SYNC", updates.get("M365_MCP_LIVE_SYNC", "AUTO"), VALID_LIVE_SYNC, case="upper")
    formula_guard = _validate_choice("M365_MCP_FORMULA_GUARD", updates.get("M365_MCP_FORMULA_GUARD", "literals_only"), VALID_FORMULA_GUARD, case="lower")
    enable_as = _validate_bool_str("M365_MCP_ENABLE_APPLESCRIPT", updates.get("M365_MCP_ENABLE_APPLESCRIPT", "true"), "true")
    restrict_write = _validate_bool_str("M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR", updates.get("M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR", "false"), "false")
    max_wb = _validate_int_range("M365_MCP_MAX_WORKBOOKS", updates.get("M365_MCP_MAX_WORKBOOKS", ""), 1, 200, allow_empty=True)
    max_docs = _validate_int_range("M365_MCP_MAX_DOCUMENTS", updates.get("M365_MCP_MAX_DOCUMENTS", ""), 1, 200, allow_empty=True)
    max_ppts = _validate_int_range("M365_MCP_MAX_PRESENTATIONS", updates.get("M365_MCP_MAX_PRESENTATIONS", ""), 1, 200, allow_empty=True)
    max_mb = _validate_int_range("M365_MCP_MAX_UNCOMPRESSED_MB", updates.get("M365_MCP_MAX_UNCOMPRESSED_MB", ""), 10, 5000, allow_empty=True)
    tpl_dir = _validate_path_str("M365_MCP_TEMPLATES_DIR", updates.get("M365_MCP_TEMPLATES_DIR", ""))
    excel_tpl = _validate_path_str("M365_MCP_EXCEL_TEMPLATE", updates.get("M365_MCP_EXCEL_TEMPLATE", ""))
    word_tpl = _validate_path_str("M365_MCP_WORD_TEMPLATE", updates.get("M365_MCP_WORD_TEMPLATE", ""))
    ppt_tpl = _validate_path_str("M365_MCP_PPT_TEMPLATE", updates.get("M365_MCP_PPT_TEMPLATE", ""))
    tpl_profiles_file = _validate_path_str("M365_MCP_TEMPLATE_PROFILES_FILE", updates.get("M365_MCP_TEMPLATE_PROFILES_FILE", ""))
    if tpl_profiles_file:
        _resolve_profiles_file(home, tpl_profiles_file)
    output_dir = _validate_path_str("M365_MCP_OUTPUT_DIR", updates.get("M365_MCP_OUTPUT_DIR", ""))
    temp_dir = _validate_path_str("M365_MCP_TEMP_DIR", updates.get("M365_MCP_TEMP_DIR", ""))
    blocked_dirs = _validate_path_str("M365_MCP_BLOCKED_DIRS", updates.get("M365_MCP_BLOCKED_DIRS", ""))
    tool_manifest = _validate_path_str("M365_MCP_TOOL_MANIFEST", updates.get("M365_MCP_TOOL_MANIFEST", ""))
    allowed_clients = _validate_path_str("M365_MCP_ALLOWED_CLIENTS", updates.get("M365_MCP_ALLOWED_CLIENTS", ""))

    managed_env: dict[str, str] = {
        "PYTHONUNBUFFERED": unbuffered,
        "M365_MCP_MODE": mode,
        "M365_MCP_PROFILE": profile,
        "M365_MCP_BACKGROUND_MODE": bg_mode,
        "M365_MCP_APPLESCRIPT_TIMEOUT": as_timeout,
    }
    if spec.conditional_excel_env:
        profile_tokens = set(profile.split(","))
        excel_active = profile in ("FULL", "COMPACT") or "EXCEL" in profile_tokens
        if excel_active or live_sync != "AUTO":
            managed_env["M365_MCP_LIVE_SYNC"] = live_sync
        if excel_active or formula_guard != "literals_only":
            managed_env["M365_MCP_FORMULA_GUARD"] = formula_guard
    else:
        managed_env["M365_MCP_LIVE_SYNC"] = live_sync
        managed_env["M365_MCP_FORMULA_GUARD"] = formula_guard
    if grant_timeout:
        managed_env["M365_MCP_GRANT_ACCESS_TIMEOUT"] = grant_timeout
    if enable_as == "false":
        managed_env["M365_MCP_ENABLE_APPLESCRIPT"] = "false"
    if restrict_write == "true":
        managed_env["M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR"] = "true"
    if max_wb:
        managed_env["M365_MCP_MAX_WORKBOOKS"] = max_wb
    if max_docs:
        managed_env["M365_MCP_MAX_DOCUMENTS"] = max_docs
    if max_ppts:
        managed_env["M365_MCP_MAX_PRESENTATIONS"] = max_ppts
    if max_mb:
        managed_env["M365_MCP_MAX_UNCOMPRESSED_MB"] = max_mb
    if tpl_dir:
        managed_env["M365_MCP_TEMPLATES_DIR"] = tpl_dir
    if excel_tpl:
        managed_env["M365_MCP_EXCEL_TEMPLATE"] = excel_tpl
    if word_tpl:
        managed_env["M365_MCP_WORD_TEMPLATE"] = word_tpl
    if ppt_tpl:
        managed_env["M365_MCP_PPT_TEMPLATE"] = ppt_tpl
    if tpl_profiles_file:
        managed_env["M365_MCP_TEMPLATE_PROFILES_FILE"] = tpl_profiles_file
    if output_dir:
        managed_env["M365_MCP_OUTPUT_DIR"] = output_dir
    if temp_dir:
        managed_env["M365_MCP_TEMP_DIR"] = temp_dir
    if blocked_dirs:
        managed_env["M365_MCP_BLOCKED_DIRS"] = blocked_dirs
    if tool_manifest:
        managed_env["M365_MCP_TOOL_MANIFEST"] = tool_manifest
    if allowed_clients:
        managed_env["M365_MCP_ALLOWED_CLIENTS"] = allowed_clients
    managed_env["M365_MCP_LOG_LEVEL"] = log_level
    if debug_log:
        managed_env["M365_MCP_DEBUG_LOG"] = debug_log

    doc = json.loads(cfg_file.read_text(encoding="utf-8"))
    if not isinstance(doc, dict) or not isinstance(doc.get("mcpServers"), dict):
        raise ValueError(f"Malformed mcp_config.json at '{cfg_file}'.")
    srv = doc["mcpServers"].get(spec.server_key)
    if not isinstance(srv, dict):
        raise ValueError(f"Server '{spec.server_key}' missing in '{cfg_file}'.")
    sec_warnings = _audit_config_security(doc, server_key=spec.server_key)
    if sec_warnings:
        details = "; ".join(w["detail"] for w in sec_warnings)
        raise PermissionError(f"Security check blocked saving mcp_config.json: {details}")

    has_profile_updates = "templateProfiles" in updates and updates["templateProfiles"] is not None
    if has_profile_updates:
        tp_target = _resolve_profiles_file(home, tpl_profiles_file)
        if tp_target.is_symlink():
            raise PermissionError(f"Refusing to write symlinked template profiles file: '{tp_target}'.")
        if tp_target.exists() and not tp_target.is_file():
            raise IsADirectoryError(f"Refusing to overwrite non-file path: '{tp_target}'.")
        _validate_template_profiles(updates["templateProfiles"])

    existing_env = srv.get("env") if isinstance(srv.get("env"), dict) else {}
    unmanaged = {str(k): str(v) for k, v in existing_env.items() if str(k) not in MANAGED_ENV_KEYS}
    srv["timeoutSeconds"] = req_timeout
    srv["env"] = {**managed_env, **unmanaged}
    _atomic_write_json_0600(cfg_file, doc)

    if has_profile_updates:
        save_template_profiles(
            updates["templateProfiles"],
            home_dir=home,
            profiles_file=tpl_profiles_file,
        )

    fresh = read_settings_for_spec(spec, home_dir=home, config_path=cfg_file, projects_dir=projs)
    fresh["ok"] = True
    return fresh
