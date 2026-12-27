"""
Input validation, path resolution, and JSON serialization utilities
for Microsoft 365 for Mac MCP (m365-mac-mcp).
"""

import contextvars
import datetime
import math
import os
import re
import sys
import tempfile
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

_CELL_REF_RE = re.compile(r"^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$")
_RANGE_REF_RE = re.compile(
    r"^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*:\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$"
)
_MCP_PROJECT_ROOT = Path(__file__).resolve().parents[2]
_ACTIVE_CLIENT_PROJECT_DIR: Optional[Path] = None
_SESSION_ID_CTX: contextvars.ContextVar[Optional[str]] = contextvars.ContextVar(
    "m365_mcp_session_id", default=None
)
_SESSION_PROJECT_DIRS: Dict[str, Optional[Path]] = {}
_SESSION_AUTHORITATIVE_ROOTS: Dict[str, List[Path]] = {}
_SESSION_ROOTS_CHECKED: set[str] = set()
_MAX_TRACKED_SESSIONS = 128


def _is_path_inside(child: Path, parent: Path) -> bool:
    if sys.platform == "darwin":
        # APFS is case-insensitive by default; Path.is_relative_to() is case-sensitive on POSIX.
        c_parts = tuple(p.casefold() for p in child.parts)
        p_parts = tuple(p.casefold() for p in parent.parts)
        return len(c_parts) >= len(p_parts) and c_parts[: len(p_parts)] == p_parts
    try:
        return child == parent or child.is_relative_to(parent)
    except AttributeError:
        return child == parent or str(child).startswith(str(parent) + "/")


def _is_inside_project_root(resolved: Path) -> bool:
    return _is_path_inside(resolved, _MCP_PROJECT_ROOT)


def set_current_session_id(session_id: Optional[str]) -> contextvars.Token:
    """Bind the active MCP session identifier for async-safe working_dir and handle isolation."""
    return _SESSION_ID_CTX.set(session_id)


def get_current_session_id() -> Optional[str]:
    """Return the active MCP session identifier, or None for direct single-process Python calls."""
    return _SESSION_ID_CTX.get()


def reset_current_session_id(token: contextvars.Token) -> None:
    """Restore the previous MCP session context token."""
    _SESSION_ID_CTX.reset(token)


def is_session_roots_checked() -> bool:
    """Return True if roots/list was already queried for the active MCP session."""
    sess_id = _SESSION_ID_CTX.get()
    return bool(sess_id and sess_id in _SESSION_ROOTS_CHECKED)


def mark_session_roots_checked() -> None:
    """Record that roots/list was queried for the active MCP session."""
    sess_id = _SESSION_ID_CTX.get()
    if sess_id:
        if len(_SESSION_ROOTS_CHECKED) >= _MAX_TRACKED_SESSIONS:
            _SESSION_ROOTS_CHECKED.pop()
        _SESSION_ROOTS_CHECKED.add(sess_id)


def clear_session_project_dir(session_id: Optional[str] = None) -> None:
    """Remove a tracked session's project directory mapping."""
    target = session_id if session_id is not None else _SESSION_ID_CTX.get()
    if target is not None:
        _SESSION_PROJECT_DIRS.pop(target, None)
        _SESSION_AUTHORITATIVE_ROOTS.pop(target, None)
        _SESSION_ROOTS_CHECKED.discard(target)


def _normalize_project_dir_uri_or_path(raw_input: str | Path) -> Optional[Path]:
    """Resolve and validate a candidate project working directory outside broad OS/home/blocked roots."""
    raw = str(raw_input).strip()
    if not raw or "\x00" in raw:
        return None
    if raw.startswith("file://"):
        from urllib.parse import unquote, urlparse

        raw = unquote(urlparse(raw).path)
    if not raw:
        return None
    try:
        candidate = Path(raw).expanduser().resolve()
    except Exception:
        return None

    if _is_inside_project_root(candidate):
        return None
    if candidate.exists() and not candidate.is_dir():
        return None
    if candidate.parent == candidate:
        return None

    exact_disallowed: set[Path] = set()
    for p in (
        Path.home(),
        Path("/Users"),
        Path("/home"),
        Path(tempfile.gettempdir()),
        Path(tempfile.gettempdir()) / "m365-mac-mcp",
        Path("/tmp"),
        Path("/var"),
        Path("/var/tmp"),
    ):
        try:
            exact_disallowed.add(p.resolve())
        except Exception:
            continue
    if candidate in exact_disallowed:
        return None

    for sys_tree in ("/System", "/Library", "/Applications", "/bin", "/sbin", "/usr", "/etc", "/private/etc"):
        try:
            resolved_tree = Path(sys_tree).resolve()
            if _is_path_inside(candidate, resolved_tree):
                return None
        except Exception:
            continue

    for blocked in get_blocked_write_dirs():
        if _is_path_inside(candidate, blocked):
            return None

    return candidate


def register_session_authoritative_roots(uris_or_paths: List[str | Path]) -> Optional[Path]:
    """Pin authoritative MCP client workspace roots (from roots/list) for the active session."""
    sess_id = _SESSION_ID_CTX.get()
    if sess_id is None:
        return None
    valid_roots: List[Path] = []
    for item in uris_or_paths:
        cand = _normalize_project_dir_uri_or_path(item)
        if cand is not None and cand not in valid_roots:
            valid_roots.append(cand)
    if not valid_roots:
        return None
    if len(_SESSION_AUTHORITATIVE_ROOTS) >= _MAX_TRACKED_SESSIONS and sess_id not in _SESSION_AUTHORITATIVE_ROOTS:
        oldest_auth = next(iter(_SESSION_AUTHORITATIVE_ROOTS))
        _SESSION_AUTHORITATIVE_ROOTS.pop(oldest_auth, None)
    _SESSION_AUTHORITATIVE_ROOTS[sess_id] = valid_roots
    if len(_SESSION_PROJECT_DIRS) >= _MAX_TRACKED_SESSIONS and sess_id not in _SESSION_PROJECT_DIRS:
        oldest_key = next(iter(_SESSION_PROJECT_DIRS))
        _SESSION_PROJECT_DIRS.pop(oldest_key, None)
    _SESSION_PROJECT_DIRS[sess_id] = valid_roots[0]
    return valid_roots[0]


def set_client_project_dir(project_dir: Optional[str | Path]) -> Optional[Path]:
    """Register the active client/Bionic Project Working Folder (Priority #2; never inside MCP project root).

    Isolated per MCP session when an async session context is active; falls back to
    process-wide storage for single-client / direct Python callers. When an MCP client
    already supplied authoritative roots via ``roots/list``, tool-supplied ``working_dir``
    values cannot escape those roots.
    """
    global _ACTIVE_CLIENT_PROJECT_DIR
    sess_id = _SESSION_ID_CTX.get()

    if project_dir is None or not str(project_dir).strip():
        if sess_id is not None:
            auth_roots = _SESSION_AUTHORITATIVE_ROOTS.get(sess_id)
            if auth_roots:
                _SESSION_PROJECT_DIRS[sess_id] = auth_roots[0]
                return auth_roots[0]
            _SESSION_PROJECT_DIRS[sess_id] = None
        else:
            _ACTIVE_CLIENT_PROJECT_DIR = None
        return None

    candidate = _normalize_project_dir_uri_or_path(project_dir)
    if candidate is None:
        return None

    if sess_id is not None:
        auth_roots = _SESSION_AUTHORITATIVE_ROOTS.get(sess_id)
        if auth_roots and not any(_is_path_inside(candidate, root) for root in auth_roots):
            return None
        if len(_SESSION_PROJECT_DIRS) >= _MAX_TRACKED_SESSIONS and sess_id not in _SESSION_PROJECT_DIRS:
            oldest_key = next(iter(_SESSION_PROJECT_DIRS))
            _SESSION_PROJECT_DIRS.pop(oldest_key, None)
        _SESSION_PROJECT_DIRS[sess_id] = candidate
    else:
        _ACTIVE_CLIENT_PROJECT_DIR = candidate
    return candidate


def get_client_project_dir() -> Optional[Path]:
    """Return the active client/Bionic Project Working Folder if safely configured outside MCP project root."""
    sess_id = _SESSION_ID_CTX.get()
    candidate = _SESSION_PROJECT_DIRS.get(sess_id) if sess_id is not None else _ACTIVE_CLIENT_PROJECT_DIR
    if candidate is None or _is_inside_project_root(candidate):
        return None
    for blocked in get_blocked_write_dirs():
        if _is_path_inside(candidate, blocked):
            return None
    return candidate


def get_blocked_write_dirs() -> List[Path]:
    """Return normalized directories blocked for writes via M365_MCP_BLOCKED_DIRS (colon- or semicolon-separated)."""
    raw = (os.getenv("M365_MCP_BLOCKED_DIRS") or "").strip()
    if not raw:
        return []
    parts = [p.strip() for p in re.split(r"[:;]", raw) if p.strip()]
    resolved_dirs: List[Path] = []
    for part in parts:
        try:
            resolved_dirs.append(Path(part).expanduser().resolve())
        except Exception:
            continue
    return resolved_dirs


def is_write_restricted_to_project_dir() -> bool:
    """Return True when M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR enforces strict project-folder-only writes."""
    raw = (os.getenv("M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR") or "").strip().lower()
    return raw in {"1", "true", "yes", "on"}


def is_within_trusted_project_dir(path: str | Path) -> bool:
    """Return True ONLY when `path` resides strictly inside the active client/Bionic Project Working Folder."""
    proj = get_client_project_dir()
    if proj is None:
        return False
    resolved = Path(path).expanduser().resolve()
    if _is_inside_project_root(resolved):
        return False
    return _is_path_inside(resolved, proj)


def get_grant_access_timeout(default: float = 45.0) -> float:
    """Return extended timeout (30-50s, safely under MCP client 60-90s cap) for external Grant Access prompts."""
    raw = (os.getenv("M365_MCP_GRANT_ACCESS_TIMEOUT") or "").strip()
    if raw:
        try:
            val = float(raw)
            return max(15.0, min(val, 55.0))
        except ValueError:
            pass
    return default


def get_background_mode() -> str:
    """Return active background/focus-protection mode from M365_MCP_BACKGROUND_MODE.

    Modes:
      - 'no_focus' (default): Never steal OS focus (`open -g -j`, ignore caller `activate=True`),
        minimize newly opened MCP Office windows, and restore any previously active user
        workbook/document inside the same Office app so stray keystrokes cannot hit MCP files.
      - 'strict': Same focus suppression, but hides newly opened MCP windows (`visible = false`)
        instead of minimizing them for maximum same-app isolation.
      - 'off': Legacy behavior — honors caller's `activate` flag without window isolation.
    """
    raw = (
        os.getenv("M365_MCP_BACKGROUND_MODE")
        or os.getenv("OFFICE_MCP_BACKGROUND_MODE")
        or "no_focus"
    ).strip().lower()
    if raw in {"", "no_focus", "nofocus", "no-focus", "on", "true", "1", "yes", "default", "background"}:
        return "no_focus"
    if raw in {"strict", "hidden", "hide"}:
        return "strict"
    if raw in {"off", "false", "0", "no", "none", "legacy"}:
        return "off"
    return "no_focus"


def get_default_output_dir() -> Optional[Path]:
    """Return the optional safe default output folder from M365_MCP_OUTPUT_DIR / config.json (Priority #3; never inside MCP project root)."""
    from utils.config import DEFAULT_CONFIG

    raw = str(
        os.getenv("M365_MCP_OUTPUT_DIR")
        or os.getenv("OFFICE365_MCP_OUTPUT_DIR")
        or DEFAULT_CONFIG.get("output_dir")
        or ""
    ).strip()
    if not raw:
        return None
    candidate = Path(raw).expanduser().resolve()
    if _is_inside_project_root(candidate):
        return None
    return candidate


def assert_safe_write_path(path: Path, raw_input: Optional[str] = None) -> Path:
    """Block writing user Office deliverables inside the MCP project folder or outside configured write fences."""
    from utils.config import get_temp_root

    resolved = path.expanduser().resolve()
    if _is_inside_project_root(resolved):
        rel_note = ""
        if raw_input and not Path(raw_input).expanduser().is_absolute():
            rel_note = f" (bare relative path '{raw_input}' resolved against server CWD)"
        raise PermissionError(
            f"Refusing to write output file inside the MCP server project folder ('{_MCP_PROJECT_ROOT}'){rel_note}. "
            "Provide an explicit absolute or ~/ user path (such as your Project Working Folder, '~/Desktop/...', or '~/Documents/...'), "
            "or set optional M365_MCP_OUTPUT_DIR."
        )

    for blocked in get_blocked_write_dirs():
        if _is_path_inside(resolved, blocked):
            raise PermissionError(
                f"Refusing to write output file '{resolved}' inside blocked directory '{blocked}' "
                "(configured via M365_MCP_BLOCKED_DIRS). Choose a destination outside blocked directories."
            )

    if is_write_restricted_to_project_dir():
        sys_temp_root = (Path(tempfile.gettempdir()) / "m365-mac-mcp").resolve()
        cfg_temp_root = get_temp_root().resolve()
        if not (_is_path_inside(resolved, sys_temp_root) or _is_path_inside(resolved, cfg_temp_root)):
            proj = get_client_project_dir()
            allowed_root = proj if proj is not None else get_default_output_dir()
            if allowed_root is None:
                raise PermissionError(
                    "Refusing to write output file: M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR is enabled, "
                    "but no active Project Working Folder or M365_MCP_OUTPUT_DIR is configured. "
                    "Call check_office_status(working_dir='...') first or configure M365_MCP_OUTPUT_DIR."
                )
            if not _is_path_inside(resolved, allowed_root):
                raise PermissionError(
                    f"Refusing to write output file '{resolved}' outside the active Project Working Folder "
                    f"'{allowed_root}' (M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR is enabled). "
                    f"Save inside '{allowed_root}' or disable M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR."
                )

    return resolved


def resolve_file_path(
    file_path: str,
    must_exist: bool = False,
    extensions: Optional[List[str]] = None,
    for_write: bool = False,
) -> Path:
    """Expand ``~`` and resolve a POSIX file path safely.

    Strict resolution precedence:
      1. Explicit absolute / ``~`` user path (always wins).
      2. Active client / Bionic Project Working Folder (MCP ``roots/list`` or ``check_office_status(working_dir=...)``).
      3. Optional ``M365_MCP_OUTPUT_DIR`` environment variable.
      4. Process CWD (writes inside the MCP server's own project folder are ALWAYS blocked).
    """
    if not file_path or not isinstance(file_path, str) or not file_path.strip():
        raise ValueError("File path cannot be empty")

    if "\x00" in file_path:
        raise ValueError("File path contains invalid null byte")

    raw_expanded = Path(file_path).expanduser()
    if raw_expanded.is_absolute():
        # Priority 1: explicit user path
        path = raw_expanded.resolve()
    else:
        # Priority 2: client/Bionic Project Working Folder; Priority 3: M365_MCP_OUTPUT_DIR
        project_dir = get_client_project_dir()
        default_dir = get_default_output_dir()
        base_dirs = [d for d in (project_dir, default_dir) if d is not None]

        if for_write and base_dirs:
            path = (base_dirs[0] / raw_expanded).resolve()
        elif not for_write and base_dirs:
            chosen: Optional[Path] = None
            for base in base_dirs:
                cand = (base / raw_expanded).resolve()
                if cand.exists():
                    chosen = cand
                    break
            if chosen is not None:
                path = chosen
            else:
                cwd_cand = raw_expanded.resolve()
                if cwd_cand.exists() and not _is_inside_project_root(cwd_cand):
                    path = cwd_cand
                else:
                    path = (base_dirs[0] / raw_expanded).resolve()
        else:
            path = raw_expanded.resolve()

    if for_write:
        assert_safe_write_path(path, raw_input=file_path)

    if must_exist and not path.exists():
        raise FileNotFoundError(f"File does not exist: {path}")

    if extensions:
        allowed = {
            ext.lower() if ext.startswith(".") else f".{ext.lower()}"
            for ext in extensions
        }
        if path.suffix.lower() not in allowed:
            raise ValueError(
                f"File '{path.name}' must have one of these extensions: {sorted(allowed)}"
            )

    return path


def _check_a1_bounds(cleaned_cell: str, original: str) -> None:
    """Enforce Excel OOXML limits: column A..XFD (1..16384) and row 1..1048576."""
    m = re.match(r"^([A-Z]{1,3})([1-9][0-9]*)$", cleaned_cell)
    if not m:
        raise ValueError(f"Invalid Excel cell reference: '{original}'")
    col_str, row_str = m.group(1), m.group(2)
    col_idx = 0
    for ch in col_str:
        col_idx = col_idx * 26 + (ord(ch) - 64)
    row_idx = int(row_str)
    if col_idx > 16384 or row_idx > 1048576:
        raise ValueError(
            f"Excel cell reference out of bounds: '{original}' (max column XFD=16384, max row 1048576)"
        )


def validate_cell_ref(cell: str) -> str:
    """Validate an A1-style Excel cell reference (e.g. 'A1', 'BC42')."""
    if not cell or not isinstance(cell, str):
        raise ValueError("Cell reference must be a non-empty string")
    cleaned = cell.strip().upper().replace("$", "")
    if not _CELL_REF_RE.match(cleaned):
        raise ValueError(f"Invalid Excel cell reference: '{cell}' (expected e.g. 'A1')")
    _check_a1_bounds(cleaned, cell)
    return cleaned


def validate_range_ref(range_ref: str) -> str:
    """Validate an A1-style Excel cell or range reference (e.g. 'A1' or 'A1:D10')."""
    if not range_ref or not isinstance(range_ref, str):
        raise ValueError("Range reference must be a non-empty string")
    cleaned = range_ref.strip().upper().replace("$", "")
    if _CELL_REF_RE.match(cleaned):
        _check_a1_bounds(cleaned, range_ref)
        return cleaned
    if _RANGE_REF_RE.match(cleaned):
        left, right = cleaned.split(":", 1)
        _check_a1_bounds(left, range_ref)
        _check_a1_bounds(right, range_ref)
        return cleaned
    raise ValueError(
        f"Invalid Excel range reference: '{range_ref}' (expected e.g. 'A1' or 'A1:D10')"
    )


def sanitize_excel_write_value(value: Any) -> Any:
    """Sanitize a value before writing to an Excel cell so there are no silent coercion bugs.

    - Preserves ``bool`` (checked before ``int``), ``int``, ``float``, ``str``, ``None``,
      ``datetime``, ``date``, ``time``.
    - Converts ``NaN`` / ``Inf`` / ``-Inf`` floats to ``None`` (Excel cannot store IEEE NaN/Inf).
    - Converts ``Decimal`` to ``float``.
    - Converts unsupported complex objects to ``str``.
    """
    if value is None:
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return None
        return value
    if isinstance(value, Decimal):
        f = float(value)
        return None if (math.isnan(f) or math.isinf(f)) else f
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
        return value
    if isinstance(value, str):
        # Decode double-escaped Unicode literals (e.g. 'WACC \\u2193' -> 'WACC ↓', '-\\u0394NWC' -> '-ΔNWC')
        # inside display text (never touch Excel formulas starting with '=').
        if not value.startswith("=") and "\\u" in value:
            value = re.sub(
                r"\\u([0-9a-fA-F]{4})",
                lambda m: chr(int(m.group(1), 16)),
                value,
            )
        return value
    return str(value)


_EXCEL_FORMULA_QUOTE_TOKEN_RE = re.compile(
    r'("(?:\\"|""|[^"\\])*"|\\"(?:[^\\]|\\(?!"))*\\"|\'(?:\'\'|[^\'])*\'!|\'(?:\'\'|[^\'])*\')'
)


def sanitize_excel_formula_quotes(formula: str) -> str:
    """Repair common LLM/JSON-wrapper quote bugs inside Excel formulas.

    1. Inside valid double-quoted strings (``"Say \\"Hi\\""``), converts ``\\"`` to Excel's ``""``;
       outside strings (``=IF(C16>0, \\"ACCEPT\\", \\"REJECT\\")``), unescapes ``\\"`` to ``"``.
    2. Converts standalone single-quoted string literals (e.g., ``=IF(B2>0,'Go','No-Go')``)
       into valid Excel double-quoted string literals (``=IF(B2>0,"Go","No-Go")``), while
       strictly preserving quoted sheet references (``'Project Cash Flows'!``) and apostrophes
       inside double-quoted strings (``"Bob's Store"``).
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula

    if '\\"' not in formula and "'" not in formula:
        return formula

    def _repl(match: re.Match) -> str:
        tok = match.group(1)
        if tok.startswith('"'):
            if '\\"' in tok:
                return '"' + tok[1:-1].replace('\\"', '""') + '"'
            return tok
        if tok.startswith('\\"') and tok.endswith('\\"'):
            return '"' + tok[2:-2] + '"'
        if tok.endswith("'!"):
            return tok
        inner = tok[1:-1].replace("''", "'").replace('"', '""')
        return f'"{inner}"'

    fixed = _EXCEL_FORMULA_QUOTE_TOKEN_RE.sub(_repl, formula)
    if '\\"' in fixed:
        fixed = fixed.replace('\\"', '"')
    return fixed


def has_invalid_excel_formula_quotes(formula: str) -> bool:
    """Return True if an Excel formula contains illegal ``\\"``, unescaped inner quotes, or standalone ``'text'`` literals."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return False
    if sanitize_excel_formula_quotes(formula) != formula:
        return True
    if '"' in formula:
        stripped = re.sub(r"'(?:''|[^'])*'!", "S", formula)
        stripped = re.sub(r'"(?:""|[^"])*"', "\x00", stripped)
        if '"' in stripped or re.search(r"\x00[A-Za-z0-9_]|[A-Za-z0-9_]\x00", stripped):
            return True
    return False


def match_sheet_name(raw_name: Any, sheet_names: List[str]) -> Optional[str]:
    """Match a worksheet name exact-first, then .strip(), then .strip().lower(); returns None if unmatched."""
    if not isinstance(raw_name, str) or not raw_name.strip():
        return None
    if raw_name in sheet_names:
        return raw_name
    trimmed = raw_name.strip()
    for existing in sheet_names:
        if existing.strip() == trimmed:
            return existing
    low = trimmed.lower()
    for existing in sheet_names:
        if existing.strip().lower() == low:
            return existing
    return None


def resolve_sheet_name(
    raw_name: Any,
    sheet_names: List[str],
    *,
    context: str = "",
) -> str:
    """Resolve a worksheet name exact-first, then .strip(), then .strip().lower(), raising ValueError on miss."""
    suffix = f" in {context}" if context else ""
    if not isinstance(raw_name, str) or not raw_name.strip():
        raise ValueError(
            f"Worksheet name must be a non-empty string{suffix}. Available sheets: {sheet_names}"
        )
    matched = match_sheet_name(raw_name, sheet_names)
    if matched is not None:
        return matched
    raise ValueError(
        f"Worksheet '{raw_name}' not found{suffix}. Available sheets: {sheet_names}"
    )


def atomic_save_via_temp(save_fn, target_path: Path) -> None:
    """Write via a sibling temp file and atomically swap into target_path via os.replace().

    Prevents truncating or corrupting an existing Office file if serialization fails
    mid-write or a cloud-sync client (Dropbox/OneDrive/iCloud) transiently locks the file.
    """
    import uuid as _uuid

    target = Path(target_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = target.parent / f".{target.stem}.tmp.{_uuid.uuid4().hex[:8]}{target.suffix}"
    try:
        save_fn(str(tmp_path))
        os.replace(str(tmp_path), str(target))
    except Exception:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except OSError:
            pass
        raise


def sanitize_for_json(value: Any) -> Any:
    """Recursively convert values into strictly JSON-serializable primitives.

    Ensures MCP responses never fail serialization in Antigravity or Bionic 1.2.1+10.
    """
    if value is None or isinstance(value, (bool, int, str)):
        return value
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return None
        return value
    if isinstance(value, Decimal):
        f = float(value)
        return None if (math.isnan(f) or math.isinf(f)) else f
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
        return value.isoformat()
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, bytes):
        return value.decode("utf-8", errors="replace")
    if isinstance(value, dict):
        return {str(k): sanitize_for_json(v) for k, v in value.items()}
    if isinstance(value, (list, tuple, set)):
        return [sanitize_for_json(v) for v in value]
    return str(value)


_BCP47_LANG_RE = re.compile(r"^[A-Za-z]{2,3}(?:-[A-Za-z0-9]{2,8})*$")


def normalize_bcp47_language(raw: Optional[str]) -> Optional[str]:
    """Validate and normalize a BCP-47 language tag (e.g., 'es_do' -> 'es-DO', 'fr-FR', 'en-US')."""
    if raw is None:
        return None
    cleaned = str(raw).strip().replace("_", "-")
    if not cleaned:
        return None
    if not _BCP47_LANG_RE.match(cleaned):
        raise ValueError(
            f"Invalid BCP-47 language tag '{raw}'. Use standard tags like 'es-DO', 'en-US', or 'fr-FR'."
        )
    parts = cleaned.split("-")
    norm_parts = [parts[0].lower()]
    for p in parts[1:]:
        if len(p) == 2 and p.isalpha():
            norm_parts.append(p.upper())
        elif len(p) == 4 and p.isalpha():
            norm_parts.append(p.title())
        else:
            norm_parts.append(p.lower())
    return "-".join(norm_parts)


_HEX_CHARS = frozenset("0123456789ABCDEF")


def normalize_hex_color(color: Any, *, allow_argb: bool = False) -> Optional[str]:
    """Normalize a hex color ('#1F4E79', 'FFF', or optional 8-char ARGB) to uppercase hex."""
    if color is None:
        return None
    raw = str(color).strip().lstrip("#").upper()
    if len(raw) == 3 and all(ch in _HEX_CHARS for ch in raw):
        return "".join(ch * 2 for ch in raw)
    if (len(raw) == 6 or (allow_argb and len(raw) == 8)) and all(ch in _HEX_CHARS for ch in raw):
        return raw
    return None
