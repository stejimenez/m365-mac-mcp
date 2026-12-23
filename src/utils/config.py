"""
Configuration management for Microsoft 365 for Mac MCP (m365-mac-mcp).
"""

import fnmatch
import io
import json
import os
import re
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union
from urllib.parse import unquote, urlparse

_MAX_TEMPLATE_UNCOMPRESSED_BYTES = 100 * 1024 * 1024  # 100 MB corporate template zip-bomb ceiling
_MAX_OFFICE_UNCOMPRESSED_BYTES = 500 * 1024 * 1024  # 500 MB default Office archive ceiling (supports 25-sheet models)


def get_max_office_uncompressed_bytes() -> int:
    """Return uncompressed ZIP safety limit in bytes (default 500 MB, overridable via M365_MCP_MAX_UNCOMPRESSED_MB)."""
    raw = (os.getenv("M365_MCP_MAX_UNCOMPRESSED_MB") or "").strip()
    if raw:
        try:
            mb = float(raw)
            if mb > 0:
                return int(mb * 1024 * 1024)
        except ValueError:
            pass
    return _MAX_OFFICE_UNCOMPRESSED_BYTES


def assert_safe_zip_size(path: Path, max_bytes: Optional[int] = None) -> None:
    """Fast (<1ms) ZIP central-directory check blocking zip-bomb Office files before XML/DOM parsing."""
    ext = path.suffix.lower()
    if ext not in (".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm", ".docx", ".dotx", ".pptx", ".potx"):
        return
    limit = max_bytes if max_bytes is not None else get_max_office_uncompressed_bytes()
    limit_mb = round(limit / (1024 * 1024), 1)
    try:
        with zipfile.ZipFile(path, "r") as zf:
            total = 0
            for info in zf.infolist():
                if info.file_size > limit:
                    raise ValueError(
                        f"Office archive '{path.name}' entry '{info.filename}' exceeds {limit_mb:g} MB uncompressed safety limit."
                    )
                total += info.file_size
                if total > limit:
                    raise ValueError(
                        f"Office archive '{path.name}' exceeds {limit_mb:g} MB uncompressed safety limit."
                    )
    except zipfile.BadZipFile as exc:
        raise ValueError(f"Invalid or corrupted Office ZIP archive '{path.name}': {exc}") from exc


@dataclass
class ServerConfig:
    """Server configuration settings."""

    log_level: str = "INFO"
    temp_dir: str = str(Path(tempfile.gettempdir()) / "m365-mac-mcp")
    max_presentations: int = 20
    max_documents: int = 20
    max_workbooks: int = 20
    applescript_timeout: float = 30.0
    enable_applescript: bool = True
    templates_dir: Optional[str] = None
    ppt_template: Optional[str] = None
    word_template: Optional[str] = None
    excel_template: Optional[str] = None
    template_profiles_file: Optional[str] = None
    output_dir: Optional[str] = None


_ENV_KEY_MAP = {
    "log_level": ("M365_MCP_LOG_LEVEL", "OFFICE365_MCP_LOG_LEVEL"),
    "temp_dir": ("M365_MCP_TEMP_DIR", "OFFICE365_MCP_TEMP_DIR"),
    "max_presentations": ("M365_MCP_MAX_PRESENTATIONS", "OFFICE365_MCP_MAX_PRESENTATIONS"),
    "max_documents": ("M365_MCP_MAX_DOCUMENTS", "OFFICE365_MCP_MAX_DOCUMENTS"),
    "max_workbooks": ("M365_MCP_MAX_WORKBOOKS", "OFFICE365_MCP_MAX_WORKBOOKS"),
    "applescript_timeout": ("M365_MCP_APPLESCRIPT_TIMEOUT", "OFFICE365_MCP_APPLESCRIPT_TIMEOUT"),
    "enable_applescript": ("M365_MCP_ENABLE_APPLESCRIPT", "OFFICE365_MCP_ENABLE_APPLESCRIPT"),
    "templates_dir": ("M365_MCP_TEMPLATES_DIR", "OFFICE365_MCP_TEMPLATES_DIR"),
    "ppt_template": ("M365_MCP_PPT_TEMPLATE", "OFFICE365_MCP_PPT_TEMPLATE"),
    "word_template": ("M365_MCP_WORD_TEMPLATE", "OFFICE365_MCP_WORD_TEMPLATE"),
    "excel_template": ("M365_MCP_EXCEL_TEMPLATE", "OFFICE365_MCP_EXCEL_TEMPLATE"),
    "template_profiles_file": ("M365_MCP_TEMPLATE_PROFILES_FILE", "OFFICE365_MCP_TEMPLATE_PROFILES_FILE"),
    "output_dir": ("M365_MCP_OUTPUT_DIR", "OFFICE365_MCP_OUTPUT_DIR"),
}


def _coerce_config_value(key: str, raw: str) -> Any:
    val = raw.strip()
    if key in ("max_presentations", "max_documents", "max_workbooks"):
        return int(val)
    if key == "applescript_timeout":
        return float(val)
    if key == "enable_applescript":
        return val.lower() in ("true", "1", "yes", "on")
    if key == "temp_dir":
        return str(Path(val).expanduser())
    return val


class Config:
    """Configuration manager for the MCP server."""

    def __init__(self, config_file: Optional[str] = None):
        self.config_file = config_file or self._get_default_config_path()
        self.settings = self._load_config()

    def _get_default_config_path(self) -> str:
        """Get the default configuration file path."""
        return str(Path(__file__).parent.parent.parent / "config.json")

    def _load_config(self) -> ServerConfig:
        """Load configuration from file and environment variable overrides."""
        config_data: dict[str, Any] = {}

        if Path(self.config_file).exists():
            try:
                with open(self.config_file, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                    if isinstance(loaded, dict):
                        valid_keys = set(ServerConfig.__dataclass_fields__.keys())
                        config_data = {
                            k: v for k, v in loaded.items() if k in valid_keys
                        }
            except Exception as exc:
                import logging as _logging
                _logging.getLogger(__name__).warning(
                    f"Ignoring invalid config file '{self.config_file}': {exc}"
                )

        for key, env_names in _ENV_KEY_MAP.items():
            value = next((os.getenv(n) for n in env_names if os.getenv(n) and os.getenv(n).strip()), None)
            if value is None:
                continue
            try:
                config_data[key] = _coerce_config_value(key, value)
            except ValueError:
                continue

        if "temp_dir" in config_data and config_data["temp_dir"]:
            config_data["temp_dir"] = str(Path(str(config_data["temp_dir"])).expanduser())

        return ServerConfig(**config_data)

    def get(self, key: str, default: Any = None) -> Any:
        """Get a configuration value (honoring live env overrides over config.json)."""
        env_names = _ENV_KEY_MAP.get(key, ())
        for env_name in env_names:
            raw = os.getenv(env_name)
            if raw is not None and raw.strip():
                try:
                    return _coerce_config_value(key, raw)
                except ValueError:
                    break
        return getattr(self.settings, key, default)


DEFAULT_CONFIG = Config()


def get_temp_root() -> Path:
    """Return the configured MCP temporary directory root."""
    raw = DEFAULT_CONFIG.get("temp_dir") or str(Path(tempfile.gettempdir()) / "m365-mac-mcp")
    return Path(str(raw)).expanduser()


DEFAULT_TEMPLATE_PROFILES_FILENAME = "m365_template_profiles.json"
_GLOB_CHARS_RE = re.compile(r"[*?\[\]]")
_GLOB_STRIP_RE = re.compile(r"\[[^\]]*\]|[*?]")
_PROFILE_TEMPLATE_FIELD_MAP = {
    "M365_MCP_WORD_TEMPLATE": "word_template",
    "M365_MCP_PPT_TEMPLATE": "ppt_template",
    "M365_MCP_EXCEL_TEMPLATE": "excel_template",
}


def _resolve_leaf_preserving_symlink(raw_path: Union[str, Path]) -> Path:
    """Resolve parent directories without dereferencing the leaf so is_symlink() catches symlinks."""
    s = str(raw_path).strip()
    if not s or "\x00" in s or "\n" in s or "\r" in s:
        raise ValueError("Template profiles file path contains invalid characters.")
    expanded = Path(s).expanduser()
    return expanded.parent.resolve() / expanded.name


def get_template_profiles_file_path(home_dir: Optional[Path] = None) -> Path:
    """Return the local path to the shared multi-workspace template profiles JSON file."""
    override = str(DEFAULT_CONFIG.get("template_profiles_file") or "").strip()
    if override:
        return _resolve_leaf_preserving_symlink(override)
    home = (home_dir or Path.home()).expanduser().resolve()
    raw_default = home / ".gemini" / "config" / DEFAULT_TEMPLATE_PROFILES_FILENAME
    return raw_default.parent.resolve() / raw_default.name


def _normalize_profile_entry(raw: Any) -> Optional[Dict[str, Any]]:
    if not isinstance(raw, dict):
        return None
    name = str(raw.get("name") or "").strip()
    pid = str(raw.get("id") or "").strip()
    if not name and not pid:
        return None
    if not pid:
        pid = re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-") or "profile"
    if not name:
        name = pid
    raw_paths = raw.get("workspace_paths")
    ws_paths: List[str] = []
    if isinstance(raw_paths, list):
        for item in raw_paths:
            ps = str(item or "").strip()
            if ps and "\x00" not in ps and "\n" not in ps and "\r" not in ps:
                ws_paths.append(ps)
    return {
        "id": pid,
        "name": name,
        "workspace_paths": ws_paths,
        "templates_dir": str(raw.get("templates_dir") or "").strip(),
        "word_template": str(raw.get("word_template") or "").strip(),
        "ppt_template": str(raw.get("ppt_template") or "").strip(),
        "excel_template": str(raw.get("excel_template") or "").strip(),
    }


def load_template_profiles(
    profiles_file: Optional[Union[str, Path]] = None,
    *,
    home_dir: Optional[Path] = None,
) -> List[Dict[str, Any]]:
    """Load opt-in multi-workspace template profiles from the local JSON file.

    Returns an empty list when the file does not exist (never creates the file).
    Raises PermissionError when the target file is a symlink.
    """
    target = (
        _resolve_leaf_preserving_symlink(profiles_file)
        if profiles_file is not None
        else get_template_profiles_file_path(home_dir=home_dir)
    )
    if target.is_symlink():
        raise PermissionError(f"Refusing to read symlinked template profiles file: '{target}'.")
    if target.exists() and not target.is_file():
        raise ValueError(f"Template profiles path is not a regular file: '{target}'.")
    if not target.exists():
        return []
    try:
        doc = json.loads(target.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ValueError(
            f"Template profiles file '{target}' is unreadable or contains invalid JSON: {exc}. "
            "Fix or remove the profiles file to preserve strict workspace template isolation."
        ) from exc
    if not isinstance(doc, dict) or not isinstance(doc.get("profiles"), list):
        raise ValueError(
            f"Template profiles file '{target}' has an invalid schema "
            "(expected a JSON object with a 'profiles' list)."
        )
    profiles: List[Dict[str, Any]] = []
    for entry in doc["profiles"]:
        norm = _normalize_profile_entry(entry)
        if norm is not None:
            profiles.append(norm)
    return profiles


def _normalize_context_path(raw_path: Union[str, Path]) -> Optional[Path]:
    s = str(raw_path).strip()
    if not s or "\x00" in s or "\n" in s or "\r" in s:
        return None
    if s.startswith("file://"):
        s = unquote(urlparse(s).path).strip()
    if not s:
        return None
    try:
        return Path(s).expanduser().resolve()
    except Exception:
        return None


def _match_workspace_pattern(
    target_path: Path, raw_pattern: str
) -> Optional[Tuple[int, int, int, int]]:
    """Match a resolved workspace path against an exact directory prefix or fnmatch glob prefix.

    Returns a specificity score tuple ``(literal_len, is_exact, depth, matched_prefix_len)``
    where higher tuples are more specific, or ``None`` when there is no match.
    """
    pat = raw_pattern.strip()
    if not pat or "\x00" in pat or "\n" in pat or "\r" in pat:
        return None
    if pat.startswith("file://"):
        pat = unquote(urlparse(pat).path).strip()
    if not pat:
        return None

    expanded = os.path.expanduser(pat)
    if not expanded.startswith("/"):
        return None
    if not _GLOB_CHARS_RE.search(expanded):
        try:
            pat_path = Path(expanded).resolve()
        except Exception:
            return None
        try:
            matched = target_path == pat_path or target_path.is_relative_to(pat_path)
        except AttributeError:
            matched = target_path == pat_path or str(target_path).startswith(str(pat_path) + "/")
        if not matched:
            return None
        pat_str = str(pat_path)
        return (len(pat_str), 1, len(pat_path.parts), len(pat_str))

    # Glob prefix pattern: resolve the leading non-glob directory prefix so macOS /var -> /private/var aligns.
    raw_parts = Path(expanded).parts
    if not raw_parts:
        return None
    first_glob_idx = next(
        (i for i, part in enumerate(raw_parts) if _GLOB_CHARS_RE.search(part)),
        len(raw_parts),
    )
    if first_glob_idx > 0:
        try:
            resolved_static = Path(*raw_parts[:first_glob_idx]).resolve()
            pat_parts = resolved_static.parts + tuple(raw_parts[first_glob_idx:])
        except Exception:
            pat_parts = tuple(raw_parts)
    else:
        pat_parts = tuple(raw_parts)

    pat_norm_str = str(Path(*pat_parts))
    literal_len = len(re.sub(r"/+", "/", _GLOB_STRIP_RE.sub("", pat_norm_str)).rstrip("/"))

    if "**" in pat_parts:
        target_str = str(target_path)
        base_pat = pat_norm_str.rstrip("/")
        globstar_variants = [base_pat, base_pat + "/*"]
        if base_pat.endswith("/**"):
            parent_pat = base_pat[:-3] or "/"
            globstar_variants.append(parent_pat)
        collapsed = base_pat
        while "/**/" in collapsed:
            collapsed = collapsed.replace("/**/", "/", 1)
            globstar_variants.append(collapsed)
            globstar_variants.append(collapsed + "/*")
            if collapsed.endswith("/**"):
                globstar_variants.append(collapsed[:-3] or "/")
        if any(fnmatch.fnmatchcase(target_str, v) for v in globstar_variants if v):
            return (literal_len, 0, len(pat_parts), literal_len)
        return None

    target_parts = target_path.parts
    pat_depth = len(pat_parts)
    if len(target_parts) < pat_depth:
        return None
    for idx in range(pat_depth):
        if not fnmatch.fnmatchcase(target_parts[idx], pat_parts[idx]):
            return None

    concrete_prefix = str(Path(*target_parts[:pat_depth]))
    return (literal_len, 0, pat_depth, len(concrete_prefix))


def match_template_profile(
    working_dir: Optional[Union[str, Path]] = None,
    template_profile: Optional[str] = None,
    *,
    profiles_file: Optional[Union[str, Path]] = None,
    home_dir: Optional[Path] = None,
) -> Optional[Dict[str, Any]]:
    """Resolve the active template profile by explicit id/name or longest matching workspace path."""
    profiles = load_template_profiles(profiles_file=profiles_file, home_dir=home_dir)

    explicit_prof = str(template_profile or "").strip()
    if explicit_prof:
        query = explicit_prof.lower()
        for prof in profiles:
            if prof["id"].lower() == query:
                return prof
        for prof in profiles:
            if prof["name"].lower() == query:
                return prof
        raise ValueError(
            f"Template profile '{explicit_prof}' not found. Verify the profile name or id in MCP Settings."
        )

    if not profiles:
        return None

    context_raw: Optional[Union[str, Path]] = working_dir
    if context_raw is None or not str(context_raw).strip():
        from utils.validators import get_client_project_dir

        context_raw = get_client_project_dir()
    if context_raw is None:
        return None

    target_path = _normalize_context_path(context_raw)
    if target_path is None:
        return None

    best_score: Optional[Tuple[int, int, int, int]] = None
    best_profile: Optional[Dict[str, Any]] = None
    for prof in profiles:
        for ws_pat in prof.get("workspace_paths") or ():
            score = _match_workspace_pattern(target_path, ws_pat)
            if score is not None and (best_score is None or score > best_score):
                best_score = score
                best_profile = prof
    return best_profile


def _validate_template_extension(resolved: Path, allowed_extensions: Sequence[str]) -> Path:
    ext = resolved.suffix.lower()
    allowed_lower = {e.lower() for e in allowed_extensions}
    if allowed_lower and ext not in allowed_lower:
        raise ValueError(
            f"Unsupported template extension '{ext}' for '{resolved.name}'. "
            f"Allowed: {sorted(allowed_lower)}"
        )
    return resolved


def resolve_template_with_profile(
    explicit_path: Optional[str],
    default_env_var: str,
    allowed_extensions: Sequence[str] = (".pptx", ".potx", ".docx", ".dotx"),
    *,
    template_profile: Optional[str] = None,
    working_dir: Optional[Union[str, Path]] = None,
    profiles_file: Optional[Union[str, Path]] = None,
    home_dir: Optional[Path] = None,
) -> Tuple[Optional[Path], Optional[Dict[str, Any]]]:
    """Resolve an explicit or default corporate template path with optional profile isolation.

    Resolution order:
    1. Determine active template profile (explicit ``template_profile`` id/name first,
       otherwise longest/most specific matching workspace path against ``working_dir`` or
       the active session's registered workspace).
    2. If a profile matches (STRICT ISOLATION):
       - Resolve explicit ``explicit_path`` directly if absolute, or strictly inside that
         profile's ``templates_dir`` if relative.
       - Otherwise resolve the profile's ``word_template`` / ``ppt_template`` /
         ``excel_template`` inside that profile's ``templates_dir``.
       - If the matched profile leaves that template field blank, return ``(None, profile)``
         without falling back to global ``M365_MCP_*_TEMPLATE`` or another profile.
    3. If NO profile matches:
       - Preserve existing behavior using global ``M365_MCP_TEMPLATES_DIR``,
         ``M365_MCP_WORD_TEMPLATE``, and ``M365_MCP_PPT_TEMPLATE`` (or ``None``).
    """
    matched_profile = match_template_profile(
        working_dir=working_dir,
        template_profile=template_profile,
        profiles_file=profiles_file,
        home_dir=home_dir,
    )

    raw_explicit = (explicit_path or "").strip()
    if matched_profile is not None:
        prof_dir_raw = str(matched_profile.get("templates_dir") or "").strip()
        prof_dir = Path(prof_dir_raw).expanduser().resolve() if prof_dir_raw else None

        if raw_explicit:
            candidate = Path(raw_explicit).expanduser()
            resolved: Optional[Path] = None
            if candidate.is_absolute():
                if candidate.is_file():
                    resolved = candidate.resolve()
            elif prof_dir is not None:
                joined = (prof_dir / candidate).resolve()
                try:
                    in_dir = joined == prof_dir or joined.is_relative_to(prof_dir)
                except AttributeError:
                    in_dir = joined == prof_dir or str(joined).startswith(str(prof_dir) + "/")
                if in_dir and joined.is_file():
                    resolved = joined
            if resolved is None:
                hint = (
                    f" (checked profile '{matched_profile['name']}' templates_dir='{prof_dir}')"
                    if prof_dir
                    else f" (profile '{matched_profile['name']}' has no templates_dir configured)"
                )
                raise FileNotFoundError(f"Template file not found: '{raw_explicit}'{hint}")
            return _validate_template_extension(resolved, allowed_extensions), matched_profile

        prof_field = _PROFILE_TEMPLATE_FIELD_MAP.get(default_env_var)
        raw_prof_default = str(matched_profile.get(prof_field) or "").strip() if prof_field else ""
        if not raw_prof_default:
            # Strict isolation: blank profile template field MUST return None (never fall back to global env)
            return None, matched_profile

        candidate = Path(raw_prof_default).expanduser()
        resolved = None
        if candidate.is_absolute():
            if candidate.is_file():
                resolved = candidate.resolve()
        elif prof_dir is not None:
            joined = (prof_dir / candidate).resolve()
            try:
                in_dir = joined == prof_dir or joined.is_relative_to(prof_dir)
            except AttributeError:
                in_dir = joined == prof_dir or str(joined).startswith(str(prof_dir) + "/")
            if in_dir and joined.is_file():
                resolved = joined
        if resolved is None:
            return None, matched_profile
        return _validate_template_extension(resolved, allowed_extensions), matched_profile

    # No profile matched -> preserve exact global fallback behavior
    raw = raw_explicit
    is_explicit = bool(raw)
    if not raw and default_env_var:
        cfg_key = {
            "M365_MCP_PPT_TEMPLATE": "ppt_template",
            "M365_MCP_WORD_TEMPLATE": "word_template",
            "M365_MCP_EXCEL_TEMPLATE": "excel_template",
        }.get(default_env_var)
        raw = str(os.getenv(default_env_var) or (DEFAULT_CONFIG.get(cfg_key) if cfg_key else "") or "").strip()
    if not raw:
        return None, None

    templates_dir_raw = str(DEFAULT_CONFIG.get("templates_dir") or "").strip()
    templates_dir = Path(templates_dir_raw).expanduser().resolve() if templates_dir_raw else None

    candidate = Path(raw).expanduser()
    resolved = None
    if candidate.is_absolute():
        if candidate.is_file():
            resolved = candidate.resolve()
    else:
        if templates_dir is not None and (templates_dir / candidate).is_file():
            resolved = (templates_dir / candidate).resolve()
        elif candidate.is_file():
            resolved = candidate.resolve()

    if resolved is None:
        if is_explicit:
            hint = f" (also checked M365_MCP_TEMPLATES_DIR='{templates_dir}')" if templates_dir else ""
            raise FileNotFoundError(f"Template file not found: '{raw}'{hint}")
        # Default env var points to missing file; fall back gracefully rather than breaking creation
        return None, None

    return _validate_template_extension(resolved, allowed_extensions), None


def resolve_template_path(
    explicit_path: Optional[str],
    default_env_var: str,
    allowed_extensions: Sequence[str] = (".pptx", ".potx", ".docx", ".dotx"),
    *,
    template_profile: Optional[str] = None,
    working_dir: Optional[Union[str, Path]] = None,
    profiles_file: Optional[Union[str, Path]] = None,
    home_dir: Optional[Path] = None,
) -> Optional[Path]:
    """Resolve an explicit or default corporate template path (profile-aware with strict isolation)."""
    resolved, _ = resolve_template_with_profile(
        explicit_path,
        default_env_var,
        allowed_extensions=allowed_extensions,
        template_profile=template_profile,
        working_dir=working_dir,
        profiles_file=profiles_file,
        home_dir=home_dir,
    )
    return resolved


def open_office_template(path: Path) -> Union[str, io.BytesIO]:
    """Return a python-pptx/python-docx compatible source for .pptx/.docx/.potx/.dotx templates.

    python-pptx and python-docx reject .potx/.dotx strictly because of the OOXML main part
    content-type string in ``[Content_Types].xml``. For .potx/.dotx, rewrite that single
    content-type in an in-memory BytesIO copy so corporate templates load seamlessly.
    """
    ext = path.suffix.lower()
    if ext not in (".potx", ".dotx"):
        assert_safe_zip_size(path, max_bytes=_MAX_TEMPLATE_UNCOMPRESSED_BYTES)
        return str(path)

    replacements = {
        ".potx": (
            b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
            b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
        ),
        ".dotx": (
            b"application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
            b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        ),
    }
    old_ct, new_ct = replacements[ext]
    buf = io.BytesIO()
    total_bytes = 0
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.file_size > _MAX_TEMPLATE_UNCOMPRESSED_BYTES:
                raise ValueError(f"Template '{path.name}' exceeds 100 MB uncompressed safety limit")
            with zin.open(item, "r") as entry_fh:
                remaining = _MAX_TEMPLATE_UNCOMPRESSED_BYTES - total_bytes
                data = entry_fh.read(remaining + 1)
            total_bytes += len(data)
            if total_bytes > _MAX_TEMPLATE_UNCOMPRESSED_BYTES:
                raise ValueError(f"Template '{path.name}' exceeds 100 MB uncompressed safety limit")
            if item.filename == "[Content_Types].xml":
                data = data.replace(old_ct, new_ct)
            zout.writestr(item, data)
    buf.seek(0)
    return buf
