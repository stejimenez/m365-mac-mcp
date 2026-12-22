"""
Configuration management for Microsoft 365 for Mac MCP (m365-mac-mcp).
"""

import io
import json
import os
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional, Sequence, Union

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


def resolve_template_path(
    explicit_path: Optional[str],
    default_env_var: str,
    allowed_extensions: Sequence[str] = (".pptx", ".potx", ".docx", ".dotx"),
) -> Optional[Path]:
    """Resolve an explicit or default corporate template path.

    Resolution order:
    1. ``explicit_path`` (if provided): treated as a direct path if it exists, or looked up
       inside ``M365_MCP_TEMPLATES_DIR`` when given as a bare filename/relative path.
    2. ``os.getenv(default_env_var)`` (e.g. ``M365_MCP_PPT_TEMPLATE`` or
       ``M365_MCP_WORD_TEMPLATE``): resolved the same way against ``M365_MCP_TEMPLATES_DIR``.
    3. ``None`` when neither is configured (blank default).
    """
    raw = (explicit_path or "").strip()
    is_explicit = bool(raw)
    if not raw:
        cfg_key = {
            "M365_MCP_PPT_TEMPLATE": "ppt_template",
            "M365_MCP_WORD_TEMPLATE": "word_template",
        }.get(default_env_var)
        raw = str(os.getenv(default_env_var) or (DEFAULT_CONFIG.get(cfg_key) if cfg_key else "") or "").strip()
    if not raw:
        return None

    templates_dir_raw = str(DEFAULT_CONFIG.get("templates_dir") or "").strip()
    templates_dir = Path(templates_dir_raw).expanduser().resolve() if templates_dir_raw else None

    candidate = Path(raw).expanduser()
    resolved: Optional[Path] = None
    if candidate.is_absolute():
        if candidate.exists():
            resolved = candidate.resolve()
    else:
        if templates_dir is not None and (templates_dir / candidate).exists():
            resolved = (templates_dir / candidate).resolve()
        elif candidate.exists():
            resolved = candidate.resolve()

    if resolved is None:
        if is_explicit:
            hint = f" (also checked M365_MCP_TEMPLATES_DIR='{templates_dir}')" if templates_dir else ""
            raise FileNotFoundError(f"Template file not found: '{raw}'{hint}")
        # Default env var points to missing file — fall back gracefully rather than breaking creation
        return None

    ext = resolved.suffix.lower()
    allowed_lower = {e.lower() for e in allowed_extensions}
    if allowed_lower and ext not in allowed_lower:
        raise ValueError(
            f"Unsupported template extension '{ext}' for '{resolved.name}'. "
            f"Allowed: {sorted(allowed_lower)}"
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
