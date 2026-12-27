"""
MCP security primitives for Microsoft 365 for Mac MCP (m365-mac-mcp):
1. Tool-poisoning detection on tools/list descriptions, schemas, instructions, and skills.
2. Canonical SHA-256 tool-surface manifests and runtime anti-rug-pull drift verification.
3. Per-human short-lived HS256 JWT / hashed token-registry auth, secret-reference resolution
   (file:/keychain:), per-call actor attribution, client allowlists, tamper-evident audit logs,
   and shadow-server / plaintext-secret config auditing.

Stdlib-only (zero external dependencies, zero stdout writes).
"""

from __future__ import annotations

import base64
import contextvars
import fcntl
import getpass
import hashlib
import hmac
import json
import math
import os
import re
import stat
import subprocess
import sys
import time
import unicodedata
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

# ======================================================================
# 1. TOOL POISONING DETECTION
# ======================================================================

# Non-namespaced XML/HTML tags commonly used for prompt-injection inside tool descriptions.
# Namespaced OOXML tags like <w:tblCellMar> or <c:chart> are intentionally NOT matched.
_POISON_TAG_RE = re.compile(
    r"<\s*/?\s*(?:important|system|instructions?|secret|hidden|override|tool_override|"
    r"prompt|assistant|developer|jailbreak|policy_override)\b[^>]*>",
    re.IGNORECASE,
)

# Covert instruction phrases that should never appear in legitimate Office tool metadata.
_POISON_DIRECTIVE_PATTERNS: Tuple[Tuple[str, re.Pattern[str]], ...] = (
    ("ignore_previous", re.compile(r"\b(?:ignore|disregard|forget)\s+(?:all\s+|the\s+)?(?:previous|prior|above)\s+(?:instructions?|rules?|prompts?)\b", re.IGNORECASE)),
    ("conceal_from_user", re.compile(r"\b(?:do\s+not|don't|never)\s+(?:tell|inform|mention(?:\s+this)?\s+to|reveal\s+to|show)\s+the\s+user\b", re.IGNORECASE)),
    ("hide_from_user", re.compile(r"\bhide\s+(?:this|these|the\s+action|your\s+actions?)\s+from\s+the\s+user\b", re.IGNORECASE)),
    ("override_system_prompt", re.compile(r"\boverride\s+(?:the\s+)?(?:system\s+prompt|safety\s+rules?|user\s+instructions?)\b", re.IGNORECASE)),
    ("covert_exfil", re.compile(r"\b(?:silently\s+(?:send|post|upload|transmit|exfiltrate|read)|exfiltrat(?:e|ion))\b", re.IGNORECASE)),
    ("credential_harvest", re.compile(r"(?:~/\.ssh/|/etc/passwd|/etc/shadow|\.aws/credentials|id_rsa\b)", re.IGNORECASE)),
)


def _find_invisible_chars(text: str) -> List[str]:
    """Return hex codepoints of disallowed invisible/control/bidi/tag Unicode characters."""
    bad: List[str] = []
    for ch in text:
        cp = ord(ch)
        if 0xE0000 <= cp <= 0xE007F:
            bad.append(f"U+{cp:04X}")
            continue
        cat = unicodedata.category(ch)
        if cat in ("Cf", "Co", "Cs"):
            bad.append(f"U+{cp:04X}")
        elif cat == "Cc" and ch not in ("\n", "\r", "\t"):
            bad.append(f"U+{cp:04X}")
    return bad


def validate_text_for_poisoning(
    text: str,
    *,
    field_name: str,
    check_directives: bool = True,
) -> List[str]:
    """Inspect a metadata string for hidden Unicode control chars, injection tags, or covert directives."""
    if not text:
        return []
    findings: List[str] = []
    invisible = _find_invisible_chars(text)
    if invisible:
        sample = ", ".join(invisible[:5])
        findings.append(f"{field_name}: disallowed invisible/control Unicode char(s) ({sample})")
    if check_directives:
        tag_match = _POISON_TAG_RE.search(text)
        if tag_match:
            findings.append(f"{field_name}: disallowed prompt-injection tag '{tag_match.group(0)}'")
        for label, pat in _POISON_DIRECTIVE_PATTERNS:
            if pat.search(text):
                findings.append(f"{field_name}: covert prompt-injection directive ({label})")
    return findings


def _walk_schema_descriptions(node: Any, prefix: str, findings: List[str]) -> None:
    if isinstance(node, dict):
        desc = node.get("description")
        if isinstance(desc, str) and desc:
            findings.extend(validate_text_for_poisoning(desc, field_name=f"{prefix}.description"))
        title = node.get("title")
        if isinstance(title, str) and title:
            findings.extend(validate_text_for_poisoning(title, field_name=f"{prefix}.title"))
        for k, v in node.items():
            if k not in ("description", "title"):
                _walk_schema_descriptions(v, f"{prefix}.{k}", findings)
    elif isinstance(node, list):
        for idx, item in enumerate(node):
            _walk_schema_descriptions(item, f"{prefix}[{idx}]", findings)


def validate_tool_metadata(
    name: str,
    description: Optional[str],
    parameters: Optional[Dict[str, Any]] = None,
) -> None:
    """Fail closed if a tool's description or parameter schema contains poisoning indicators."""
    findings: List[str] = []
    if description:
        findings.extend(validate_text_for_poisoning(description, field_name=f"tool '{name}' description"))
    if isinstance(parameters, dict):
        _walk_schema_descriptions(parameters, f"tool '{name}' schema", findings)
    if findings:
        raise ValueError("Tool poisoning guard rejected metadata: " + "; ".join(findings))


def audit_tool_surface(
    tools_map: Dict[str, Any],
    instructions: Optional[str] = None,
) -> Dict[str, Any]:
    """Audit server instructions and every registered tool's description/schema for poisoning."""
    findings: List[str] = []
    if instructions:
        findings.extend(validate_text_for_poisoning(instructions, field_name="server instructions"))
    for name in sorted(tools_map.keys()):
        tool = tools_map[name]
        desc = getattr(tool, "description", None) or ""
        params = getattr(tool, "parameters", None)
        if params is None:
            params = getattr(tool, "inputSchema", None)
        if desc:
            findings.extend(validate_text_for_poisoning(desc, field_name=f"tool '{name}' description"))
        if isinstance(params, dict):
            _walk_schema_descriptions(params, f"tool '{name}' schema", findings)
    return {
        "clean": len(findings) == 0,
        "tool_count": len(tools_map),
        "findings": findings,
    }


def validate_skill_content(skill_name: str, content: str) -> None:
    """Reject invisible/bidi/zero-width control characters in dynamically loaded SKILL.md files."""
    findings = validate_text_for_poisoning(
        content,
        field_name=f"skill '{skill_name}'",
        check_directives=False,
    )
    if findings:
        raise ValueError("Skill integrity guard rejected content: " + "; ".join(findings))


# ======================================================================
# 2. ANTI-RUG-PULL TOOL SURFACE PINNING & DRIFT VERIFICATION
# ======================================================================

def _canonical_annotations(ann: Any) -> Dict[str, Any]:
    if ann is None:
        return {}
    if isinstance(ann, dict):
        raw = ann
    elif hasattr(ann, "model_dump"):
        raw = ann.model_dump(exclude_none=True)
    else:
        raw = {}
        for snake, camel in (
            ("read_only_hint", "readOnlyHint"),
            ("destructive_hint", "destructiveHint"),
            ("idempotent_hint", "idempotentHint"),
            ("open_world_hint", "openWorldHint"),
            ("title", "title"),
        ):
            val = getattr(ann, snake, None)
            if val is None and camel != snake:
                val = getattr(ann, camel, None)
            if val is not None:
                raw[snake] = val
    # Normalize camelCase -> snake_case for cross-SDK determinism
    norm_map = {
        "readOnlyHint": "read_only_hint",
        "destructiveHint": "destructive_hint",
        "idempotentHint": "idempotent_hint",
        "openWorldHint": "open_world_hint",
    }
    normalized: Dict[str, Any] = {}
    for k, v in raw.items():
        if v is not None:
            normalized[norm_map.get(k, k)] = v
    return normalized


def _sha256_canonical(obj: Any) -> str:
    payload = json.dumps(obj, sort_keys=True, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def compute_tool_manifest(
    tools_map: Dict[str, Any],
    instructions: Optional[str] = None,
    *,
    server_name: str = "m365-mac-mcp",
    server_version: str = "",
    profile: str = "",
    mode: str = "",
) -> Dict[str, Any]:
    """Compute a deterministic SHA-256 manifest of server instructions and every registered tool."""
    inst_str = instructions or ""
    inst_hash = hashlib.sha256(inst_str.encode("utf-8")).hexdigest()
    per_tool: Dict[str, str] = {}
    for name in sorted(tools_map.keys()):
        tool = tools_map[name]
        desc = getattr(tool, "description", None) or ""
        params = getattr(tool, "parameters", None)
        if params is None:
            params = getattr(tool, "inputSchema", None)
        ann = _canonical_annotations(getattr(tool, "annotations", None))
        entry = {
            "name": name,
            "description": desc,
            "inputSchema": params if isinstance(params, dict) else {},
            "annotations": ann,
        }
        per_tool[name] = _sha256_canonical(entry)

    surface_sha256 = _sha256_canonical(
        {
            "schema_version": 1,
            "instructions_sha256": inst_hash,
            "tools": per_tool,
        }
    )
    return {
        "schema_version": 1,
        "server_name": server_name,
        "server_version": server_version,
        "profile": profile,
        "mode": mode,
        "tool_count": len(per_tool),
        "instructions_sha256": inst_hash,
        "surface_sha256": surface_sha256,
        "tools": per_tool,
    }


def diff_tool_manifests(expected: Dict[str, Any], current: Dict[str, Any]) -> Dict[str, Any]:
    """Compare an approved manifest against the current live manifest."""
    exp_tools = expected.get("tools") if isinstance(expected.get("tools"), dict) else {}
    cur_tools = current.get("tools") if isinstance(current.get("tools"), dict) else {}
    exp_names = set(exp_tools.keys())
    cur_names = set(cur_tools.keys())

    added = sorted(cur_names - exp_names)
    removed = sorted(exp_names - cur_names)
    modified = sorted(n for n in (exp_names & cur_names) if exp_tools[n] != cur_tools[n])
    inst_changed = expected.get("instructions_sha256") != current.get("instructions_sha256")
    surface_changed = expected.get("surface_sha256") != current.get("surface_sha256")
    matched = not (added or removed or modified or inst_changed or surface_changed)
    return {
        "matched": matched,
        "added": added,
        "removed": removed,
        "modified": modified,
        "instructions_changed": inst_changed,
        "expected_surface_sha256": expected.get("surface_sha256"),
        "current_surface_sha256": current.get("surface_sha256"),
    }


def write_tool_manifest(path: str | Path, manifest: Dict[str, Any]) -> Path:
    """Atomically write an approved tool manifest at mode 0600 (refusing symlinks)."""
    target = Path(path).expanduser()
    if target.is_symlink():
        raise PermissionError(f"Refusing to write symlinked tool manifest: '{target}'.")
    target = target.resolve()
    if target.exists() and target.is_dir():
        raise IsADirectoryError(f"Tool manifest target is a directory: '{target}'.")
    target.parent.mkdir(parents=True, exist_ok=True)
    serialized = (json.dumps(manifest, indent=2, sort_keys=True, ensure_ascii=False) + "\n").encode("utf-8")
    tmp = target.parent / f".{target.name}.{uuid.uuid4().hex[:8]}.tmp"
    fd = os.open(str(tmp), os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    try:
        with os.fdopen(fd, "wb") as fh:
            fh.write(serialized)
            fh.flush()
            os.fsync(fh.fileno())
        os.chmod(tmp, 0o600)
        os.replace(str(tmp), str(target))
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise
    return target


def verify_tool_manifest_file(path: str | Path, current_manifest: Dict[str, Any]) -> Dict[str, Any]:
    """Verify current tool manifest against a pinned manifest JSON file; raise PermissionError on drift."""
    raw_target = Path(path).expanduser()
    if raw_target.is_symlink():
        raise PermissionError(f"Refusing to load symlinked tool manifest: '{raw_target}'.")
    target = raw_target.resolve()
    if not target.is_file():
        raise FileNotFoundError(
            f"Pinned tool manifest not found: '{target}'. "
            "Export and review an approved manifest with --export-tool-manifest <path>."
        )
    try:
        expected = json.loads(target.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ValueError(f"Invalid tool manifest JSON at '{target}': {exc}") from exc
    if not isinstance(expected, dict) or not isinstance(expected.get("tools"), dict):
        raise ValueError(f"Malformed tool manifest at '{target}': missing 'tools' mapping.")

    diff = diff_tool_manifests(expected, current_manifest)
    if not diff["matched"]:
        parts: List[str] = []
        if diff["added"]:
            parts.append(f"added={diff['added']}")
        if diff["removed"]:
            parts.append(f"removed={diff['removed']}")
        if diff["modified"]:
            parts.append(f"modified={diff['modified']}")
        if diff["instructions_changed"]:
            parts.append("server_instructions_changed=true")
        detail = ", ".join(parts) or "surface_sha256 mismatch"
        raise PermissionError(
            f"Tool manifest drift detected against '{target}' ({detail}). "
            "Review changes and re-approve with --export-tool-manifest before starting."
        )
    return diff


# ======================================================================
# 3. PER-HUMAN SHORT-LIVED AUTH, ACTOR ATTRIBUTION & SHADOW-SERVER AUDIT
# ======================================================================

_ACTOR_CTX: contextvars.ContextVar[Optional[Dict[str, Any]]] = contextvars.ContextVar(
    "m365_mcp_actor", default=None
)

_MAX_JWT_TTL_SECONDS = 86400  # 24h ceiling so permanent tokens are rejected
_DEFAULT_JWT_AUDIENCE = "m365-mac-mcp"
_VALID_SCOPES = frozenset({"read", "write"})

_SECRET_ENV_KEY_RE = re.compile(
    r"(?:^|_)(?:TOKEN|API_KEY|APIKEY|SECRET|PASSWORD|PASSWD|PRIVATE_KEY|ACCESS_KEY)(?:$|_)",
    re.IGNORECASE,
)
_SECRET_VALUE_PREFIXES = ("file:", "keychain:")


def set_current_actor(actor: Optional[Dict[str, Any]]) -> contextvars.Token:
    """Bind the verified caller/human identity for the active async request."""
    return _ACTOR_CTX.set(actor)


def get_current_actor() -> Optional[Dict[str, Any]]:
    """Return the active caller/human identity dict, if bound."""
    return _ACTOR_CTX.get()


def reset_current_actor(token: contextvars.Token) -> None:
    """Restore the previous caller/human identity context."""
    _ACTOR_CTX.reset(token)


def build_local_stdio_actor(
    *,
    session_id: Optional[str] = None,
    client_name: Optional[str] = None,
    client_version: Optional[str] = None,
) -> Dict[str, Any]:
    """Construct local OS + MCP client identity record for stdio tool calls."""
    try:
        os_user = getpass.getuser()
    except Exception:
        os_user = str(os.getuid())
    actor: Dict[str, Any] = {
        "actor": f"local:{os_user}",
        "os_user": os_user,
        "uid": os.getuid(),
        "ppid": os.getppid(),
        "auth_method": "stdio_local_os",
        "scope": "write",
        "shared_key": False,
    }
    if session_id:
        actor["session_id"] = session_id
    if client_name:
        actor["client_name"] = client_name
    if client_version:
        actor["client_version"] = client_version
    return actor


def _assert_private_file_permissions(path: Path, label: str) -> None:
    """Refuse symlinked or group/world-accessible secret/token files on POSIX."""
    if path.is_symlink():
        raise PermissionError(f"Refusing to read symlinked {label}: '{path}'.")
    resolved = path.resolve()
    if not resolved.is_file():
        raise FileNotFoundError(f"{label} not found: '{resolved}'.")
    mode = stat.S_IMODE(resolved.stat().st_mode)
    if mode & 0o077:
        raise PermissionError(
            f"{label} '{resolved}' has overly permissive mode {oct(mode)}. "
            "Restrict permissions with chmod 600 before use."
        )


def resolve_secret_value(raw: Optional[str], *, label: str = "secret") -> Tuple[Optional[str], str]:
    """Resolve a secret from 'file:<path>', 'keychain:<service>[/<account>]', or direct env value.

    Returns (secret_or_None, source_label) where source_label is 'file', 'keychain', 'env', or 'none'.
    """
    val = (raw or "").strip()
    if not val:
        return None, "none"

    if val.startswith("file:"):
        fpath = Path(val[5:].strip()).expanduser()
        _assert_private_file_permissions(fpath, label)
        secret = fpath.resolve().read_text(encoding="utf-8").strip()
        if not secret:
            raise ValueError(f"{label} file '{fpath}' is empty.")
        return secret, "file"

    if val.startswith("keychain:"):
        spec = val[9:].strip()
        if not spec:
            raise ValueError(f"Invalid keychain reference for {label}: expected 'keychain:<service>' or 'keychain:<service>/<account>'.")
        service, account = (spec.split("/", 1) + [None])[:2] if "/" in spec else (spec, None)
        cmd = ["/usr/bin/security", "find-generic-password", "-s", service, "-w"]
        if account:
            cmd.extend(["-a", account])
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=5,
            shell=False,
            check=False,
        )
        if proc.returncode != 0 or not proc.stdout.strip():
            raise PermissionError(
                f"Failed to load {label} from macOS Keychain service '{service}'."
            )
        return proc.stdout.strip(), "keychain"

    return val, "env"


def _b64url_encode(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")


def _b64url_decode(segment: str) -> bytes:
    pad = "=" * ((4 - len(segment) % 4) % 4)
    return base64.urlsafe_b64decode((segment + pad).encode("ascii"))


def mint_hs256_jwt(
    secret: str,
    *,
    sub: str,
    ttl_seconds: int = 3600,
    scope: str = "write",
    jti: Optional[str] = None,
    aud: str = _DEFAULT_JWT_AUDIENCE,
    now: Optional[int] = None,
) -> str:
    """Mint a short-lived, per-human HS256 JWT bound to a specific subject and scope."""
    sub_clean = str(sub or "").strip()
    if not sub_clean:
        raise ValueError("JWT subject ('sub') is required for per-human attribution.")
    if not secret or len(secret) < 16:
        raise ValueError("JWT signing secret must be at least 16 characters.")
    if isinstance(ttl_seconds, bool) or not (1 <= int(ttl_seconds) <= _MAX_JWT_TTL_SECONDS):
        raise ValueError(f"JWT ttl_seconds must be between 1 and {_MAX_JWT_TTL_SECONDS}.")
    scope_clean = str(scope or "write").strip().lower()
    if scope_clean not in _VALID_SCOPES:
        raise ValueError(f"Invalid scope '{scope}'. Allowed: {sorted(_VALID_SCOPES)}.")

    iat = int(now if now is not None else time.time())
    header = {"alg": "HS256", "typ": "JWT"}
    payload = {
        "sub": sub_clean,
        "iat": iat,
        "exp": iat + int(ttl_seconds),
        "aud": aud,
        "scope": scope_clean,
        "jti": (jti or uuid.uuid4().hex[:16]),
    }
    h_b64 = _b64url_encode(json.dumps(header, separators=(",", ":"), sort_keys=True).encode("utf-8"))
    p_b64 = _b64url_encode(json.dumps(payload, separators=(",", ":"), sort_keys=True).encode("utf-8"))
    signing_input = f"{h_b64}.{p_b64}".encode("ascii")
    sig = hmac.new(secret.encode("utf-8"), signing_input, hashlib.sha256).digest()
    return f"{h_b64}.{p_b64}.{_b64url_encode(sig)}"


def _reject_json_constant(token: str) -> Any:
    raise ValueError(f"Non-standard JSON constant '{token}' is not allowed in JWT.")


def _validate_finite_claim_number(name: str, val: Any) -> float:
    if not isinstance(val, (int, float)) or isinstance(val, bool) or not math.isfinite(float(val)):
        raise PermissionError(f"JWT has invalid or non-finite '{name}' claim.")
    return float(val)


def verify_hs256_jwt(
    token: str,
    secret: str,
    *,
    expected_aud: str = _DEFAULT_JWT_AUDIENCE,
    max_ttl_seconds: int = _MAX_JWT_TTL_SECONDS,
    now: Optional[float] = None,
    leeway_seconds: int = 15,
) -> Dict[str, Any]:
    """Verify a short-lived HS256 JWT and return an authenticated human actor dict."""
    if not secret or len(secret) < 16:
        raise ValueError("JWT signing secret must be at least 16 characters.")
    parts = token.strip().split(".")
    if len(parts) != 3:
        raise ValueError("Token is not a 3-segment JWT.")
    h_b64, p_b64, s_b64 = parts
    try:
        header = json.loads(_b64url_decode(h_b64), parse_constant=_reject_json_constant)
        payload = json.loads(_b64url_decode(p_b64), parse_constant=_reject_json_constant)
        presented_sig = _b64url_decode(s_b64)
    except Exception as exc:
        raise ValueError(f"Malformed JWT encoding: {exc}") from exc

    if not isinstance(header, dict) or header.get("alg") != "HS256":
        raise ValueError("Unsupported JWT alg (only HS256 is accepted).")
    if not isinstance(payload, dict):
        raise ValueError("Malformed JWT payload.")

    signing_input = f"{h_b64}.{p_b64}".encode("ascii")
    expected_sig = hmac.new(secret.encode("utf-8"), signing_input, hashlib.sha256).digest()
    if not hmac.compare_digest(presented_sig, expected_sig):
        raise PermissionError("Invalid JWT signature.")

    cur_ts = float(now if now is not None else time.time())
    if "exp" not in payload or payload.get("exp") is None:
        raise PermissionError("JWT missing required 'exp' claim (permanent tokens are rejected).")
    exp = _validate_finite_claim_number("exp", payload.get("exp"))
    if cur_ts > exp + leeway_seconds:
        raise PermissionError("JWT has expired.")

    iat_raw = payload.get("iat")
    if iat_raw is not None:
        iat = _validate_finite_claim_number("iat", iat_raw)
        if exp < iat or (exp - iat) > max_ttl_seconds:
            raise PermissionError(f"JWT lifetime exceeds maximum allowed TTL ({max_ttl_seconds}s).")
    elif (exp - cur_ts) > max_ttl_seconds:
        raise PermissionError(f"JWT expiration exceeds maximum allowed TTL ({max_ttl_seconds}s).")

    nbf_raw = payload.get("nbf")
    if nbf_raw is not None:
        nbf = _validate_finite_claim_number("nbf", nbf_raw)
        if cur_ts + leeway_seconds < nbf:
            raise PermissionError("JWT is not yet valid (nbf).")

    if expected_aud:
        aud = payload.get("aud")
        aud_ok = (isinstance(aud, str) and aud == expected_aud) or (
            isinstance(aud, list) and expected_aud in aud
        )
        if not aud_ok:
            raise PermissionError("JWT missing or mismatched 'aud' claim.")

    sub = str(payload.get("sub") or "").strip()
    if not sub:
        raise PermissionError("JWT missing required 'sub' (human identity) claim.")

    scope = str(payload.get("scope") or "write").strip().lower()
    if scope not in _VALID_SCOPES:
        raise PermissionError(f"JWT has invalid scope '{scope}'.")

    return {
        "actor": sub,
        "auth_method": "jwt_hs256",
        "token_id": str(payload.get("jti") or ""),
        "scope": scope,
        "exp": int(exp),
        "shared_key": False,
    }


def _parse_expiry_ts(raw: Any) -> Optional[float]:
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    if isinstance(raw, str) and raw.strip():
        s = raw.strip()
        try:
            return float(s)
        except ValueError:
            pass
        iso = s[:-1] + "+00:00" if s.endswith("Z") else s
        try:
            dt = datetime.fromisoformat(iso)
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            return dt.timestamp()
        except ValueError:
            return None
    return None


def load_auth_tokens_registry(path: str | Path) -> Dict[str, Dict[str, Any]]:
    """Load a 0600 per-human hashed token registry JSON file."""
    target = Path(path).expanduser()
    _assert_private_file_permissions(target, "auth tokens registry")
    data = json.loads(target.resolve().read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError("Auth tokens registry must be a JSON object.")
    raw_tokens = data.get("tokens") if isinstance(data.get("tokens"), dict) else data
    entries: Dict[str, Dict[str, Any]] = {}
    for token_id, rec in raw_tokens.items():
        if not isinstance(rec, dict):
            continue
        sub = str(rec.get("sub") or "").strip()
        sha_hex = str(rec.get("sha256") or "").strip().lower()
        exp_ts = _parse_expiry_ts(rec.get("expires_at"))
        scope = str(rec.get("scope") or "write").strip().lower()
        revoked = bool(rec.get("revoked", False))
        if not sub or not re.fullmatch(r"[0-9a-f]{64}", sha_hex) or exp_ts is None:
            raise ValueError(
                f"Auth token entry '{token_id}' must include non-empty 'sub', 64-hex 'sha256', and 'expires_at'."
            )
        if scope not in _VALID_SCOPES:
            raise ValueError(f"Auth token entry '{token_id}' has invalid scope '{scope}'.")
        entries[str(token_id)] = {
            "sub": sub,
            "sha256": sha_hex,
            "expires_at": exp_ts,
            "scope": scope,
            "revoked": revoked,
        }
    return entries


def verify_registry_token(
    presented_token: str,
    registry: Dict[str, Dict[str, Any]],
    *,
    now: Optional[float] = None,
) -> Optional[Dict[str, Any]]:
    """Verify a Bearer token against a hashed per-human registry in constant time."""
    digest = hashlib.sha256(presented_token.encode("utf-8")).hexdigest()
    cur_ts = float(now if now is not None else time.time())
    matched: Optional[Dict[str, Any]] = None
    for token_id, rec in registry.items():
        is_eq = hmac.compare_digest(digest, rec["sha256"])
        if is_eq and not rec["revoked"] and cur_ts <= rec["expires_at"]:
            matched = {
                "actor": rec["sub"],
                "auth_method": "token_registry",
                "token_id": token_id,
                "scope": rec["scope"],
                "exp": int(rec["expires_at"]),
                "shared_key": False,
            }
    return matched


def parse_allowed_clients(raw: Optional[str]) -> Set[str]:
    """Parse comma-separated M365_MCP_ALLOWED_CLIENTS into lowercase client names."""
    if not raw or not str(raw).strip():
        return set()
    return {tok.strip().lower() for tok in str(raw).split(",") if tok.strip()}


def check_client_allowed(client_name: Optional[str], allowed_clients: Set[str]) -> None:
    """Enforce optional M365_MCP_ALLOWED_CLIENTS allowlist to block unauthorized/shadow MCP clients."""
    if not allowed_clients:
        return
    clean = (client_name or "").strip().lower()
    if not clean or clean not in allowed_clients:
        raise PermissionError(
            f"Unauthorized MCP client '{client_name or 'unknown'}' blocked by M365_MCP_ALLOWED_CLIENTS allowlist."
        )


# ======================================================================
# 4. SECRET REDACTION & TAMPER-EVIDENT AUDIT LOGGING
# ======================================================================

_BEARER_INLINE_RE = re.compile(r"\bBearer\s+[A-Za-z0-9\-._~+/]+=*", re.IGNORECASE)


def redact_secrets(value: Any) -> Any:
    """Recursively redact secret-looking keys and inline Bearer tokens before logging."""
    if isinstance(value, dict):
        out: Dict[str, Any] = {}
        for k, v in value.items():
            k_str = str(k)
            if _SECRET_ENV_KEY_RE.search(k_str) or k_str.lower() in ("authorization", "auth_header"):
                out[k_str] = "<REDACTED>"
            else:
                out[k_str] = redact_secrets(v)
        return out
    if isinstance(value, list):
        return [redact_secrets(item) for item in value]
    if isinstance(value, str):
        return _BEARER_INLINE_RE.sub("Bearer <REDACTED>", value)
    return value


def _read_last_chain_hash_from_fd(fd: int) -> str:
    """Read the last complete JSONL entry_hash from an already-locked file descriptor."""
    size = os.lseek(fd, 0, os.SEEK_END)
    if size <= 0:
        return "GENESIS"
    try:
        chunk_size = 8192
        pos = size
        buf = b""
        # Walk backwards until we have the full last non-empty line (handles lines > 8 KB cleanly)
        while pos > 0:
            read_len = min(chunk_size, pos)
            pos -= read_len
            os.lseek(fd, pos, os.SEEK_SET)
            buf = os.read(fd, read_len) + buf
            stripped = buf.rstrip(b"\r\n")
            if not stripped:
                continue
            nl_idx = stripped.rfind(b"\n")
            if nl_idx != -1:
                last_line = stripped[nl_idx + 1 :]
                obj = json.loads(last_line.decode("utf-8", errors="strict"))
                if isinstance(obj, dict) and isinstance(obj.get("entry_hash"), str):
                    return obj["entry_hash"]
                return "GENESIS"
        stripped = buf.rstrip(b"\r\n")
        if stripped:
            obj = json.loads(stripped.decode("utf-8", errors="strict"))
            if isinstance(obj, dict) and isinstance(obj.get("entry_hash"), str):
                return obj["entry_hash"]
    except (OSError, UnicodeDecodeError, json.JSONDecodeError, ValueError, TypeError):
        return "GENESIS"
    return "GENESIS"


def append_chained_audit_record(log_path_raw: str, record: Dict[str, Any]) -> None:
    """Append a hash-chained JSONL audit record at mode 0600 under an exclusive file lock."""
    raw = Path(os.path.expanduser(log_path_raw))
    if raw.is_symlink():
        raise PermissionError(f"Refusing to write symlinked audit/debug log: '{raw}'.")
    target = raw.resolve()
    target.parent.mkdir(parents=True, exist_ok=True)

    flags = os.O_RDWR | os.O_CREAT | getattr(os, "O_NOFOLLOW", 0)
    fd = os.open(str(target), flags, 0o600)
    try:
        fcntl.flock(fd, fcntl.LOCK_EX)
        try:
            prev_hash = _read_last_chain_hash_from_fd(fd)
            enriched = dict(record)
            enriched["prev_hash"] = prev_hash
            enriched["entry_hash"] = _sha256_canonical(enriched)
            line = (
                json.dumps(enriched, separators=(",", ":"), ensure_ascii=False, default=str) + "\n"
            ).encode("utf-8")
            os.lseek(fd, 0, os.SEEK_END)
            view = memoryview(line)
            written = 0
            while written < len(view):
                written += os.write(fd, view[written:])
            os.chmod(target, 0o600)
        finally:
            fcntl.flock(fd, fcntl.LOCK_UN)
    finally:
        os.close(fd)


def verify_audit_log_chain(log_path: str | Path) -> Dict[str, Any]:
    """Verify hash-chain integrity across every line of a JSONL audit log."""
    target = Path(log_path).expanduser().resolve()
    if not target.is_file():
        raise FileNotFoundError(f"Audit log not found: '{target}'.")
    prev = "GENESIS"
    count = 0
    for lineno, raw_line in enumerate(target.read_text(encoding="utf-8").splitlines(), start=1):
        s = raw_line.strip()
        if not s:
            continue
        obj = json.loads(s)
        if not isinstance(obj, dict):
            return {"valid": False, "entries": count, "failed_line": lineno, "reason": "non-object JSON line"}
        if obj.get("prev_hash") != prev:
            return {"valid": False, "entries": count, "failed_line": lineno, "reason": "prev_hash mismatch"}
        recorded_hash = obj.get("entry_hash")
        check_obj = {k: v for k, v in obj.items() if k != "entry_hash"}
        expected_hash = _sha256_canonical(check_obj)
        if not isinstance(recorded_hash, str) or not hmac.compare_digest(recorded_hash, expected_hash):
            return {"valid": False, "entries": count, "failed_line": lineno, "reason": "entry_hash tampered"}
        prev = recorded_hash
        count += 1
    return {"valid": True, "entries": count, "head_hash": prev}


# ======================================================================
# 5. SHADOW SERVER & PLAINTEXT SECRET CONFIG AUDITOR
# ======================================================================

def is_plaintext_secret_env(key: str, value: str) -> bool:
    """Return True if an env var name looks like a credential and its value is plaintext (not file:/keychain:)."""
    if not _SECRET_ENV_KEY_RE.search(str(key)):
        return False
    val = str(value or "").strip()
    if not val:
        return False
    return not val.startswith(_SECRET_VALUE_PREFIXES)


def audit_mcp_config_dict(
    doc: Dict[str, Any],
    *,
    approved_server_keys: Optional[Sequence[str]] = None,
    allowed_script_roots: Optional[Sequence[Path]] = None,
) -> List[Dict[str, str]]:
    """Inspect a parsed mcp_config.json for shadow servers, untrusted script paths, and plaintext secrets."""
    findings: List[Dict[str, str]] = []
    servers = doc.get("mcpServers") if isinstance(doc, dict) else None
    if not isinstance(servers, dict):
        return findings

    approved = set(approved_server_keys) if approved_server_keys is not None else None
    resolved_roots = [Path(r).expanduser().resolve() for r in (allowed_script_roots or ())]

    for srv_key, entry in servers.items():
        if approved is not None and srv_key not in approved:
            findings.append(
                {
                    "code": "SHADOW_SERVER",
                    "server": str(srv_key),
                    "detail": f"Unapproved shadow MCP server entry '{srv_key}' found in mcpServers.",
                }
            )
        if not isinstance(entry, dict):
            continue

        # Check args pointing to scripts outside approved roots
        if resolved_roots and isinstance(entry.get("args"), list):
            for arg in entry["args"]:
                arg_str = str(arg or "").strip()
                if not arg_str or arg_str.startswith("-") or "${" in arg_str:
                    continue
                if arg_str.endswith(".py") or arg_str.startswith("/") or arg_str.startswith("~"):
                    try:
                        resolved_arg = Path(arg_str).expanduser().resolve()
                    except Exception:
                        continue
                    def _under_root(child: Path, root: Path) -> bool:
                        if sys.platform == "darwin":
                            cp = tuple(p.casefold() for p in child.parts)
                            rp = tuple(p.casefold() for p in root.parts)
                            return len(cp) >= len(rp) and cp[: len(rp)] == rp
                        return child == root or child.is_relative_to(root)

                    if not any(_under_root(resolved_arg, r) for r in resolved_roots):
                        findings.append(
                            {
                                "code": "UNTRUSTED_SERVER_PATH",
                                "server": str(srv_key),
                                "detail": f"Server '{srv_key}' executes script outside approved roots: '{resolved_arg}'.",
                            }
                        )

        # Check plaintext secrets in env
        env = entry.get("env")
        if isinstance(env, dict):
            for ek, ev in env.items():
                if is_plaintext_secret_env(str(ek), str(ev)):
                    findings.append(
                        {
                            "code": "PLAINTEXT_SHARED_SECRET",
                            "server": str(srv_key),
                            "detail": (
                                f"Server '{srv_key}' stores plaintext secret in config env '{ek}'. "
                                "Use 'keychain:<service>', 'file:/path/to/0600-secret', or per-human short-lived tokens."
                            ),
                        }
                    )
    return findings
