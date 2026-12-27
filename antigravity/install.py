#!/usr/bin/env python3
"""
Zero-dependency Antigravity installer and updater for m365-mac-mcp:
  1. Sjr Excel 365 Mac MCP plugin (`excel-365-mac-mcp-sjr` + Excel MCP Settings left-panel app)
  2. Sjr Word and PPT 365 MCP plugin (`word-ppt-365-mcp-sjr` + Word and PPT MCP Settings left-panel app)
  3. Office 365 Work Agent Workspace Initializer skill (`/sjr-agwsofficeinit`)

Features:
  - Auto-detects the m365-mac-mcp repository root and Python virtual environment.
  - Renders `mcp_config.json` from anonymized `mcp_config.example.json` templates at mode 0600.
  - Preserves existing user `env` and `timeoutSeconds` overrides on updates (unless `--reset-config`).
  - Never modifies Antigravity's internal `~/.gemini/config/config.json`.
"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from typing import Any
import uuid

ANTIGRAVITY_DIR = Path(__file__).resolve().parent
REPO_ROOT = ANTIGRAVITY_DIR.parent
PLUGIN_SLUGS = ("excel-365-mac-mcp-sjr", "word-ppt-365-mcp-sjr")
SKILL_SLUG = "sjr-agwsofficeinit"
PRIMARY_SERVER_KEYS = {
    "excel-365-mac-mcp-sjr": "excel",
    "word-ppt-365-mcp-sjr": "word-ppt",
}


def _detect_python_bin(
    *,
    repo_root: Path,
    home_dir: Path,
    explicit_python: str | None = None,
    explicit_venv: str | None = None,
) -> Path | None:
    candidates: list[Path] = []
    if explicit_python:
        candidates.append(Path(explicit_python).expanduser())
    if explicit_venv:
        venv_p = Path(explicit_venv).expanduser()
        candidates.append(venv_p / "bin" / "python" if venv_p.is_dir() else venv_p)

    # Standard local runtime locations
    candidates.append(home_dir / "runtimes" / "mcp-servers" / "office-mac-mcp" / ".venv" / "bin" / "python")
    candidates.append(repo_root / ".venv" / "bin" / "python")

    env_venv = os.environ.get("VIRTUAL_ENV", "").strip()
    if env_venv:
        candidates.append(Path(env_venv).expanduser() / "bin" / "python")

    for cand in candidates:
        if cand.is_file() and os.access(cand, os.X_OK):
            # Keep symlink path (do not `.resolve()` to Homebrew base binary, or venv site-packages won't load!)
            return cand.absolute()
    return None


def _verify_python_imports(python_bin: Path) -> tuple[bool, str]:
    check_code = "import mcp, openpyxl, docx, pptx; print('OK')"
    try:
        proc = subprocess.run(
            [str(python_bin), "-c", check_code],
            capture_output=True,
            text=True,
            timeout=15,
            check=False,
        )
        if proc.returncode == 0 and "OK" in proc.stdout:
            return True, "All required MCP and Office Python packages verified."
        err = (proc.stderr or proc.stdout or "Unknown import error").strip()
        return False, err
    except Exception as exc:
        return False, str(exc)


def _atomic_write_0600(target: Path, content: str) -> None:
    if target.is_symlink():
        raise PermissionError(f"Refusing to write symlinked target: '{target}'.")
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = target.parent / f".{target.name}.{uuid.uuid4().hex}.tmp"
    fd = os.open(str(tmp_path), os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(content)
            fh.flush()
            os.fsync(fh.fileno())
        os.chmod(tmp_path, 0o600)
        os.replace(tmp_path, target)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


def _render_mcp_config(
    *,
    template_path: Path,
    existing_config_path: Path,
    python_bin: Path,
    repo_root: Path,
    server_key: str,
    reset_config: bool,
) -> dict[str, Any]:
    raw_tpl = template_path.read_text(encoding="utf-8")
    rendered_doc: dict[str, Any] = json.loads(raw_tpl)
    servers = rendered_doc.get("mcpServers", {})

    for key, entry in servers.items():
        if not isinstance(entry, dict):
            continue
        if entry.get("command") == "{{PYTHON_BIN}}":
            entry["command"] = str(python_bin)
        if entry.get("cwd") == "{{REPO_ROOT}}":
            entry["cwd"] = str(repo_root)
        if isinstance(entry.get("args"), list):
            entry["args"] = [
                str(arg).replace("{{REPO_ROOT}}", str(repo_root)).replace("{{PYTHON_BIN}}", str(python_bin))
                for arg in entry["args"]
            ]

    if not reset_config and existing_config_path.is_file() and not existing_config_path.is_symlink():
        try:
            existing_doc = json.loads(existing_config_path.read_text(encoding="utf-8"))
            existing_servers = existing_doc.get("mcpServers") if isinstance(existing_doc, dict) else None
            existing_srv = existing_servers.get(server_key) if isinstance(existing_servers, dict) else None
            target_srv = servers.get(server_key)
            if isinstance(existing_srv, dict) and isinstance(target_srv, dict):
                raw_to = existing_srv.get("timeoutSeconds")
                if isinstance(raw_to, int) and not isinstance(raw_to, bool):
                    target_srv["timeoutSeconds"] = raw_to
                existing_env = existing_srv.get("env")
                merged_env = dict(target_srv.get("env") or {})
                if isinstance(existing_env, dict):
                    for ek, ev in existing_env.items():
                        if isinstance(ek, str) and isinstance(ev, str):
                            merged_env[ek] = ev
                target_srv["env"] = merged_env
        except (OSError, json.JSONDecodeError) as exc:
            print(f"Warning: could not merge existing '{existing_config_path}': {exc}", file=sys.stderr)

    return rendered_doc


def _copy_tree_clean(src_dir: Path, dst_dir: Path, *, skip_names: set[str] | None = None) -> list[str]:
    skipped = skip_names or set()
    copied: list[str] = []
    for item in sorted(src_dir.rglob("*")):
        if item.name in skipped or item.name == "__pycache__" or item.suffix == ".pyc" or item.name == ".DS_Store":
            continue
        if "__pycache__" in item.parts:
            continue
        rel = item.relative_to(src_dir)
        dest = dst_dir / rel
        if item.is_dir():
            dest.mkdir(parents=True, exist_ok=True)
        elif item.is_file():
            dest.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(item, dest)
            if dest.suffix == ".py" and ("scripts" in rel.parts or dest.name == "server.py"):
                os.chmod(dest, 0o755)
            copied.append(str(dest))
    return copied


def _audit_installed_configs(*, config_dir: Path, repo_root: Path) -> list[dict[str, str]]:
    """Audit installed plugin mcp_config.json files for shadow servers, untrusted script paths, and plaintext secrets."""
    src_dir = str(repo_root / "src")
    if src_dir not in sys.path:
        sys.path.insert(0, src_dir)
    from utils.mcp_security import audit_mcp_config_dict

    findings: list[dict[str, str]] = []
    plugins_root = config_dir / "plugins"
    for slug in PLUGIN_SLUGS:
        pdir = plugins_root / slug
        cfg_p = pdir / "mcp_config.json"
        if cfg_p.is_symlink():
            findings.append(
                {
                    "plugin": slug,
                    "code": "SYMLINKED_CONFIG",
                    "server": slug,
                    "detail": f"Refusing symlinked mcp_config.json at '{cfg_p}'.",
                }
            )
            continue
        if not cfg_p.is_file():
            continue
        try:
            doc = json.loads(cfg_p.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            findings.append(
                {
                    "plugin": slug,
                    "code": "INVALID_CONFIG_JSON",
                    "server": slug,
                    "detail": f"Malformed mcp_config.json at '{cfg_p}': {exc}",
                }
            )
            continue
        approved_keys = (PRIMARY_SERVER_KEYS[slug], "settings")
        allowed_roots = (repo_root, pdir)
        for item in audit_mcp_config_dict(
            doc,
            approved_server_keys=approved_keys,
            allowed_script_roots=allowed_roots,
        ):
            findings.append({"plugin": slug, **item})
    return findings


def run_security_audit(*, config_dir: Path, repo_root: Path, python_bin: Path | None) -> int:
    """Run shadow-server, plaintext-secret, and tool-poisoning audit across installed plugins and MCP server."""
    config_findings = _audit_installed_configs(config_dir=config_dir, repo_root=repo_root)
    server_audit: dict[str, Any] | None = None
    server_ok = False
    if python_bin is not None:
        proc = subprocess.run(
            [str(python_bin), str(repo_root / "src" / "m365_mac_mcp_server.py"), "--audit-security"],
            capture_output=True,
            text=True,
            timeout=20,
            shell=False,
            check=False,
        )
        raw_out = (proc.stderr or proc.stdout or "").strip()
        if proc.returncode == 0 and raw_out:
            try:
                # Extract the trailing JSON object (ignore any startup log lines on stderr)
                start_idx = raw_out.find("{")
                server_audit = json.loads(raw_out[start_idx:] if start_idx >= 0 else raw_out)
                server_ok = server_audit.get("status") == "clean"
            except json.JSONDecodeError:
                server_audit = {"status": "error", "detail": raw_out[:300]}
        else:
            server_audit = {"status": "error", "detail": raw_out[:300]}
    else:
        server_audit = {"status": "skipped", "detail": "No virtual environment Python detected."}
        server_ok = True

    clean = (len(config_findings) == 0) and server_ok
    report = {
        "status": "clean" if clean else "findings_detected",
        "config_findings": config_findings,
        "server_audit": server_audit,
    }
    print(json.dumps(report, indent=2))
    return 0 if clean else 1


def run_check(*, config_dir: Path, repo_root: Path, python_bin: Path | None) -> int:
    plugins_root = config_dir / "plugins"
    skills_root = config_dir / "skills"
    security_findings = _audit_installed_configs(config_dir=config_dir, repo_root=repo_root)
    report: dict[str, Any] = {
        "repo_root": str(repo_root),
        "server_entrypoint_exists": (repo_root / "src" / "m365_mac_mcp_server.py").is_file(),
        "detected_python": str(python_bin) if python_bin else None,
        "config_dir": str(config_dir),
        "plugins": {},
        "skill": {
            "slug": SKILL_SLUG,
            "installed": (skills_root / SKILL_SLUG / "SKILL.md").is_file(),
            "path": str(skills_root / SKILL_SLUG),
        },
        "security_findings": security_findings,
    }
    if python_bin is not None:
        ok, msg = _verify_python_imports(python_bin)
        report["python_imports_ok"] = ok
        report["python_imports_detail"] = msg
    else:
        report["python_imports_ok"] = False
        report["python_imports_detail"] = "No virtual environment Python detected."

    for slug in PLUGIN_SLUGS:
        pdir = plugins_root / slug
        report["plugins"][slug] = {
            "installed": (pdir / "plugin.json").is_file() and (pdir / "mcp_config.json").is_file(),
            "settings_app_present": (pdir / "app" / "server.py").is_file() and (pdir / "app" / "app.html").is_file(),
            "path": str(pdir),
        }

    print(json.dumps(report, indent=2))
    all_ready = (
        report["server_entrypoint_exists"]
        and report["python_imports_ok"]
        and report["skill"]["installed"]
        and len(security_findings) == 0
        and all(p["installed"] and p["settings_app_present"] for p in report["plugins"].values())
    )
    return 0 if all_ready else 1


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Install or update Antigravity plugins, Settings UI apps, and /sjr-agwsofficeinit for m365-mac-mcp."
    )
    parser.add_argument("--config-dir", default=None, help="Override ~/.gemini/config target directory.")
    parser.add_argument("--venv", default=None, help="Path to Python virtual environment folder (e.g. .venv).")
    parser.add_argument("--python", default=None, help="Explicit path to Python interpreter inside venv.")
    parser.add_argument("--check", action="store_true", help="Inspect current Antigravity installation status only.")
    parser.add_argument(
        "--audit-security",
        action="store_true",
        help="Audit installed mcp_config.json files for shadow servers/plaintext secrets and run server tool-poisoning audit.",
    )
    parser.add_argument("--dry-run", action="store_true", help="Preview installation paths without writing files.")
    parser.add_argument(
        "--reset-config",
        action="store_true",
        help="Reset plugin mcp_config.json env vars to template defaults instead of preserving local overrides.",
    )
    parser.add_argument("--skip-import-check", action="store_true", help="Skip verifying Python package imports.")
    parser.add_argument("--uninstall", action="store_true", help="Remove installed plugins and /sjr-agwsofficeinit skill.")
    args = parser.parse_args(argv)

    home_dir = Path.home().resolve()
    config_dir = Path(args.config_dir).expanduser().resolve() if args.config_dir else (home_dir / ".gemini" / "config")
    plugins_dst_root = config_dir / "plugins"
    skills_dst_root = config_dir / "skills"

    if not (REPO_ROOT / "src" / "m365_mac_mcp_server.py").is_file():
        print(f"ERROR: Could not locate src/m365_mac_mcp_server.py under '{REPO_ROOT}'.", file=sys.stderr)
        return 2

    if args.uninstall:
        removed: list[str] = []
        for slug in PLUGIN_SLUGS:
            target = plugins_dst_root / slug
            if target.is_symlink() or target.exists():
                if not args.dry_run:
                    if target.is_symlink():
                        target.unlink()
                    else:
                        shutil.rmtree(target)
                removed.append(str(target))
        skill_target = skills_dst_root / SKILL_SLUG
        if skill_target.is_symlink() or skill_target.exists():
            if not args.dry_run:
                if skill_target.is_symlink():
                    skill_target.unlink()
                else:
                    shutil.rmtree(skill_target)
            removed.append(str(skill_target))
        print(json.dumps({"status": "dry_run_uninstall" if args.dry_run else "uninstalled", "removed": removed}, indent=2))
        return 0

    python_bin = _detect_python_bin(
        repo_root=REPO_ROOT,
        home_dir=home_dir,
        explicit_python=args.python,
        explicit_venv=args.venv,
    )

    if args.check:
        return run_check(config_dir=config_dir, repo_root=REPO_ROOT, python_bin=python_bin)
    if args.audit_security:
        return run_security_audit(config_dir=config_dir, repo_root=REPO_ROOT, python_bin=python_bin)

    if python_bin is None:
        print(
            "ERROR: No Python virtual environment found.\n"
            f"Create one first:\n"
            f"  cd \"{REPO_ROOT}\"\n"
            f"  python3 -m venv .venv\n"
            f"  .venv/bin/pip install -r requirements.txt -r requirements-frontier.txt\n"
            f"Then re-run: python3 antigravity/install.py",
            file=sys.stderr,
        )
        return 1

    if not args.skip_import_check:
        ok, detail = _verify_python_imports(python_bin)
        if not ok:
            print(
                f"ERROR: Python environment '{python_bin}' is missing required packages ({detail}).\n"
                f"Install dependencies:\n"
                f"  \"{python_bin}\" -m pip install -r \"{REPO_ROOT}/requirements.txt\" -r \"{REPO_ROOT}/requirements-frontier.txt\"",
                file=sys.stderr,
            )
            return 1

    summary: dict[str, Any] = {
        "status": "dry_run" if args.dry_run else "installed",
        "repo_root": str(REPO_ROOT),
        "python_bin": str(python_bin),
        "config_dir": str(config_dir),
        "plugins": {},
        "skill": {},
    }

    for slug in PLUGIN_SLUGS:
        src_pdir = ANTIGRAVITY_DIR / "plugins" / slug
        dst_pdir = plugins_dst_root / slug
        tpl_cfg = src_pdir / "mcp_config.example.json"
        dst_cfg = dst_pdir / "mcp_config.json"
        server_key = PRIMARY_SERVER_KEYS[slug]

        had_existing_cfg = dst_cfg.is_file() and not dst_cfg.is_symlink()
        rendered_cfg = _render_mcp_config(
            template_path=tpl_cfg,
            existing_config_path=dst_cfg,
            python_bin=python_bin,
            repo_root=REPO_ROOT,
            server_key=server_key,
            reset_config=args.reset_config,
        )

        if not args.dry_run:
            _copy_tree_clean(src_pdir, dst_pdir, skip_names={"mcp_config.example.json"})
            shared_dir = ANTIGRAVITY_DIR / "shared"
            if shared_dir.is_dir():
                _copy_tree_clean(shared_dir, dst_pdir / "app")
            if had_existing_cfg:
                bak = dst_pdir / "mcp_config.json.bak"
                _atomic_write_0600(bak, dst_cfg.read_text(encoding="utf-8"))
            _atomic_write_0600(dst_cfg, json.dumps(rendered_cfg, indent=2) + "\n")

        summary["plugins"][slug] = {
            "target_dir": str(dst_pdir),
            "mcp_config": str(dst_cfg),
            "customization_uri": f"customization://{slug}",
            "preserved_existing_env": bool(had_existing_cfg and not args.reset_config),
        }

    src_skill = ANTIGRAVITY_DIR / "skills" / SKILL_SLUG
    dst_skill = skills_dst_root / SKILL_SLUG
    if not args.dry_run:
        _copy_tree_clean(src_skill, dst_skill)
    summary["skill"] = {
        "slug": SKILL_SLUG,
        "slash_command": f"/{SKILL_SLUG}",
        "target_dir": str(dst_skill),
    }

    print(json.dumps(summary, indent=2))
    if not args.dry_run:
        print(
            "\nNext steps in Antigravity:\n"
            "  1. Open Customizations -> Plugins and ensure both plugins are enabled:\n"
            "     - Sjr Excel 365 Mac MCP (customization://excel-365-mac-mcp-sjr)\n"
            "     - Sjr Word and PPT 365 MCP (customization://word-ppt-365-mcp-sjr)\n"
            "  2. Open any project workspace folder and type `/sjr-agwsofficeinit` to configure your Work Agent."
        )
    return 0


if __name__ == "__main__":
    sys.exit(main())
