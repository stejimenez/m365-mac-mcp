"""Tests for the Antigravity plugins installer, `/sjr-agwsofficeinit` workspace initializer, and anonymization/style compliance."""

from __future__ import annotations

import importlib.util
import json
from pathlib import Path
import stat
import subprocess
import sys

REPO_ROOT = Path(__file__).resolve().parents[1]
ANTIGRAVITY_DIR = REPO_ROOT / "antigravity"
INSTALL_PY = ANTIGRAVITY_DIR / "install.py"
INIT_WS_PY = ANTIGRAVITY_DIR / "skills" / "sjr-agwsofficeinit" / "scripts" / "init_workspace.py"


def _load_module(name: str, path: Path):
    prev_dont_write = sys.dont_write_bytecode
    sys.dont_write_bytecode = True
    try:
        spec = importlib.util.spec_from_file_location(name, path)
        assert spec is not None and spec.loader is not None
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        return mod
    finally:
        sys.dont_write_bytecode = prev_dont_write


def test_antigravity_folder_anonymization_and_style_compliance():
    """Verify every tracked file inside antigravity/ is 100% anonymized and obeys writing-style rules."""
    assert ANTIGRAVITY_DIR.is_dir()
    assert (ANTIGRAVITY_DIR / "README.md").is_file()
    assert (ANTIGRAVITY_DIR / "ANTIGRAVITY_STRESS_TEST_SUITE.md").is_file()
    assert not (REPO_ROOT / "Model-MCP Stress Test" / "ANTIGRAVITY_STRESS_TEST_SUITE.md").exists()

    banned_words = (
        "delve",
        "tapestry",
        "vibrant",
        "testament",
        "underscore",
        "seamless",
        "leverage",
        "game-changer",
        "realm",
        "beacon",
        "pivotal",
        "foster",
        "meticulous",
    )
    current_user = Path.home().name.lower()
    personal_markers = (f"/users/{current_user}", current_user, "dropbox/ai/")

    checked = 0
    for fpath in ANTIGRAVITY_DIR.rglob("*"):
        if not fpath.is_file() or "__pycache__" in fpath.parts or fpath.suffix in {".pyc", ".svg"}:
            continue
        text = fpath.read_text(encoding="utf-8")
        low = text.lower()
        assert "—" not in text, f"Em-dash found in {fpath}"
        assert " – " not in text, f"Spaced en-dash found in {fpath}"

        for marker in personal_markers:
            assert marker not in low, f"Personal path marker '{marker}' leaked in {fpath}"

        if fpath.suffix == ".md":
            for bw in banned_words:
                assert bw not in low, f"Banned vocabulary '{bw}' found in {fpath}"
        checked += 1

    assert checked >= 12
    suite_txt = (ANTIGRAVITY_DIR / "ANTIGRAVITY_STRESS_TEST_SUITE.md").read_text(encoding="utf-8")
    assert "Desktop/MCP_StressTest" not in suite_txt


def test_antigravity_plugin_versions_locked_to_package_version():
    """Ensure Antigravity plugin.json (`version` + `displayName` `(vX.Y.Z)`), README, and settings_core.py never drift from src/__init__.py."""
    init_mod = _load_module("pkg_init", REPO_ROOT / "src" / "__init__.py")
    ver = init_mod.__version__

    expected = {
        "excel-365-mac-mcp-sjr": f"Sjr Excel 365 Mac MCP (v{ver})",
        "word-ppt-365-mcp-sjr": f"Sjr Word and PPT 365 MCP (v{ver})",
    }
    for slug, expected_display in expected.items():
        pdir = ANTIGRAVITY_DIR / "plugins" / slug
        manifest = json.loads((pdir / "plugin.json").read_text(encoding="utf-8"))
        assert manifest["name"] == slug, "Plugin slug must stay versionless so MCP tool prefixes never break"
        assert manifest["version"] == ver
        assert manifest["displayName"] == expected_display

        settings_mod = _load_module(f"settings_core_{slug}", pdir / "app" / "settings_core.py")
        assert settings_mod.VERSION == ver
        assert f"v{ver}" in (pdir / "README.md").read_text(encoding="utf-8").splitlines()[0]


def test_antigravity_installer_fresh_preserve_reset_and_uninstall(tmp_path):
    """Verify install.py installs plugins (0600 mcp_config.json) + /sjr-agwsofficeinit, preserves local overrides, and uninstalls cleanly."""
    install_mod = _load_module("agy_install", INSTALL_PY)
    cfg_dir = tmp_path / "gemini_cfg"
    py_bin = Path(sys.executable)

    # 1. Fresh install
    rc = install_mod.main(["--config-dir", str(cfg_dir), "--python", str(py_bin), "--skip-import-check"])
    assert rc == 0

    excel_cfg_p = cfg_dir / "plugins" / "excel-365-mac-mcp-sjr" / "mcp_config.json"
    word_cfg_p = cfg_dir / "plugins" / "word-ppt-365-mcp-sjr" / "mcp_config.json"
    skill_md_p = cfg_dir / "skills" / "sjr-agwsofficeinit" / "SKILL.md"
    assert excel_cfg_p.is_file() and word_cfg_p.is_file() and skill_md_p.is_file()
    assert not list(cfg_dir.rglob("__pycache__")), "Installer must never copy __pycache__ into installed plugins/skills"
    assert not list(cfg_dir.rglob("*.pyc")), "Installer must never copy .pyc bytecode into installed plugins/skills"
    assert stat.S_IMODE(excel_cfg_p.stat().st_mode) == 0o600
    assert stat.S_IMODE(word_cfg_p.stat().st_mode) == 0o600

    excel_cfg = json.loads(excel_cfg_p.read_text(encoding="utf-8"))
    assert excel_cfg["mcpServers"]["excel"]["command"] == str(py_bin)
    assert excel_cfg["mcpServers"]["excel"]["cwd"] == str(REPO_ROOT)
    assert excel_cfg["mcpServers"]["excel"]["env"]["M365_MCP_BACKGROUND_MODE"] == "no_focus"

    # 2. Simulate user changing M365_MCP_BACKGROUND_MODE to 'off' + custom debug log, then re-running install.py
    excel_cfg["mcpServers"]["excel"]["env"]["M365_MCP_BACKGROUND_MODE"] = "off"
    excel_cfg["mcpServers"]["excel"]["env"]["M365_MCP_DEBUG_LOG"] = "/tmp/custom_debug.jsonl"
    excel_cfg["mcpServers"]["excel"]["timeoutSeconds"] = 120
    excel_cfg_p.write_text(json.dumps(excel_cfg), encoding="utf-8")

    rc_upd = install_mod.main(["--config-dir", str(cfg_dir), "--python", str(py_bin), "--skip-import-check"])
    assert rc_upd == 0
    merged_cfg = json.loads(excel_cfg_p.read_text(encoding="utf-8"))
    assert merged_cfg["mcpServers"]["excel"]["env"]["M365_MCP_BACKGROUND_MODE"] == "off"
    assert merged_cfg["mcpServers"]["excel"]["env"]["M365_MCP_DEBUG_LOG"] == "/tmp/custom_debug.jsonl"
    assert merged_cfg["mcpServers"]["excel"]["timeoutSeconds"] == 120
    assert (cfg_dir / "plugins" / "excel-365-mac-mcp-sjr" / "mcp_config.json.bak").is_file()

    # 3. --reset-config restores clean template defaults
    rc_rst = install_mod.main(
        ["--config-dir", str(cfg_dir), "--python", str(py_bin), "--skip-import-check", "--reset-config"]
    )
    assert rc_rst == 0
    reset_cfg = json.loads(excel_cfg_p.read_text(encoding="utf-8"))
    assert reset_cfg["mcpServers"]["excel"]["env"]["M365_MCP_BACKGROUND_MODE"] == "no_focus"
    assert "M365_MCP_DEBUG_LOG" not in reset_cfg["mcpServers"]["excel"]["env"]

    # 4. --uninstall removes plugins and skill cleanly
    rc_un = install_mod.main(["--config-dir", str(cfg_dir), "--uninstall"])
    assert rc_un == 0
    assert not (cfg_dir / "plugins" / "excel-365-mac-mcp-sjr").exists()
    assert not (cfg_dir / "plugins" / "word-ppt-365-mcp-sjr").exists()
    assert not (cfg_dir / "skills" / "sjr-agwsofficeinit").exists()


def test_sjr_agwsofficeinit_workspace_guards_and_hidden_rule_generation(tmp_path):
    """Verify init_workspace.py blocks unsafe dirs, writes hidden .agents/rules/work-agent.md, and toggles Finance Playbooks & folders."""
    # 1. Hard-stop if pointed at m365-mac-mcp server repository or $HOME
    proc_repo = subprocess.run(
        [sys.executable, str(INIT_WS_PY), "--inspect", "--workspace", str(REPO_ROOT)],
        capture_output=True,
        text=True,
        check=False,
        timeout=30,
    )
    assert proc_repo.returncode == 2
    assert "HARD_STOP_MCP_SERVER_REPO" in proc_repo.stdout

    proc_home = subprocess.run(
        [sys.executable, str(INIT_WS_PY), "--inspect", "--workspace", str(Path.home())],
        capture_output=True,
        text=True,
        check=False,
        timeout=30,
    )
    assert proc_home.returncode == 2
    assert "HARD_STOP_UNSAFE_ROOT" in proc_home.stdout

    # 2. Apply Finance + Playbooks ON + Flat layout -> hidden .agents/rules/work-agent.md only
    ws_flat = tmp_path / "Deal_Room_Alpha"
    proc_flat = subprocess.run(
        [
            sys.executable,
            str(INIT_WS_PY),
            "--apply",
            "--workspace",
            str(ws_flat),
            "--persona",
            "finance",
            "--finance-skills",
            "yes",
            "--layout",
            "flat",
            "--apps",
            "full",
        ],
        capture_output=True,
        text=True,
        check=True,
        timeout=30,
    )
    res_flat = json.loads(proc_flat.stdout)
    assert res_flat["status"] == "applied"
    assert res_flat["rule_bytes"] < 24000
    rule_p = ws_flat / ".agents" / "rules" / "work-agent.md"
    assert rule_p.is_file()
    assert not (ws_flat / "AGENTS.md").exists()
    assert not (ws_flat / "inputs").exists()
    rule_txt = rule_p.read_text(encoding="utf-8")
    assert "UNIVERSAL STERLING ENGINE v3.6.5 + FRONTIER" in rule_txt
    assert "excel_frontier_diff" in rule_txt
    assert "excel_live_reorder_sheets" in rule_txt
    assert "excel_live_recalc_and_save" in rule_txt
    assert 'sections=["sheet_meta","styles","images","merges"]' in rule_txt
    assert "skill_name=" in rule_txt
    assert "English, French, or Spanish" in rule_txt
    assert "—" not in rule_txt

    # 3. Overwrite guard triggers without --force
    proc_dup = subprocess.run(
        [sys.executable, str(INIT_WS_PY), "--apply", "--workspace", str(ws_flat)],
        capture_output=True,
        text=True,
        check=False,
        timeout=30,
    )
    assert proc_dup.returncode == 1
    assert "confirmation_required" in proc_dup.stdout

    # 4. Apply Executive + Playbooks OFF + Structured layout + Excel-only
    ws_struct = tmp_path / "Ops_Reporting"
    (ws_struct).mkdir(parents=True, exist_ok=True)
    (ws_struct / "AGENTS.md").write_text("old visible rule", encoding="utf-8")
    proc_struct = subprocess.run(
        [
            sys.executable,
            str(INIT_WS_PY),
            "--apply",
            "--workspace",
            str(ws_struct),
            "--persona",
            "executive",
            "--finance-skills",
            "no",
            "--layout",
            "structured",
            "--apps",
            "excel",
            "--remove-root-agents-md",
            "--force",
        ],
        capture_output=True,
        text=True,
        check=True,
        timeout=30,
    )
    res_struct = json.loads(proc_struct.stdout)
    assert res_struct["removed_root_agents_md"] is True
    assert not (ws_struct / "AGENTS.md").exists()
    for folder in ("inputs", "deliverables", "templates"):
        assert (ws_struct / folder).is_dir()
    assert "~$*" in (ws_struct / ".gitignore").read_text(encoding="utf-8")
    exec_rule = (ws_struct / ".agents" / "rules" / "work-agent.md").read_text(encoding="utf-8")
    assert "EXECUTIVE M365 OFFICE & OPERATIONS WORK AGENT" in exec_rule
    assert "skill_name=" not in exec_rule
    assert "word-ppt-365-mcp-sjr" not in exec_rule


def test_antigravity_settings_apps_validation_atomic_0600_and_annotations(tmp_path):
    """Verify both Settings MCP Apps enforce validation, atomic 0600 writes with .bak, symlink refusal, and ToolAnnotations."""
    import asyncio
    import pytest

    specs = [
        (
            "excel-365-mac-mcp-sjr",
            "excel",
            "EXCEL,COMPACT",
            "EXCEL",
            {"open_excel_mcp_settings", "get_excel_mcp_settings"},
            "save_excel_mcp_settings",
        ),
        (
            "word-ppt-365-mcp-sjr",
            "word-ppt",
            "WORD,POWERPOINT",
            "WORD",
            {"open_word_ppt_mcp_settings", "get_word_ppt_mcp_settings"},
            "save_word_ppt_mcp_settings",
        ),
    ]

    for slug, srv_key, init_profile, updated_profile, ro_tools, save_tool in specs:
        app_dir = ANTIGRAVITY_DIR / "plugins" / slug / "app"
        cfg_file = tmp_path / slug / "mcp_config.json"
        cfg_file.parent.mkdir(parents=True, exist_ok=True)
        cfg_file.write_text(
            json.dumps(
                {
                    "mcpServers": {
                        srv_key: {
                            "command": sys.executable,
                            "args": ["src/m365_mac_mcp_server.py"],
                            "timeoutSeconds": 90,
                            "env": {
                                "M365_MCP_MODE": "frontier",
                                "M365_MCP_PROFILE": init_profile,
                                "CUSTOM_UNMANAGED_FLAG": "keep-me",
                            },
                        }
                    }
                }
            ),
            encoding="utf-8",
        )

        # Isolate settings_core import per plugin app directory
        sys.modules.pop("settings_core", None)
        orig_path = list(sys.path)
        sys.path.insert(0, str(app_dir))
        try:
            core = _load_module(f"settings_core_fn_{slug}", app_dir / "settings_core.py")
            sys.modules["settings_core"] = core
            srv_mod = _load_module(f"settings_server_{slug}", app_dir / "server.py")

            # 1. Valid save preserves unmanaged env, rotates .bak, and enforces 0600 permissions
            saved = core.save_settings(
                {
                    "timeoutSeconds": 120,
                    "M365_MCP_MODE": "standard",
                    "M365_MCP_PROFILE": updated_profile,
                    "M365_MCP_LOG_LEVEL": "WARNING",
                },
                home_dir=tmp_path,
                config_path=cfg_file,
                projects_dir=tmp_path,
            )
            assert saved["ok"] is True
            assert saved["server"]["timeoutSeconds"] == 120
            assert saved["server"]["M365_MCP_PROFILE"] == updated_profile
            assert stat.S_IMODE(cfg_file.stat().st_mode) == 0o600
            persisted = json.loads(cfg_file.read_text(encoding="utf-8"))
            assert persisted["mcpServers"][srv_key]["env"]["CUSTOM_UNMANAGED_FLAG"] == "keep-me"
            baks = list(cfg_file.parent.glob(f".{cfg_file.name}.*.bak"))
            assert len(baks) == 1 and stat.S_IMODE(baks[0].stat().st_mode) == 0o600

            # 2. Invalid mode / profile rejected cleanly before touching disk
            with pytest.raises(ValueError, match="Invalid"):
                core.save_settings(
                    {"M365_MCP_MODE": "invalid_mode", "M365_MCP_PROFILE": updated_profile},
                    home_dir=tmp_path,
                    config_path=cfg_file,
                    projects_dir=tmp_path,
                )

            # 3. Symlinked mcp_config.json refused cleanly
            link_cfg = tmp_path / slug / "symlink_config.json"
            link_cfg.symlink_to(cfg_file)
            with pytest.raises(PermissionError, match="symlinked"):
                core.save_settings(
                    {"M365_MCP_MODE": "frontier", "M365_MCP_PROFILE": init_profile},
                    home_dir=tmp_path,
                    config_path=link_cfg,
                    projects_dir=tmp_path,
                )

            # 4. MCP server registers accurate ToolAnnotations on all 3 tools
            def _ann_flag(ann_obj, snake: str, camel: str):
                val = getattr(ann_obj, snake, None)
                return val if val is not None else getattr(ann_obj, camel, None)

            app_srv = srv_mod.build_server(
                home_dir=tmp_path, config_path=cfg_file, projects_dir=tmp_path
            )
            tools = {t.name: t for t in asyncio.run(app_srv.list_tools())}
            for tname in ro_tools:
                ann = tools[tname].annotations
                assert ann is not None
                assert _ann_flag(ann, "read_only_hint", "readOnlyHint") is True
                assert _ann_flag(ann, "destructive_hint", "destructiveHint") is False
            save_ann = tools[save_tool].annotations
            assert save_ann is not None
            assert _ann_flag(save_ann, "read_only_hint", "readOnlyHint") is False
            assert _ann_flag(save_ann, "destructive_hint", "destructiveHint") is False
            assert _ann_flag(save_ann, "idempotent_hint", "idempotentHint") is True
        finally:
            sys.path[:] = orig_path
            sys.modules.pop("settings_core", None)


def test_audit_v342_plugin_parity_validation_symlinks_and_installer(tmp_path, capsys):
    """Regression suite for v3.4.2 Antigravity plugin hardening, cross-plugin parity lock, installer, and init_workspace."""
    import asyncio
    import inspect
    import pytest

    excel_core = _load_module(
        "excel_settings_core_parity",
        REPO_ROOT / "antigravity" / "plugins" / "excel-365-mac-mcp-sjr" / "app" / "settings_core.py",
    )
    wp_core = _load_module(
        "wp_settings_core_parity",
        REPO_ROOT / "antigravity" / "plugins" / "word-ppt-365-mcp-sjr" / "app" / "settings_core.py",
    )

    # 1. Parity lock: shared validation & atomic-write helpers stay identical across both self-contained plugins
    for fn_name in ("_validate_int_range", "_validate_bool_str", "_atomic_write_json_0600"):
        assert inspect.getsource(getattr(excel_core, fn_name)) == inspect.getsource(
            getattr(wp_core, fn_name)
        ), f"{fn_name} drifted between Excel and Word/PPT settings_core.py!"

    # 2. Strict validation & symlink refusal across both plugins + corrupt JSON returns is_error=True
    for slug, srv_key, core_mod, open_tool, get_tool, profile in (
        ("excel-365-mac-mcp-sjr", "excel", excel_core, "open_excel_mcp_settings", "get_excel_mcp_settings", "EXCEL,COMPACT"),
        ("word-ppt-365-mcp-sjr", "word-ppt", wp_core, "open_word_ppt_mcp_settings", "get_word_ppt_mcp_settings", "WORD,POWERPOINT"),
    ):
        cfg_file = tmp_path / f"{slug}_mcp_config.json"
        cfg_file.write_text(
            json.dumps({"mcpServers": {srv_key: {"command": "python3", "args": [], "env": {}, "timeoutSeconds": 60}}}),
            encoding="utf-8",
        )
        base_updates = {
            "timeoutSeconds": 60,
            "M365_MCP_MODE": "frontier",
            "M365_MCP_PROFILE": profile,
            "M365_MCP_APPLESCRIPT_TIMEOUT": "30",
        }
        # Reject typoed booleans
        for bad_bool in ("ture", "strict"):
            with pytest.raises(ValueError, match="Allowed values: true, false"):
                core_mod.save_settings({**base_updates, "M365_MCP_ENABLE_APPLESCRIPT": bad_bool}, home_dir=tmp_path, config_path=cfg_file, projects_dir=tmp_path)
        # Reject inf, fractional, and bool ints
        for bad_int in ("inf", "30.9", True):
            with pytest.raises(ValueError, match="integer"):
                core_mod.save_settings({**base_updates, "M365_MCP_APPLESCRIPT_TIMEOUT": bad_int}, home_dir=tmp_path, config_path=cfg_file, projects_dir=tmp_path)

        # Reject symlinked mcp_config.json on BOTH read_settings and save_settings
        sym_cfg = tmp_path / f"{slug}_sym.json"
        sym_cfg.symlink_to(cfg_file)
        with pytest.raises(PermissionError, match="symlink"):
            core_mod.read_settings(home_dir=tmp_path, config_path=sym_cfg, projects_dir=tmp_path)
        with pytest.raises(PermissionError, match="symlink"):
            core_mod.save_settings(base_updates, home_dir=tmp_path, config_path=sym_cfg, projects_dir=tmp_path)

        # Corrupt JSON returns CallToolResult(is_error=True) on open_* and get_* tools
        bad_cfg = tmp_path / f"{slug}_bad.json"
        bad_cfg.write_text("{corrupt json", encoding="utf-8")
        app_dir = REPO_ROOT / "antigravity" / "plugins" / slug / "app"
        orig_path = list(sys.path)
        sys.path.insert(0, str(app_dir))
        sys.modules.pop("settings_core", None)
        try:
            srv_mod = _load_module(f"srv_err_{slug.replace('-', '_')}", app_dir / "server.py")
            app_srv = srv_mod.build_server(home_dir=tmp_path, config_path=bad_cfg, projects_dir=tmp_path)
            for tname in (open_tool, get_tool):
                tool_obj = app_srv._tool_manager.get_tool(tname)
                res = tool_obj.fn()
                assert getattr(res, "is_error", False) is True
        finally:
            sys.path[:] = orig_path
            sys.modules.pop("settings_core", None)

    # 3. install.py reports preserved_existing_env=False on fresh install and handles malformed JSON
    installer = _load_module("install_audit_v342", REPO_ROOT / "antigravity" / "install.py")
    cfg_root = tmp_path / "fresh_cfg"
    fake_python = tmp_path / "fake_python"
    fake_python.write_text("#!/bin/sh\n", encoding="utf-8")
    rc = installer.main(
        ["--config-dir", str(cfg_root), "--python", str(fake_python), "--skip-import-check"]
    )
    assert rc == 0
    out_text = capsys.readouterr().out
    json_blob = out_text[: out_text.index("\nNext steps")]
    summary = json.loads(json_blob)
    for p_info in summary["plugins"].values():
        assert p_info["preserved_existing_env"] is False

    # Malformed non-dict existing mcp_config.json safely falls back without crashing
    bad_existing = tmp_path / "bad_existing_cfg.json"
    bad_existing.write_text(
        json.dumps({"mcpServers": {"excel": {"env": "not_a_dict", "timeoutSeconds": True}}}),
        encoding="utf-8",
    )
    rendered = installer._render_mcp_config(
        template_path=REPO_ROOT / "antigravity" / "plugins" / "excel-365-mac-mcp-sjr" / "mcp_config.example.json",
        existing_config_path=bad_existing,
        python_bin=fake_python,
        repo_root=REPO_ROOT,
        server_key="excel",
        reset_config=False,
    )
    assert isinstance(rendered["mcpServers"]["excel"]["env"], dict)
    assert rendered["mcpServers"]["excel"]["timeoutSeconds"] == 90

    # 4. init_workspace.py rejects file-as-workspace, NUL byte, and symlinked .agents/rules/work-agent.md / .gitignore
    init_mod = _load_module(
        "init_ws_audit_v342",
        REPO_ROOT / "antigravity" / "skills" / "sjr-agwsofficeinit" / "scripts" / "init_workspace.py",
    )
    file_as_ws = tmp_path / "not_a_dir.txt"
    file_as_ws.write_text("hi", encoding="utf-8")
    _, code_file, _ = init_mod._validate_workspace(str(file_as_ws))
    assert code_file == "HARD_STOP_NOT_A_DIRECTORY"
    _, code_nul, _ = init_mod._validate_workspace(str(tmp_path) + "\x00bad")
    assert code_nul == "HARD_STOP_INVALID_WORKSPACE"

    sym_ws = tmp_path / "sym_ws"
    (sym_ws / ".agents" / "rules").mkdir(parents=True)
    outside = tmp_path / "outside_secret.md"
    outside.write_text("keep", encoding="utf-8")
    (sym_ws / ".agents" / "rules" / "work-agent.md").symlink_to(outside)
    rc_sym = init_mod.main(["--apply", "--workspace", str(sym_ws), "--force"])
    assert rc_sym == 2
    assert outside.read_text(encoding="utf-8") == "keep"

    sym_ws2 = tmp_path / "sym_ws2"
    sym_ws2.mkdir()
    outside_gi = tmp_path / "outside_gi"
    outside_gi.write_text("orig\n", encoding="utf-8")
    (sym_ws2 / ".gitignore").symlink_to(outside_gi)
    rc_gi = init_mod.main(["--apply", "--workspace", str(sym_ws2), "--layout", "structured", "--force"])
    assert rc_gi == 2
    assert outside_gi.read_text(encoding="utf-8") == "orig\n"


def test_settings_apps_env_and_profile_drift_guard(tmp_path):
    """Ensure every stdio M365_MCP_* env var and profile in src/ stays synchronized across both settings apps."""
    import re
    import pytest

    http_only_env_vars = {
        "M365_MCP_TRANSPORT",
        "M365_MCP_HOST",
        "M365_MCP_PORT",
        "M365_MCP_HTTP_PATH",
        "M365_MCP_HTTP_STATELESS",
        "M365_MCP_AUTH_TOKEN",
        "M365_MCP_JWT_SECRET",
        "M365_MCP_AUTH_TOKENS_FILE",
        "M365_MCP_REQUIRE_USER_IDENTITY",
        "M365_MCP_ALLOWED_HOSTS",
        "M365_MCP_ALLOWED_ORIGINS",
        "M365_MCP_ALLOW_UNAUTHENTICATED_REMOTE",
    }

    src_env_vars: set[str] = set()
    for py_file in (REPO_ROOT / "src").rglob("*.py"):
        if "__pycache__" in py_file.parts:
            continue
        src_env_vars.update(re.findall(r"M365_MCP_[A-Z0-9_]+", py_file.read_text(encoding="utf-8")))
    expected_stdio_vars = src_env_vars - http_only_env_vars
    assert "M365_MCP_EXCEL_TEMPLATE" in expected_stdio_vars
    assert "M365_MCP_PROFILE" in expected_stdio_vars

    server_src = (REPO_ROOT / "src" / "m365_mac_mcp_server.py").read_text(encoding="utf-8")
    m_profiles = re.search(r"_AVAILABLE_PROFILES\s*=\s*\[([^\]]+)\]", server_src, re.DOTALL)
    assert m_profiles is not None
    server_profiles = {p.upper() for p in re.findall(r'"([^"]+)"', m_profiles.group(1))}
    assert {"WORD,CHARTS", "POWERPOINT,CHARTS", "WORD,POWERPOINT,CHARTS"}.issubset(server_profiles)

    plugin_specs = [
        (
            "excel-365-mac-mcp-sjr",
            "excel",
            {"EXCEL,COMPACT", "EXCEL", "COMPACT", "EXCEL,WORD", "EXCEL,WORD,CHARTS", "FULL"},
        ),
        (
            "word-ppt-365-mcp-sjr",
            "word-ppt",
            {"WORD,POWERPOINT", "WORD,POWERPOINT,CHARTS", "WORD", "WORD,CHARTS", "POWERPOINT", "POWERPOINT,CHARTS", "COMPACT", "FULL"},
        ),
    ]

    for slug, srv_key, required_ui_profiles in plugin_specs:
        app_dir = ANTIGRAVITY_DIR / "plugins" / slug / "app"
        core = _load_module(f"settings_core_drift_{slug.replace('-', '_')}", app_dir / "settings_core.py")
        html_text = (app_dir / "app.html").read_text(encoding="utf-8")

        # 1. Every stdio M365_MCP_* env var in src/ is managed in settings_core.py AND rendered in app.html
        missing_managed = expected_stdio_vars - set(core.MANAGED_ENV_KEYS)
        assert not missing_managed, f"{slug} settings_core.py missing env vars: {sorted(missing_managed)}"
        for env_key in sorted(expected_stdio_vars):
            assert env_key in html_text, f"{slug} app.html missing UI control for {env_key}"

        # 2. Every official server profile is covered by TOOL_COUNT_MAP and required UI dropdown profiles exist
        for prof in server_profiles:
            assert (prof, "frontier", "true") in core.TOOL_COUNT_MAP, f"{slug} TOOL_COUNT_MAP missing {prof}"
            assert f'"{prof}|frontier|true"' in html_text, f"{slug} app.html TOOL_COUNTS missing {prof}"
        for ui_prof in required_ui_profiles:
            assert f'["{ui_prof}",' in html_text, f"{slug} app.html dropdown missing profile {ui_prof}"
        assert 'id="f-profile-custom"' in html_text

        # 3. Server-matched profile validation: accepts CHARTS combos & custom profiles, rejects COMPACT+CHARTS
        cfg_file = tmp_path / f"drift_{slug}.json"
        cfg_file.write_text(
            json.dumps({"mcpServers": {srv_key: {"command": "python3", "args": [], "env": {}, "timeoutSeconds": 60}}}),
            encoding="utf-8",
        )
        saved = core.save_settings(
            {
                "timeoutSeconds": 90,
                "M365_MCP_MODE": "frontier",
                "M365_MCP_PROFILE": "word,powerpoint,charts",
                "M365_MCP_LOG_LEVEL": "CRITICAL",
                "M365_MCP_EXCEL_TEMPLATE": "Model.xltx",
                "M365_MCP_WORD_TEMPLATE": "Memo.dotx",
                "M365_MCP_PPT_TEMPLATE": "Deck.potx",
                "M365_MCP_LIVE_SYNC": "OFF",
                "M365_MCP_FORMULA_GUARD": "strict",
                "M365_MCP_MAX_WORKBOOKS": "15",
                "M365_MCP_MAX_DOCUMENTS": "12",
                "M365_MCP_MAX_PRESENTATIONS": "10",
            },
            home_dir=tmp_path,
            config_path=cfg_file,
            projects_dir=tmp_path,
        )
        assert saved["server"]["M365_MCP_PROFILE"] == "WORD,POWERPOINT,CHARTS"
        assert saved["server"]["M365_MCP_EXCEL_TEMPLATE"] == "Model.xltx"
        assert saved["server"]["M365_MCP_WORD_TEMPLATE"] == "Memo.dotx"
        assert saved["server"]["M365_MCP_PPT_TEMPLATE"] == "Deck.potx"
        assert saved["server"]["M365_MCP_LIVE_SYNC"] == "OFF"
        assert saved["server"]["M365_MCP_FORMULA_GUARD"] == "strict"
        assert saved["server"]["M365_MCP_LOG_LEVEL"] == "CRITICAL"

        # Standalone 'charts' expands to WORD,POWERPOINT,CHARTS; COMPACT+CHARTS is rejected
        saved_charts = core.save_settings(
            {"M365_MCP_MODE": "frontier", "M365_MCP_PROFILE": "chart"},
            home_dir=tmp_path,
            config_path=cfg_file,
            projects_dir=tmp_path,
        )
        assert saved_charts["server"]["M365_MCP_PROFILE"] == "WORD,POWERPOINT,CHARTS"

        for bad_compact in ("COMPACT,CHARTS", "EXCEL,COMPACT,CHARTS", "WORD,COMPACT,CHARTS"):
            with pytest.raises(ValueError, match="COMPACT profiles cannot include CHARTS"):
                core.save_settings(
                    {"M365_MCP_MODE": "frontier", "M365_MCP_PROFILE": bad_compact},
                    home_dir=tmp_path,
                    config_path=cfg_file,
                    projects_dir=tmp_path,
                )


def test_readme_profile_tool_counts_and_requirements_in_sync():
    """Drift guard: README.md profile tool counts and Installation requirements match live server & requirements.txt."""
    import re

    readme_text = (REPO_ROOT / "README.md").read_text(encoding="utf-8")
    core = _load_module(
        "settings_core_readme_drift",
        ANTIGRAVITY_DIR / "plugins" / "excel-365-mac-mcp-sjr" / "app" / "settings_core.py",
    )

    # 1. Every row in the README Tool Profiles table matches TOOL_COUNT_MAP (standard & frontier)
    m_table = re.search(
        r"### Tool Profiles \(`M365_MCP_PROFILE`\)(.*?)\n- Values are",
        readme_text,
        re.DOTALL,
    )
    assert m_table is not None, "Could not locate Tool Profiles table in README.md"
    row_re = re.compile(
        r"^\|\s*`([^`]+)`(?:\s*\*\(default\)\*)?\s*\|\s*(\d+)\s*\|\s*(\d+)\s*\|",
        re.MULTILINE,
    )
    rows = row_re.findall(m_table.group(1))
    assert len(rows) >= 10, f"Expected >=10 profile rows in README.md, found {len(rows)}"
    for prof_raw, std_s, fr_s in rows:
        prof = prof_raw.strip().upper()
        expected_std = core.TOOL_COUNT_MAP[(prof, "standard", "true")]
        expected_fr = core.TOOL_COUNT_MAP[(prof, "frontier", "true")]
        assert int(std_s) == expected_std, f"README {prof} standard count {std_s} != {expected_std}"
        assert int(fr_s) == expected_fr, f"README {prof} frontier count {fr_s} != {expected_fr}"

    # 2. Every requirement in requirements.txt is documented in README.md Installation
    req_lines = [
        ln.strip()
        for ln in (REPO_ROOT / "requirements.txt").read_text(encoding="utf-8").splitlines()
        if ln.strip() and not ln.strip().startswith("#")
    ]
    assert req_lines, "requirements.txt should not be empty"
    for pkg_spec in req_lines:
        assert f"`{pkg_spec}`" in readme_text, f"README.md missing requirement `{pkg_spec}` from requirements.txt"




