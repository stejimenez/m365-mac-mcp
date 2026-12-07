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
    spec = importlib.util.spec_from_file_location(name, path)
    assert spec is not None and spec.loader is not None
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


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
    )
    assert proc_repo.returncode == 2
    assert "HARD_STOP_MCP_SERVER_REPO" in proc_repo.stdout

    proc_home = subprocess.run(
        [sys.executable, str(INIT_WS_PY), "--inspect", "--workspace", str(Path.home())],
        capture_output=True,
        text=True,
        check=False,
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
    )
    res_flat = json.loads(proc_flat.stdout)
    assert res_flat["status"] == "applied"
    assert res_flat["rule_bytes"] < 24000
    rule_p = ws_flat / ".agents" / "rules" / "work-agent.md"
    assert rule_p.is_file()
    assert not (ws_flat / "AGENTS.md").exists()
    assert not (ws_flat / "inputs").exists()
    rule_txt = rule_p.read_text(encoding="utf-8")
    assert "UNIVERSAL STERLING ENGINE V3.5 + FRONTIER" in rule_txt
    assert "skill_name=" in rule_txt
    assert "English, French, or Spanish" in rule_txt
    assert "—" not in rule_txt

    # 3. Overwrite guard triggers without --force
    proc_dup = subprocess.run(
        [sys.executable, str(INIT_WS_PY), "--apply", "--workspace", str(ws_flat)],
        capture_output=True,
        text=True,
        check=False,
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
