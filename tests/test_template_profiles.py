"""Unit and regression tests for opt-in Multi-Workspace Template Profiles and strict profile isolation."""

from __future__ import annotations

import asyncio
import importlib.util
import inspect
import json
from pathlib import Path
import stat
import sys

from docx import Document
from openpyxl import Workbook
from pptx import Presentation
import pytest

REPO_ROOT = Path(__file__).resolve().parents[1]
SRC_DIR = REPO_ROOT / "src"
ANTIGRAVITY_DIR = REPO_ROOT / "antigravity"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))


def _load_module(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    assert spec is not None and spec.loader is not None
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _make_docx(path: Path, text: str) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    doc.add_paragraph(text)
    doc.save(str(path))
    return path


def _make_pptx(path: Path, title: str) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    if slide.shapes.title:
        slide.shapes.title.text = title
    prs.save(str(path))
    return path


def _make_xlsx(path: Path, marker: str) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "TemplateSheet"
    ws["A1"] = marker
    wb.save(str(path))
    return path


def test_template_profiles_prefix_glob_and_strict_isolation(tmp_path, monkeypatch):
    """Verify longest-prefix matching, glob matching, strict blank-field isolation, and global fallback."""
    from utils.config import (
        load_template_profiles,
        match_template_profile,
        resolve_template_path,
    )

    global_dir = tmp_path / "global_templates"
    ent_a_dir = tmp_path / "templates_entity_a"
    ent_b_dir = tmp_path / "templates_entity_b"
    ent_sub_dir = tmp_path / "templates_entity_sub"

    global_word = _make_docx(global_dir / "Global_Memo.docx", "global")
    global_ppt = _make_pptx(global_dir / "Global_Deck.pptx", "global")
    ent_a_word = _make_docx(ent_a_dir / "Letterhead.docx", "entity_a")
    ent_a_xls = _make_xlsx(ent_a_dir / "Model_A.xlsx", "ENTITY_A")
    ent_b_ppt = _make_pptx(ent_b_dir / "Client_Deck.pptx", "entity_b")
    ent_sub_word = _make_docx(ent_sub_dir / "Sub_Memo.docx", "entity_sub")

    ws_root = tmp_path / "workspaces"
    ws_ent_a = ws_root / "entity"
    ws_ent_a_sub = ws_ent_a / "special"
    ws_ent_other = ws_root / "entity_other"
    ws_client_alpha = ws_root / "projects" / "client-alpha" / "q4"
    ws_client_exact = ws_root / "projects" / "client-exact" / "q4"
    ws_unmatched = tmp_path / "unmatched_workspace"
    for d in (ws_ent_a, ws_ent_a_sub, ws_ent_other, ws_client_alpha, ws_client_exact, ws_unmatched):
        d.mkdir(parents=True, exist_ok=True)

    profiles_file = tmp_path / "m365_template_profiles.json"
    monkeypatch.setenv("M365_MCP_TEMPLATES_DIR", str(global_dir))
    monkeypatch.setenv("M365_MCP_WORD_TEMPLATE", "Global_Memo.docx")
    monkeypatch.setenv("M365_MCP_PPT_TEMPLATE", "Global_Deck.pptx")
    monkeypatch.setenv("M365_MCP_TEMPLATE_PROFILES_FILE", str(profiles_file))

    # 1. Missing profiles file never auto-creates and preserves exact global defaults
    assert load_template_profiles() == []
    assert not profiles_file.exists()
    assert resolve_template_path(None, "M365_MCP_WORD_TEMPLATE", working_dir=ws_ent_a) == global_word.resolve()
    assert resolve_template_path(None, "M365_MCP_PPT_TEMPLATE", working_dir=ws_ent_a) == global_ppt.resolve()

    # 2. Write multi-workspace profiles covering exact, nested, glob, and blank-field strict isolation
    profiles_doc = {
        "version": 1,
        "profiles": [
            {
                "id": "entity-a",
                "name": "Entity A",
                "workspace_paths": [str(ws_ent_a)],
                "templates_dir": str(ent_a_dir),
                "word_template": "Letterhead.docx",
                "ppt_template": "",
                "excel_template": "Model_A.xlsx",
            },
            {
                "id": "entity-a-special",
                "name": "Entity A Special",
                "workspace_paths": [str(ws_ent_a_sub)],
                "templates_dir": str(ent_sub_dir),
                "word_template": "Sub_Memo.docx",
                "ppt_template": "",
                "excel_template": "",
            },
            {
                "id": "clients-glob",
                "name": "Client Glob",
                "workspace_paths": [str(ws_root / "projects" / "client-*")],
                "templates_dir": str(ent_b_dir),
                "word_template": "",
                "ppt_template": "Client_Deck.pptx",
                "excel_template": "",
            },
            {
                "id": "clients-any",
                "name": "Projects Wildcard",
                "workspace_paths": [str(ws_root / "projects" / "*")],
                "templates_dir": str(ent_a_dir),
                "word_template": "Letterhead.docx",
                "ppt_template": "",
                "excel_template": "",
            },
            {
                "id": "client-exact",
                "name": "Client Exact",
                "workspace_paths": [str(ws_root / "projects" / "client-exact")],
                "templates_dir": str(ent_sub_dir),
                "word_template": "Sub_Memo.docx",
                "ppt_template": "",
                "excel_template": "",
            },
            {
                "id": "catch-all-globstar",
                "name": "Catch All Globstar",
                "workspace_paths": ["/**", str(ws_root / "**"), str(ws_root / "projects" / "client-exact" / "**")],
                "templates_dir": str(ent_a_dir),
                "word_template": "Letterhead.docx",
                "ppt_template": "",
                "excel_template": "",
            },
        ],
    }
    profiles_file.write_text(json.dumps(profiles_doc, indent=2), encoding="utf-8")

    # 3. Longest prefix wins: ws_ent_a_sub beats ws_ent_a (and beats broad ** globs)
    assert match_template_profile(working_dir=ws_ent_a)["id"] == "entity-a"
    assert match_template_profile(working_dir=ws_ent_a_sub)["id"] == "entity-a-special"
    assert resolve_template_path(None, "M365_MCP_WORD_TEMPLATE", working_dir=ws_ent_a_sub) == ent_sub_word.resolve()

    # 4. Path boundary safety: /workspaces/entity does NOT match /workspaces/entity_other
    # (ws_ent_other matches catch-all ** when present, so check entity vs entity_other explicitly)
    assert match_template_profile(working_dir=ws_ent_other)["id"] == "catch-all-globstar"

    # 5. Glob matching specificity: client-* beats *, and exact client-exact beats client-* and client-exact/**
    assert match_template_profile(working_dir=ws_client_alpha)["id"] == "clients-glob"
    assert match_template_profile(working_dir=ws_client_exact)["id"] == "client-exact"

    # Remove catch-all ** for unmatched/boundary fallback verification
    profiles_doc["profiles"] = [p for p in profiles_doc["profiles"] if p["id"] != "catch-all-globstar"]
    profiles_file.write_text(json.dumps(profiles_doc, indent=2), encoding="utf-8")
    assert match_template_profile(working_dir=ws_ent_other) is None
    assert resolve_template_path(None, "M365_MCP_WORD_TEMPLATE", working_dir=ws_ent_other) == global_word.resolve()

    # 6. STRICT ISOLATION: blank ppt_template in Entity A MUST return None (never global Global_Deck.pptx)
    assert resolve_template_path(None, "M365_MCP_WORD_TEMPLATE", working_dir=ws_ent_a) == ent_a_word.resolve()
    assert resolve_template_path(None, "M365_MCP_PPT_TEMPLATE", working_dir=ws_ent_a) is None
    assert resolve_template_path(
        None,
        "M365_MCP_EXCEL_TEMPLATE",
        allowed_extensions=(".xlsx", ".xlsm", ".xltx"),
        working_dir=ws_ent_a,
    ) == ent_a_xls.resolve()

    # Blank word_template in Client Glob MUST return None (never global Global_Memo.docx)
    assert resolve_template_path(None, "M365_MCP_WORD_TEMPLATE", working_dir=ws_client_alpha) is None
    assert resolve_template_path(None, "M365_MCP_PPT_TEMPLATE", working_dir=ws_client_alpha) == ent_b_ppt.resolve()

    # 7. Path traversal escape via relative explicit template_path inside matched profile is blocked
    with pytest.raises(FileNotFoundError):
        resolve_template_path("../global_templates/Global_Memo.docx", "M365_MCP_WORD_TEMPLATE", working_dir=ws_ent_a)
    with pytest.raises(FileNotFoundError):
        resolve_template_path("Global_Memo.docx", "M365_MCP_WORD_TEMPLATE", working_dir=ws_ent_a)

    # 8. Explicit template_profile override (by id or display name) wins over working_dir; unknown raises ValueError without leaking profile names
    assert resolve_template_path(
        None, "M365_MCP_PPT_TEMPLATE", template_profile="Client Glob", working_dir=ws_ent_a
    ) == ent_b_ppt.resolve()
    assert resolve_template_path(
        None, "M365_MCP_WORD_TEMPLATE", template_profile="client-exact", working_dir=ws_unmatched
    ) == ent_sub_word.resolve()
    with pytest.raises(ValueError, match="not found") as exc_info:
        resolve_template_path(None, "M365_MCP_WORD_TEMPLATE", template_profile="nonexistent-entity")
    assert "Entity A" not in str(exc_info.value)
    assert "Client Glob" not in str(exc_info.value)

    # 8b. Directories ending in .docx are rejected (must be regular files)
    fake_dir_tpl = ent_a_dir / "FakeDir.docx"
    fake_dir_tpl.mkdir()
    with pytest.raises(FileNotFoundError):
        resolve_template_path("FakeDir.docx", "M365_MCP_WORD_TEMPLATE", working_dir=ws_ent_a)

    # 9. Unmatched workspace falls back cleanly to global defaults
    assert resolve_template_path(None, "M365_MCP_WORD_TEMPLATE", working_dir=ws_unmatched) == global_word.resolve()
    assert resolve_template_path(None, "M365_MCP_PPT_TEMPLATE", working_dir=ws_unmatched) == global_ppt.resolve()

    # 10. Symlinked profiles file is strictly rejected
    sym_file = tmp_path / "symlink_profiles.json"
    sym_file.symlink_to(profiles_file)
    monkeypatch.setenv("M365_MCP_TEMPLATE_PROFILES_FILE", str(sym_file))
    with pytest.raises(PermissionError, match="symlinked"):
        load_template_profiles()


@pytest.mark.asyncio
async def test_controllers_and_check_office_status_profile_isolation(tmp_path, monkeypatch):
    """Verify Word, PPT, Excel controllers and check_office_status apply strict profile isolation without leaking other profiles."""
    import m365_mac_mcp_server as server
    from utils.validators import set_client_project_dir

    global_dir = tmp_path / "global_tpls"
    ent_a_dir = tmp_path / "ent_a_tpls"
    ws_a = tmp_path / "ws_entity_a"
    ws_other = tmp_path / "ws_other"
    ws_a.mkdir()
    ws_other.mkdir()

    _make_docx(global_dir / "Global.docx", "Global Doc")
    _make_pptx(global_dir / "Global.pptx", "Global Deck")
    ent_a_word = _make_docx(ent_a_dir / "EntityA.docx", "Entity A Letterhead")
    ent_a_xls = _make_xlsx(ent_a_dir / "EntityA.xlsx", "Entity A Model")

    profiles_file = tmp_path / "profiles.json"
    profiles_file.write_text(
        json.dumps(
            {
                "version": 1,
                "profiles": [
                    {
                        "id": "entity-a",
                        "name": "Entity A",
                        "workspace_paths": [str(ws_a)],
                        "templates_dir": str(ent_a_dir),
                        "word_template": "EntityA.docx",
                        "ppt_template": "",
                        "excel_template": "EntityA.xlsx",
                    },
                    {
                        "id": "secret-entity-b",
                        "name": "Secret Entity B",
                        "workspace_paths": [str(tmp_path / "ws_entity_b")],
                        "templates_dir": str(tmp_path / "ent_b_tpls"),
                        "word_template": "",
                        "ppt_template": "",
                        "excel_template": "",
                    },
                ],
            }
        ),
        encoding="utf-8",
    )

    monkeypatch.setenv("M365_MCP_TEMPLATES_DIR", str(global_dir))
    monkeypatch.setenv("M365_MCP_WORD_TEMPLATE", "Global.docx")
    monkeypatch.setenv("M365_MCP_PPT_TEMPLATE", "Global.pptx")
    monkeypatch.setenv("M365_MCP_TEMPLATE_PROFILES_FILE", str(profiles_file))
    monkeypatch.setenv("M365_MCP_ENABLE_APPLESCRIPT", "false")

    try:
        # 1. check_office_status exposes active matched profile name and NEVER leaks unrelated profiles
        st_a = await server.check_office_status(working_dir=str(ws_a))
        assert st_a["profile"]["active_template_profile"] == "Entity A"
        assert "Secret Entity B" not in json.dumps(st_a)

        # 2. Word uses EntityA.docx, PPT stays blank (strict isolation), Excel uses EntityA.xlsx
        w_meta = await server.create_document(title="Entity A Memo")
        assert w_meta["template_used"] == str(ent_a_word.resolve())
        assert w_meta["template_profile"] == "Entity A"

        p_meta = await server.create_presentation(title="Entity A Deck")
        assert "template_used" not in p_meta
        assert p_meta["template_profile"] == "Entity A"

        x_meta = await server.create_workbook(title="Entity A Sheet")
        assert x_meta["template_used"] == str(ent_a_xls.resolve())
        assert x_meta["template_profile"] == "Entity A"
        assert "TemplateSheet" in x_meta["worksheets"]

        # 3. Unmatched workspace omits active_template_profile and uses global Word/PPT templates (and blank Excel)
        st_other = await server.check_office_status(working_dir=str(ws_other))
        assert "active_template_profile" not in st_other["profile"]
        assert "Entity A" not in json.dumps(st_other)

        p_global = await server.create_presentation(title="Global Fallback Deck")
        assert p_global["template_used"] == str((global_dir / "Global.pptx").resolve())
        assert "template_profile" not in p_global

        x_blank = await server.create_workbook(title="Blank Workbook")
        assert "template_used" not in x_blank
        assert "template_profile" not in x_blank
    finally:
        set_client_project_dir(None)


def test_settings_apps_shared_template_profiles_parity_atomic_0600_and_ui(tmp_path):
    """Verify both Antigravity Settings apps share m365_template_profiles.json, enforce 0600 & symlink guards, and keep UI collapsed."""
    excel_dir = ANTIGRAVITY_DIR / "plugins" / "excel-365-mac-mcp-sjr" / "app"
    wp_dir = ANTIGRAVITY_DIR / "plugins" / "word-ppt-365-mcp-sjr" / "app"

    excel_core = _load_module("excel_core_tp", excel_dir / "settings_core.py")
    wp_core = _load_module("wp_core_tp", wp_dir / "settings_core.py")

    # 1. Cross-plugin parity lock on all shared template-profile helpers
    shared_fns = (
        "_resolve_profiles_file",
        "discover_templates_in_dir",
        "_slugify_profile_id",
        "_validate_template_profiles",
        "read_template_profiles",
        "save_template_profiles",
        "_safe_read_template_profiles",
    )
    for fn_name in shared_fns:
        assert inspect.getsource(getattr(excel_core, fn_name)) == inspect.getsource(
            getattr(wp_core, fn_name)
        ), f"{fn_name} drifted between Excel and Word/PPT settings_core.py"

    assert "M365_MCP_TEMPLATE_PROFILES_FILE" in excel_core.MANAGED_ENV_KEYS
    assert "M365_MCP_TEMPLATE_PROFILES_FILE" in wp_core.MANAGED_ENV_KEYS

    # 2. Both app.html files include collapsed accordion without open attribute and strict isolation option
    for html_path in (excel_dir / "app.html", wp_dir / "app.html"):
        html = html_path.read_text(encoding="utf-8")
        assert '<details class="adv-details" id="profiles-details">' in html
        assert "<summary>Multi-Workspace Template Profiles (Optional)</summary>" in html
        assert "Blank (Strict Isolation)" in html
        assert "M365_MCP_TEMPLATE_PROFILES_FILE" in html

    # 3. Default save without adding profiles NEVER creates m365_template_profiles.json
    default_profiles_path = tmp_path / ".gemini" / "config" / "m365_template_profiles.json"
    excel_cfg = tmp_path / "excel_mcp_config.json"
    wp_cfg = tmp_path / "wp_mcp_config.json"
    excel_cfg.write_text(
        json.dumps({"mcpServers": {"excel": {"command": "python3", "args": [], "env": {}, "timeoutSeconds": 90}}}),
        encoding="utf-8",
    )
    wp_cfg.write_text(
        json.dumps({"mcpServers": {"word-ppt": {"command": "python3", "args": [], "env": {}, "timeoutSeconds": 60}}}),
        encoding="utf-8",
    )

    res_empty = wp_core.save_template_profiles([], home_dir=tmp_path)
    assert res_empty["ok"] is True and res_empty["created"] is False
    assert not default_profiles_path.exists()

    wp_core.save_settings(
        {"timeoutSeconds": 60, "M365_MCP_MODE": "frontier", "M365_MCP_PROFILE": "WORD,POWERPOINT"},
        home_dir=tmp_path,
        config_path=wp_cfg,
        projects_dir=tmp_path,
    )
    assert not default_profiles_path.exists()

    # 4. Save profile from Word/PPT app -> atomic 0600 -> Excel app reads the exact same shared profile
    tpl_dir = tmp_path / "entity_a_templates"
    _make_docx(tpl_dir / "Letterhead.dotx", "dotx")
    _make_docx(tpl_dir / "~$Letterhead.dotx", "lockfile")
    _make_docx(tpl_dir / ".hidden.docx", "hidden")
    _make_pptx(tpl_dir / "Deck.potx", "potx")
    _make_xlsx(tpl_dir / "Workbook.xltx", "xltx")

    saved_tp = wp_core.save_template_profiles(
        [
            {
                "name": "Entity A",
                "workspace_paths": [str(tmp_path / "projects" / "client-*")],
                "templates_dir": str(tpl_dir),
                "word_template": "Letterhead.dotx",
                "ppt_template": "",
                "excel_template": "Workbook.xltx",
            }
        ],
        home_dir=tmp_path,
    )
    assert saved_tp["ok"] is True and saved_tp["exists"] is True
    assert default_profiles_path.is_file()
    assert stat.S_IMODE(default_profiles_path.stat().st_mode) == 0o600

    excel_state = excel_core.read_settings(home_dir=tmp_path, config_path=excel_cfg, projects_dir=tmp_path)
    assert len(excel_state["templateProfiles"]["profiles"]) == 1
    assert excel_state["templateProfiles"]["profiles"][0]["id"] == "entity-a"
    assert excel_state["templateProfiles"]["profiles"][0]["ppt_template"] == ""
    discovered = excel_state["templateProfiles"]["templatesByDir"][str(tpl_dir)]
    assert discovered["word"] == ["Letterhead.dotx"]
    assert discovered["ppt"] == ["Deck.potx"]
    assert discovered["excel"] == ["Workbook.xltx"]

    # 5. Validation guards: bad extension, duplicate id, relative workspace path, non-json/system profiles file, symlink
    with pytest.raises(ValueError, match="must end with .dotx or .docx"):
        excel_core.save_template_profiles(
            [{"name": "Bad", "workspace_paths": ["/tmp/x"], "word_template": "evil.exe"}],
            home_dir=tmp_path,
        )
    with pytest.raises(ValueError, match="Duplicate"):
        excel_core.save_template_profiles(
            [{"name": "Entity A", "workspace_paths": []}, {"name": "entity-a", "workspace_paths": []}],
            home_dir=tmp_path,
        )
    with pytest.raises(ValueError, match="must start with '/' or '~'"):
        excel_core.save_template_profiles(
            [{"name": "Rel", "workspace_paths": ["relative/dir"]}],
            home_dir=tmp_path,
        )
    with pytest.raises(PermissionError, match="system path"):
        excel_core.save_template_profiles([], home_dir=tmp_path, profiles_file="/etc/m365_profiles.json")
    with pytest.raises(ValueError, match="must start with '/' or '~'"):
        excel_core.save_template_profiles([], home_dir=tmp_path, profiles_file="relative_profiles.json")
    with pytest.raises(ValueError, match=".json"):
        excel_core.save_template_profiles([], home_dir=tmp_path, profiles_file=str(tmp_path / "bad.txt"))

    sym_tp = tmp_path / "sym_profiles.json"
    sym_tp.symlink_to(default_profiles_path)
    with pytest.raises(PermissionError, match="symlinked"):
        wp_core.read_template_profiles(home_dir=tmp_path, profiles_file=sym_tp)
    with pytest.raises(PermissionError, match="symlinked"):
        excel_core.save_template_profiles([], home_dir=tmp_path, profiles_file=sym_tp)

    # 5b. save_settings validates templateProfiles before modifying mcp_config.json (zero partial writes)
    orig_excel_cfg_bytes = excel_cfg.read_bytes()
    with pytest.raises(ValueError, match="must end with .dotx or .docx"):
        excel_core.save_settings(
            {
                "timeoutSeconds": 180,
                "M365_MCP_MODE": "standard",
                "M365_MCP_PROFILE": "EXCEL",
                "templateProfiles": [{"name": "Broken", "workspace_paths": ["/tmp/x"], "word_template": "bad.bin"}],
            },
            home_dir=tmp_path,
            config_path=excel_cfg,
            projects_dir=tmp_path,
        )
    assert excel_cfg.read_bytes() == orig_excel_cfg_bytes

    # 5c. Malformed profiles JSON never locks user out of read_settings()
    corrupt_tp = tmp_path / "corrupt_profiles.json"
    corrupt_tp.write_text("{bad json", encoding="utf-8")
    wp_core.save_settings(
        {
            "timeoutSeconds": 60,
            "M365_MCP_MODE": "frontier",
            "M365_MCP_PROFILE": "WORD,POWERPOINT",
            "M365_MCP_TEMPLATE_PROFILES_FILE": str(corrupt_tp),
        },
        home_dir=tmp_path,
        config_path=wp_cfg,
        projects_dir=tmp_path,
    )
    degraded = wp_core.read_settings(home_dir=tmp_path, config_path=wp_cfg, projects_dir=tmp_path)
    assert degraded["server"]["installed"] is True
    assert "error" in degraded["templateProfiles"]

    # Reset wp_cfg override back to default before server tool tests
    wp_core.save_settings(
        {
            "timeoutSeconds": 60,
            "M365_MCP_MODE": "frontier",
            "M365_MCP_PROFILE": "WORD,POWERPOINT",
            "M365_MCP_TEMPLATE_PROFILES_FILE": "",
        },
        home_dir=tmp_path,
        config_path=wp_cfg,
        projects_dir=tmp_path,
    )

    # 6. Both MCP app servers expose discover_template_files & save_template_profiles with accurate ToolAnnotations
    for slug, cfg_file in (("excel-365-mac-mcp-sjr", excel_cfg), ("word-ppt-365-mcp-sjr", wp_cfg)):
        app_dir = ANTIGRAVITY_DIR / "plugins" / slug / "app"
        orig_path = list(sys.path)
        sys.path.insert(0, str(app_dir))
        sys.modules.pop("settings_core", None)
        try:
            core_mod = _load_module(f"core_srv_{slug}", app_dir / "settings_core.py")
            sys.modules["settings_core"] = core_mod
            srv_mod = _load_module(f"app_srv_{slug}", app_dir / "server.py")
            srv = srv_mod.build_server(home_dir=tmp_path, config_path=cfg_file, projects_dir=tmp_path)
            tools = {t.name: t for t in asyncio.run(srv.list_tools())}
            assert "discover_template_files" in tools
            assert "save_template_profiles" in tools
            disc_ann = tools["discover_template_files"].annotations
            save_ann = tools["save_template_profiles"].annotations

            def _ann_flag(ann_obj, snake: str, camel: str):
                val = getattr(ann_obj, snake, None)
                return val if val is not None else getattr(ann_obj, camel, None)

            assert _ann_flag(disc_ann, "read_only_hint", "readOnlyHint") is True
            assert _ann_flag(save_ann, "read_only_hint", "readOnlyHint") is False
            assert _ann_flag(save_ann, "destructive_hint", "destructiveHint") is False

            disc_res = srv._tool_manager.get_tool("discover_template_files").fn(templates_dir=str(tpl_dir))
            assert disc_res.is_error is not True
            assert disc_res.structured_content["word"] == ["Letterhead.dotx"]
            assert disc_res.structured_content["ppt"] == ["Deck.potx"]
            assert disc_res.structured_content["excel"] == ["Workbook.xltx"]

            # Direct save_template_profiles tool call (default path + explicit custom path)
            save_tool = srv._tool_manager.get_tool("save_template_profiles").fn
            save_default_res = save_tool(
                profiles=[
                    {
                        "name": f"Tool {slug}",
                        "workspace_paths": [str(tmp_path / "ws_tool")],
                        "templates_dir": str(tpl_dir),
                        "word_template": "Letterhead.dotx",
                    }
                ],
                profiles_file=None,
            )
            assert save_default_res.is_error is not True
            assert save_default_res.structured_content["ok"] is True
            assert save_default_res.structured_content["profiles"][0]["name"] == f"Tool {slug}"

            explicit_file = tmp_path / f"explicit_{slug}.json"
            save_explicit_res = save_tool(
                profiles=[
                    {
                        "name": "Explicit Profile",
                        "workspace_paths": [str(tmp_path / "ws_explicit")],
                        "templates_dir": str(tpl_dir),
                        "excel_template": "Workbook.xltx",
                    }
                ],
                profiles_file=str(explicit_file),
            )
            assert save_explicit_res.is_error is not True
            assert explicit_file.is_file()
            assert (explicit_file.stat().st_mode & 0o777) == 0o600
        finally:
            sys.path[:] = orig_path
            sys.modules.pop("settings_core", None)


def test_template_profiles_audit_regressions(tmp_path, monkeypatch):
    """Regression tests for wildcard specificity, fail-closed corrupt JSON, validator guards, and atomic write safety."""
    from utils.config import (
        load_template_profiles,
        match_template_profile,
        resolve_template_path,
    )

    global_dir = tmp_path / "global_tpl"
    _make_docx(global_dir / "Global_Memo.docx", "global")
    monkeypatch.setenv("M365_MCP_TEMPLATES_DIR", str(global_dir))
    monkeypatch.setenv("M365_MCP_WORD_TEMPLATE", "Global_Memo.docx")

    # 1. Exact workspace beats broad multi-segment wildcard; specific globstar beats generic wildcard; zero-dir ** matches
    work_root = tmp_path / "work"
    ws_acme = work_root / "acme"
    ws_acme_q4 = ws_acme / "q4-board-deck"
    proj_root = tmp_path / "projects"
    ws_long_fin = proj_root / "very-long-client-name" / "finance"
    ws_direct_fin = proj_root / "finance"
    for d in (ws_acme_q4, ws_long_fin, ws_direct_fin):
        d.mkdir(parents=True, exist_ok=True)

    profiles_file = tmp_path / "specificity_profiles.json"
    profiles_file.write_text(
        json.dumps(
            {
                "version": 1,
                "profiles": [
                    {"id": "exact-acme", "name": "Exact Acme", "workspace_paths": [str(ws_acme)]},
                    {"id": "broad-work-glob", "name": "Broad Work", "workspace_paths": [str(work_root / "*" / "*")]},
                    {"id": "generic-proj", "name": "Generic Proj", "workspace_paths": [str(proj_root / "*")]},
                    {"id": "specific-fin", "name": "Specific Finance", "workspace_paths": [str(proj_root / "**" / "finance")]},
                    {"id": "acme-globstar", "name": "Acme Globstar", "workspace_paths": [str(tmp_path / "clients" / "beta" / "**")]},
                ],
            }
        ),
        encoding="utf-8",
    )
    monkeypatch.setenv("M365_MCP_TEMPLATE_PROFILES_FILE", str(profiles_file))

    assert match_template_profile(working_dir=ws_acme_q4)["id"] == "exact-acme"
    assert match_template_profile(working_dir=ws_long_fin)["id"] == "specific-fin"
    # Zero-directory ** matches
    assert match_template_profile(working_dir=ws_direct_fin)["id"] == "specific-fin"
    ws_beta = tmp_path / "clients" / "beta"
    ws_beta.mkdir(parents=True, exist_ok=True)
    assert match_template_profile(working_dir=ws_beta)["id"] == "acme-globstar"

    # 2. Corrupt JSON / invalid schema / directory path fail CLOSED (never fall back to global corporate template)
    corrupt_file = tmp_path / "corrupt.json"
    corrupt_file.write_text("{not valid json", encoding="utf-8")
    monkeypatch.setenv("M365_MCP_TEMPLATE_PROFILES_FILE", str(corrupt_file))
    with pytest.raises(ValueError, match="invalid JSON"):
        load_template_profiles()
    with pytest.raises(ValueError, match="invalid JSON"):
        resolve_template_path(None, "M365_MCP_WORD_TEMPLATE", working_dir=ws_acme)

    bad_schema_file = tmp_path / "bad_schema.json"
    bad_schema_file.write_text(json.dumps({"profiles": "wrong"}), encoding="utf-8")
    monkeypatch.setenv("M365_MCP_TEMPLATE_PROFILES_FILE", str(bad_schema_file))
    with pytest.raises(ValueError, match="invalid schema"):
        load_template_profiles()

    dir_as_json = tmp_path / "dir_profiles.json"
    dir_as_json.mkdir()
    monkeypatch.setenv("M365_MCP_TEMPLATE_PROFILES_FILE", str(dir_as_json))
    with pytest.raises(ValueError, match="not a regular file"):
        load_template_profiles()

    # check_office_status stays alive and surfaces template_profiles_error instead of crashing
    monkeypatch.setenv("M365_MCP_TEMPLATE_PROFILES_FILE", str(corrupt_file))
    import m365_mac_mcp_server as srv_mod

    async def _fake_versions():
        return {
            "word": {"installed": True, "version": "16.0"},
            "excel": {"installed": True, "version": "16.0"},
            "powerpoint": {"installed": True, "version": "16.0"},
        }

    monkeypatch.setattr(srv_mod.applescript, "get_office_version_info", _fake_versions)
    status_res = asyncio.run(srv_mod.check_office_status())
    assert status_res["status"] == "running"
    assert "invalid JSON" in status_res["profile"]["template_profiles_error"]

    # 3. Settings validator rejects '..' traversal, missing templates_dir on relative templates, directory targets, and ~$ lockfiles
    excel_core = _load_module(
        "excel_settings_core_reg",
        ANTIGRAVITY_DIR / "plugins" / "excel-365-mac-mcp-sjr" / "app" / "settings_core.py",
    )
    wp_core = _load_module(
        "wp_settings_core_reg",
        ANTIGRAVITY_DIR / "plugins" / "word-ppt-365-mcp-sjr" / "app" / "settings_core.py",
    )
    for mod in (excel_core, wp_core):
        with pytest.raises(ValueError, match=r"\.\."):
            mod.save_template_profiles(
                [
                    {
                        "name": "Traversal",
                        "workspace_paths": ["/tmp/x"],
                        "templates_dir": str(global_dir),
                        "word_template": "../other/Secret.dotx",
                    }
                ],
                home_dir=tmp_path,
            )
        with pytest.raises(ValueError, match="requires templates_dir"):
            mod.save_template_profiles(
                [
                    {
                        "name": "No Dir",
                        "workspace_paths": ["/tmp/x"],
                        "templates_dir": "",
                        "word_template": "Letterhead.dotx",
                    }
                ],
                home_dir=tmp_path,
            )
        # Absolute template path with blank templates_dir is still allowed
        abs_saved = mod.save_template_profiles(
            [
                {
                    "name": "Abs Path OK",
                    "workspace_paths": ["/tmp/x"],
                    "templates_dir": "",
                    "word_template": str(global_dir / "Global_Memo.docx"),
                }
            ],
            home_dir=tmp_path,
            profiles_file=tmp_path / f"abs_{mod.__name__}.json",
        )
        assert abs_saved["ok"] is True

        # Directory named *.json fails cleanly with zero orphaned temp files
        with pytest.raises(IsADirectoryError):
            mod.save_template_profiles([], home_dir=tmp_path, profiles_file=dir_as_json)
        assert list(tmp_path.glob(".dir_profiles.json.tmp.*")) == []

        # save_settings with templateProfiles targeting a directory aborts BEFORE writing mcp_config.json
        cfg_guard = tmp_path / f"cfg_guard_{mod.__name__}.json"
        cfg_guard.write_text(
            json.dumps({"mcpServers": {mod.SERVER_KEY: {"command": "python3", "args": [], "env": {}}}}),
            encoding="utf-8",
        )
        orig_cfg_bytes = cfg_guard.read_bytes()
        with pytest.raises(IsADirectoryError):
            mod.save_settings(
                {
                    "timeoutSeconds": 120,
                    "M365_MCP_MODE": "frontier",
                    "M365_MCP_PROFILE": "EXCEL,COMPACT" if mod is excel_core else "WORD,POWERPOINT",
                    "M365_MCP_TEMPLATE_PROFILES_FILE": str(dir_as_json),
                    "templateProfiles": [{"name": "Guard", "workspace_paths": ["/tmp/x"]}],
                },
                home_dir=tmp_path,
                config_path=cfg_guard,
                projects_dir=tmp_path,
            )
        assert cfg_guard.read_bytes() == orig_cfg_bytes

    # Word/PPT global template discovery filters out ~$ lockfiles and dotfiles
    lock_tpl_dir = tmp_path / "lock_tpl_dir"
    lock_tpl_dir.mkdir()
    (lock_tpl_dir / "Good.docx").write_bytes(b"ok")
    (lock_tpl_dir / "~$Good.docx").write_bytes(b"lock")
    (lock_tpl_dir / ".Hidden.pptx").write_bytes(b"hidden")
    discovered_global = wp_core._discover_templates(str(lock_tpl_dir), tmp_path)
    assert discovered_global["word"] == ["Good.docx"]
    assert discovered_global["ppt"] == []

    # Both app.html UIs guard against overwriting a switched Shared Profiles File and preserve templateProfiles.error
    for slug in ("excel-365-mac-mcp-sjr", "word-ppt-365-mcp-sjr"):
        html_text = (ANTIGRAVITY_DIR / "plugins" / slug / "app" / "app.html").read_text(encoding="utf-8")
        assert "loadedProfilesFile" in html_text
        assert "Save MCP Settings first to switch to the selected Shared Profiles File" in html_text
        assert "sc.templateProfiles && sc.templateProfiles.error" in html_text
