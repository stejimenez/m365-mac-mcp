"""
Tests for isolated Frontier Mode (M365_MCP_MODE=frontier).

Verifies:
1. Strict isolation: standard/default mode never imports `frontier` and registers 0 Frontier tools.
2. Profile interaction: Frontier tools register on EXCEL / EXCEL,COMPACT / full and skip WORD,POWERPOINT.
3. 25-sheet (150 rows x 55 cols) synthetic workbook benchmark & correctness for all 5 Frontier tools:
   - excel_frontier_map (TOC, dependency graph, warm cache speed)
   - excel_frontier_read_sheets (col BC / row 150 zero truncation, coordinate-keyed sparse rows)
   - excel_frontier_search (values, formulas, regex across all 25 tabs)
   - excel_frontier_trace (multi-hop cross-sheet precedents & dependents + range dependents)
   - excel_frontier_audit (errors, broken sheet refs, circular refs, R1C1 breaks, hardcoded literals)
4. Fallback parity: openpyxl-only fallback matches calamine+openpyxl output identically.
5. Read-only live_fallback behavior and AFK HARD STOP propagation on TimeoutError.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
import time
from pathlib import Path
from unittest.mock import AsyncMock

import pytest
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

ROOT_DIR = Path(__file__).resolve().parent.parent
SRC_DIR = ROOT_DIR / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from controllers.excel_controller import ExcelController
from frontier.analyzer import FrontierExcelAnalyzer
from frontier.register import FRONTIER_TOOL_NAMES
import frontier.snapshot_cache as snapshot_cache_mod


def _build_25_sheet_workbook(path: Path) -> Path:
    """Create a realistic 25-sheet workbook with wide 55-column (A..BC) & 150-row sheets."""
    wb = Workbook()

    # Sheet 1: Assumptions (inputs)
    ws_assump = wb.active
    ws_assump.title = "Assumptions"
    ws_assump["A1"] = "Driver"
    ws_assump["B1"] = "Value"
    ws_assump["A2"] = "Revenue Growth"
    ws_assump["B2"] = 0.12
    ws_assump["A3"] = "EBITDA Margin"
    ws_assump["B3"] = 0.30
    ws_assump["A4"] = "Discount Rate (WACC)"
    ws_assump["B4"] = 0.095

    # Sheet 2: Wide_Schedule (150 rows x 55 columns A..BC)
    ws_wide = wb.create_sheet("Wide_Schedule")
    ws_wide["A1"] = "Line Item"
    for col_idx in range(2, 56):  # B (2) through BC (55)
        ws_wide.cell(row=1, column=col_idx, value=f"P{col_idx - 1}")
    # Row 2: Base Revenue growing across all 54 periods using Assumptions!B2
    ws_wide["A2"] = "Revenue"
    ws_wide["B2"] = 1000
    for col_idx in range(3, 56):
        prev_col = get_column_letter(col_idx - 1)
        ws_wide.cell(row=2, column=col_idx, value=f"={prev_col}2*(1+Assumptions!$B$2)")
    # Row 3: EBITDA with intentional R1C1 break at column J (col 10) and hardcoded literal at column K (col 11)
    ws_wide["A3"] = "EBITDA"
    for col_idx in range(2, 56):
        c_let = get_column_letter(col_idx)
        if col_idx == 10:
            ws_wide.cell(row=3, column=col_idx, value=f"={c_let}2*0.25")  # R1C1 break
        elif col_idx == 11:
            ws_wide.cell(row=3, column=col_idx, value=999)  # hardcoded literal in formula row
        else:
            ws_wide.cell(row=3, column=col_idx, value=f"={c_let}2*Assumptions!$B$3")
    # Populate row 150 col BC (55) to verify zero truncation at 150x55
    ws_wide["A150"] = "Terminal Check"
    ws_wide["BC150"] = "=SUM(B2:BC2)"

    # Sheet 3: Summary (references Wide_Schedule + intentional audit defects)
    ws_sum = wb.create_sheet("Summary")
    ws_sum["A1"] = "Metric"
    ws_sum["B1"] = "Value"
    ws_sum["A2"] = "Final Period EBITDA"
    ws_sum["B2"] = "=Wide_Schedule!BC3"
    ws_sum["A3"] = "Broken Link Test"
    ws_sum["B3"] = "=NonExistentTab!A1"
    ws_sum["A4"] = "Error Token Test"
    ws_sum["B4"] = "#REF!"
    ws_sum["A5"] = "Self Circular Test"
    ws_sum["B5"] = "=B5+1"

    # Sheets 4..25: 22 supporting tabs (including 1 hidden tab)
    for idx in range(4, 26):
        ws = wb.create_sheet(f"Segment_{idx - 3:02d}")
        ws["A1"] = "Metric"
        ws["B1"] = "FY25"
        ws["C1"] = "FY26"
        ws["A2"] = f"Segment {idx - 3} Revenue"
        ws["B2"] = 100 * idx
        ws["C2"] = f"=B2*(1+Assumptions!$B$2)"
        if idx == 25:
            ws.sheet_state = "hidden"

    wb.save(str(path))
    wb.close()
    return path


def _inspect_server_subprocess(env_overrides: dict[str, str]) -> dict:
    """Import m365_mac_mcp_server in a fresh subprocess with controlled env vars."""
    env = os.environ.copy()
    env.pop("M365_MCP_MODE", None)
    env.pop("M365_MCP_PROFILE", None)
    env.update(env_overrides)
    code = (
        "import json, sys; "
        f"sys.path.insert(0, {str(SRC_DIR)!r}); "
        "import m365_mac_mcp_server as srv; "
        "print(json.dumps({"
        "'mode': srv._ACTIVE_MODE, "
        "'frontier_imported': 'frontier' in sys.modules, "
        "'tools': list(srv._REGISTERED_TOOL_NAMES), "
        "'read_only_has_map': 'excel_frontier_map' in srv._READ_ONLY_TOOLS, "
        "'anyof_tools': [n for n, t in getattr(getattr(srv.mcp, '_tool_manager', None), '_tools', {}).items() "
        "if 'anyOf' in json.dumps(getattr(t, 'parameters', {})) or 'oneOf' in json.dumps(getattr(t, 'parameters', {}))]"
        "}))"
    )
    proc = subprocess.run(
        [sys.executable, "-c", code],
        env=env,
        capture_output=True,
        text=True,
        check=True,
        timeout=30,
    )
    return json.loads(proc.stdout.strip())


def test_isolation_standard_mode_never_imports_frontier():
    """Default/standard mode must never import src/frontier or register Frontier tools."""
    res = _inspect_server_subprocess({"M365_MCP_PROFILE": "EXCEL,COMPACT"})
    assert res["mode"] == "standard"
    assert res["frontier_imported"] is False
    for name in FRONTIER_TOOL_NAMES:
        assert name not in res["tools"]
    assert res["read_only_has_map"] is False


def test_frontier_mode_profile_gating():
    """Frontier tools register on EXCEL,COMPACT and skip WORD,POWERPOINT."""
    res_excel = _inspect_server_subprocess(
        {"M365_MCP_MODE": "frontier", "M365_MCP_PROFILE": "EXCEL,COMPACT"}
    )
    assert res_excel["mode"] == "frontier"
    assert res_excel["frontier_imported"] is True
    assert res_excel["read_only_has_map"] is True
    for name in FRONTIER_TOOL_NAMES:
        assert name in res_excel["tools"]

    res_wp = _inspect_server_subprocess(
        {"M365_MCP_MODE": "frontier", "M365_MCP_PROFILE": "WORD,POWERPOINT"}
    )
    assert res_wp["mode"] == "frontier"
    for name in FRONTIER_TOOL_NAMES:
        assert name not in res_wp["tools"]


@pytest.mark.asyncio
async def test_frontier_25_sheet_map_read_search_trace_audit(tmp_path: Path):
    """End-to-end 25-sheet (150 x 55) test covering all 5 Frontier tools and warm caching."""
    wb_path = _build_25_sheet_workbook(tmp_path / "institutional_25_tabs.xlsx")
    excel = ExcelController()
    applescript = AsyncMock()
    analyzer = FrontierExcelAnalyzer(excel, applescript)

    # 1. Map (cold load)
    t0 = time.perf_counter()
    toc = await analyzer.map_workbook(file_path=str(wb_path))
    cold_sec = time.perf_counter() - t0
    assert toc["status"] == "success"
    assert toc["sheet_count"] == 25
    assert toc["cache_hit"] is False
    assert cold_sec < 5.0
    assert "Assumptions" in toc["sheet_dependency_graph"]["Wide_Schedule"]
    assert "Wide_Schedule" in toc["sheet_dependency_graph"]["Summary"]
    hidden_tabs = [s["sheet_name"] for s in toc["sheets"] if s.get("hidden")]
    assert hidden_tabs == ["Segment_22"]

    # Warm cache check (<100ms)
    t1 = time.perf_counter()
    toc_warm = await analyzer.map_workbook(file_path=str(wb_path))
    warm_ms = (time.perf_counter() - t1) * 1000
    assert toc_warm["cache_hit"] is True
    assert warm_ms < 100.0

    # 2. Read wide 150x55 sheet without truncation
    read_res = await analyzer.read_sheets(
        sheet_names=["Wide_Schedule"], file_path=str(wb_path)
    )
    assert read_res["status"] == "success"
    assert read_res["cache_hit"] is True
    sh = read_res["sheets"][0]
    assert sh["total_rows"] == 150
    assert sh["total_cols"] == 55
    assert "truncated" not in sh
    assert sh["rows"]["1"]["BC"] == "P54"
    assert sh["rows"]["150"]["A"] == "Terminal Check"
    assert sh["formulas"]["BC150"] == "=SUM(B2:BC2)"
    assert sh["rows"]["3"]["K"] == 999

    # 3. Cross-sheet search (values + formulas + regex)
    srch = await analyzer.search_workbook(query="WACC", file_path=str(wb_path))
    assert srch["total_matches"] == 1
    assert srch["hits"][0]["sheet"] == "Assumptions"
    assert srch["hits"][0]["cell"] == "A4"

    srch_fml = await analyzer.search_workbook(
        query=r"Assumptions!\$B\$3", file_path=str(wb_path), scope="formulas", regex=True
    )
    assert srch_fml["total_matches"] == 52  # 54 cols minus col J (break) and col K (hardcode)

    # 4. Multi-hop cross-sheet trace (Summary!B2 -> Wide_Schedule!BC3 -> Assumptions!B3)
    tr = await analyzer.trace_dependencies(
        sheet_name="Summary", cell="B2", file_path=str(wb_path), direction="precedents", max_depth=3
    )
    assert tr["status"] == "success"
    prec_targets = {(p["to_sheet"], p["to_ref"]) for p in tr["precedents"]}
    assert ("Wide_Schedule", "BC3") in prec_targets
    assert ("Assumptions", "B3") in prec_targets

    # Dependents trace from Assumptions!B3 -> Wide_Schedule!BC3 -> Summary!B2
    tr_dep = await analyzer.trace_dependencies(
        sheet_name="Assumptions", cell="B3", file_path=str(wb_path), direction="dependents", max_depth=2
    )
    dep_targets = {(d["dependent_sheet"], d["dependent_cell"]) for d in tr_dep["dependents"]}
    assert ("Wide_Schedule", "BC3") in dep_targets
    assert ("Summary", "B2") in dep_targets

    # Range dependent trace from Wide_Schedule!B2 -> Wide_Schedule!BC150 via SUM(B2:BC2)
    tr_rng = await analyzer.trace_dependencies(
        sheet_name="Wide_Schedule", cell="B2", file_path=str(wb_path), direction="dependents", max_depth=1
    )
    assert any(
        d["dependent_cell"] == "BC150" and d["via"] == "via_range"
        for d in tr_rng["dependents"]
    )

    # 5. Compact default 25-tab audit (heuristics omitted by default) + full heuristics opt-in
    aud_compact = await analyzer.audit_workbook(file_path=str(wb_path))
    assert aud_compact["status"] == "success"
    assert aud_compact["sheets_audited"] == 25
    assert aud_compact["clean"] is False
    assert aud_compact["summary"]["error_cells"] >= 1
    assert "r1c1_inconsistencies" not in aud_compact
    assert "suspicious_literals" not in aud_compact
    assert any(e["cell"] == "B4" and e["error"] == "#REF!" for e in aud_compact["error_cells"])
    assert any(b["missing_sheet"] == "NonExistentTab" for b in aud_compact["broken_sheet_refs"])
    assert any(c["cell"] == "B5" for c in aud_compact["self_circular_refs"])

    aud = await analyzer.audit_workbook(file_path=str(wb_path), include_heuristics=True)
    assert any(r["cell"] == "J3" for r in aud["r1c1_inconsistencies"])
    assert any(h["cell"] == "K3" and h["value"] == 999 for h in aud["suspicious_literals"])


@pytest.mark.asyncio
async def test_frontier_openpyxl_fallback_parity(tmp_path: Path, monkeypatch):
    """Disabling python-calamine must seamlessly fall back to openpyxl with identical output."""
    wb_path = _build_25_sheet_workbook(tmp_path / "parity.xlsx")
    excel = ExcelController()
    applescript = AsyncMock()

    analyzer_fast = FrontierExcelAnalyzer(excel, applescript)
    res_fast = await analyzer_fast.read_sheets(sheet_names=["Assumptions", "Summary"], file_path=str(wb_path))

    monkeypatch.setattr(snapshot_cache_mod, "_try_import_calamine", lambda: None)
    analyzer_fb = FrontierExcelAnalyzer(excel, applescript)
    res_fb = await analyzer_fb.read_sheets(sheet_names=["Assumptions", "Summary"], file_path=str(wb_path))

    assert res_fb["engine"] == "openpyxl"
    assert res_fast["sheets"] == res_fb["sheets"]


@pytest.mark.asyncio
async def test_frontier_live_fallback_read_only_and_afk_hard_stop(tmp_path: Path):
    """live_fallback=True opens read-only, closes what it opened, and propagates AFK HARD STOP on timeout."""
    wb_path = _build_25_sheet_workbook(tmp_path / "live_fb.xlsx")
    excel = ExcelController()

    # Case A: Successful read-only live fallback
    as_ok = AsyncMock()
    as_ok.find_open_excel_workbook_by_path.return_value = None
    as_ok.open_excel_file.return_value = {"workbook_name": "live_fb.xlsx"}
    as_ok.batch_read_live_excel_ranges.return_value = {
        "results": [
            {
                "sheet_name": "Summary",
                "values": [
                    ["Metric", "Value"],
                    ["Final Period EBITDA", 12345.67],
                ],
            }
        ]
    }
    analyzer_ok = FrontierExcelAnalyzer(excel, as_ok)
    res_ok = await analyzer_ok.read_sheets(
        sheet_names=["Summary"], file_path=str(wb_path), live_fallback=True
    )
    assert res_ok["live_fallback_used"] is True
    assert res_ok["sheets"][0]["rows"]["2"]["B"] == 12345.67
    as_ok.open_excel_file.assert_awaited_once_with(str(wb_path.resolve()), read_only=True, activate=False)
    as_ok.close_excel_workbook.assert_awaited_once_with(workbook_name="live_fb.xlsx", save_changes="no")

    # Case B: TimeoutError triggers AFK HARD STOP
    as_to = AsyncMock()
    as_to.find_open_excel_workbook_by_path.return_value = None
    as_to.open_excel_file.side_effect = TimeoutError("AppleScript timed out waiting on Grant Access")
    analyzer_to = FrontierExcelAnalyzer(excel, as_to)
    res_to = await analyzer_to.read_sheets(
        sheet_names=["Summary"], file_path=str(wb_path), live_fallback=True
    )
    assert res_to["awaiting_user_action"] is True
    assert "HARD STOP" in res_to["hint"]
    as_to.close_excel_workbook.assert_not_awaited()


@pytest.mark.asyncio
async def test_frontier_regex_redos_guards_and_read_sheets_annotation(tmp_path: Path):
    """Frontier search rejects nested-quantifier ReDoS/invalid/oversized regexes and annotations reflect live_fallback."""
    wb_path = _build_25_sheet_workbook(tmp_path / "regex_guard.xlsx")
    excel = ExcelController()
    analyzer = FrontierExcelAnalyzer(excel, AsyncMock())

    with pytest.raises(ValueError, match="nested-quantifier"):
        await analyzer.search_workbook(query=r"(a+)+$", file_path=str(wb_path), regex=True)

    with pytest.raises(ValueError, match="exceeds"):
        await analyzer.search_workbook(query="a" * 300, file_path=str(wb_path), regex=True)

    with pytest.raises(ValueError, match="Invalid regular expression"):
        await analyzer.search_workbook(query="[unclosed", file_path=str(wb_path), regex=True)

    res_sub = _inspect_server_subprocess(
        {"M365_MCP_MODE": "frontier", "M365_MCP_PROFILE": "EXCEL,COMPACT"}
    )
    assert res_sub["read_only_has_map"] is True
    assert res_sub["anyof_tools"] == []

    res_full = _inspect_server_subprocess(
        {"M365_MCP_MODE": "frontier", "M365_MCP_PROFILE": "FULL", "M365_MCP_ENABLE_APPLESCRIPT": "false"}
    )
    assert res_full["anyof_tools"] == []


@pytest.mark.asyncio
async def test_frontier_map_hashes_and_diff_workbooks(tmp_path: Path):
    """excel_frontier_map emits per-sheet structure/value hashes and excel_frontier_diff separates direct edits from cascading recalculations."""
    import openpyxl

    base_path = tmp_path / "base.xlsx"
    curr_path = tmp_path / "curr.xlsx"

    def _make_wb(path: Path, rent: float, add_new_tab: bool = False, extra_formula_edit: bool = False):
        wb = openpyxl.Workbook()
        ws_a = wb.active
        ws_a.title = "Assumptions"
        ws_a["A1"] = "Driver"
        ws_a["B1"] = "Value"
        ws_a["A2"] = "Plant Rent"
        ws_a["B2"] = rent
        ws_a["A3"] = "Tax Rate"
        ws_a["B3"] = 0.25

        ws_p = wb.create_sheet("PnL")
        ws_p["A1"] = "Line"
        ws_p["B1"] = "Y1"
        ws_p["A2"] = "Rent Expense"
        ws_p["B2"] = "=Assumptions!B2*12" if not extra_formula_edit else "=Assumptions!B2*10"

        ws_u = wb.create_sheet("Untouched")
        ws_u["A1"] = "Note"
        ws_u["B1"] = "Static reference"

        if add_new_tab:
            ws_n = wb.create_sheet("Audit_Log")
            ws_n["A1"] = "Check"
            ws_n["B1"] = "PASS"

        wb.save(path)

    _make_wb(base_path, rent=19.0)
    _make_wb(curr_path, rent=25.0, add_new_tab=True)

    excel = ExcelController()
    analyzer = FrontierExcelAnalyzer(excel, AsyncMock())

    # 1. Map emits deterministic 12-char hashes
    m_base = await analyzer.map_workbook(file_path=str(base_path))
    m_curr = await analyzer.map_workbook(file_path=str(curr_path))
    assert len(m_base["workbook_structure_hash"]) == 12
    assert len(m_base["workbook_value_hash"]) == 12
    base_by_name = {s["sheet_name"]: s for s in m_base["sheets"]}
    curr_by_name = {s["sheet_name"]: s for s in m_curr["sheets"]}
    assert base_by_name["Assumptions"]["structure_hash"] != curr_by_name["Assumptions"]["structure_hash"]
    assert base_by_name["PnL"]["structure_hash"] == curr_by_name["PnL"]["structure_hash"]
    assert base_by_name["Untouched"]["structure_hash"] == curr_by_name["Untouched"]["structure_hash"]

    # 2. Identical diff fast path
    same = await analyzer.diff_workbooks(
        baseline_file_path=str(base_path), current_file_path=str(base_path)
    )
    assert same["identical"] is True
    assert same["recommended_sheets_to_audit"] == []
    assert same["summary"]["total_direct_edits"] == 0

    # 3. Direct input edit + added sheet + untouched sheet skipped
    diff = await analyzer.diff_workbooks(
        baseline_file_path=str(base_path), current_file_path=str(curr_path)
    )
    assert diff["identical"] is False
    assert diff["added_sheets"] == ["Audit_Log"]
    assert diff["removed_sheets"] == []
    assert "Untouched" in diff["unchanged_sheets"]
    assert len(diff["directly_edited_sheets"]) == 1
    ed = diff["directly_edited_sheets"][0]
    assert ed["sheet_name"] == "Assumptions"
    assert ed["total_direct_edits"] == 1
    assert ed["direct_edits"][0]["cell"] == "B2"
    assert ed["direct_edits"][0]["edit_type"] == "input_changed"
    assert ed["direct_edits"][0]["old"] == 19
    assert ed["direct_edits"][0]["new"] == 25
    assert "PnL" in diff["downstream_impacted_sheets"]
    assert set(diff["recommended_sheets_to_audit"]) == {"Assumptions", "Audit_Log"}


@pytest.mark.asyncio
async def test_frontier_diff_cascading_recalc_and_new_errors():
    """excel_frontier_diff separates cascading recalculated formula outputs from direct edits and flags new downstream Excel errors."""
    from frontier.snapshot_cache import SheetSnapshot, WorkbookSnapshot

    base_snap = WorkbookSnapshot(
        source_key="base",
        file_path="/tmp/base.xlsx",
        workbook_id=None,
        sheet_order=["Assumptions", "PnL", "Static"],
        sheets={
            "Assumptions": SheetSnapshot(
                name="Assumptions",
                hidden=False,
                max_row=2,
                max_col=2,
                values={(1, 1): "Driver", (1, 2): "Val", (2, 1): "Units", (2, 2): 100},
            ),
            "PnL": SheetSnapshot(
                name="PnL",
                hidden=False,
                max_row=3,
                max_col=2,
                values={(1, 1): "Metric", (1, 2): "Y1", (2, 1): "Rev", (2, 2): 1000, (3, 1): "Margin", (3, 2): 0.25},
                formulas={(2, 2): "=Assumptions!B2*10", (3, 2): "=100/Assumptions!B2"},
            ),
            "Static": SheetSnapshot(
                name="Static",
                hidden=False,
                max_row=1,
                max_col=1,
                values={(1, 1): "Unchanged"},
            ),
        },
        external_links_count=0,
        engine="openpyxl",
        loaded_at=0.0,
    )

    curr_snap = WorkbookSnapshot(
        source_key="curr",
        file_path="/tmp/curr.xlsx",
        workbook_id=None,
        sheet_order=["Assumptions", "PnL", "Static"],
        sheets={
            "Assumptions": SheetSnapshot(
                name="Assumptions",
                hidden=False,
                max_row=2,
                max_col=2,
                values={(1, 1): "Driver", (1, 2): "Val", (2, 1): "Units", (2, 2): 0},
            ),
            "PnL": SheetSnapshot(
                name="PnL",
                hidden=False,
                max_row=3,
                max_col=2,
                values={(1, 1): "Metric", (1, 2): "Y1", (2, 1): "Rev", (2, 2): 0, (3, 1): "Margin", (3, 2): "#DIV/0!"},
                formulas={(2, 2): "=Assumptions!B2*10", (3, 2): "=100/Assumptions!B2"},
            ),
            "Static": SheetSnapshot(
                name="Static",
                hidden=False,
                max_row=1,
                max_col=1,
                values={(1, 1): "Unchanged"},
            ),
        },
        external_links_count=0,
        engine="openpyxl",
        loaded_at=0.0,
    )

    # Downstream PnL has identical structure_hash, different value_hash
    assert base_snap.sheets["PnL"].structure_hash == curr_snap.sheets["PnL"].structure_hash
    assert base_snap.sheets["PnL"].value_hash != curr_snap.sheets["PnL"].value_hash

    analyzer = FrontierExcelAnalyzer(ExcelController(), AsyncMock())

    async def _fake_get_snapshot(excel_ctrl, file_path=None, workbook_id=None):
        return (base_snap, True) if file_path == "/tmp/base.xlsx" else (curr_snap, True)

    analyzer.cache.get_snapshot = _fake_get_snapshot  # type: ignore[method-assign]

    diff = await analyzer.diff_workbooks(
        baseline_file_path="/tmp/base.xlsx",
        current_file_path="/tmp/curr.xlsx",
    )
    assert diff["unchanged_sheets"] == ["Static"]
    assert len(diff["directly_edited_sheets"]) == 1
    assert diff["directly_edited_sheets"][0]["sheet_name"] == "Assumptions"
    assert len(diff["cascading_recalc_sheets"]) == 1
    casc = diff["cascading_recalc_sheets"][0]
    assert casc["sheet_name"] == "PnL"
    assert casc["recalculated_cell_count"] == 2
    assert casc["new_excel_error_count"] == 1
    assert casc["new_excel_errors"][0]["cell"] == "B3"
    assert casc["new_excel_errors"][0]["error"] == "#DIV/0!"
    # Both Assumptions (direct edit) and PnL (new error) are recommended for targeted audit
    assert diff["recommended_sheets_to_audit"] == ["Assumptions", "PnL"]


@pytest.mark.asyncio
async def test_frontier_array_formula_and_empty_string_stability(tmp_path: Path):
    """ArrayFormula objects and empty strings ('') produce deterministic hashes and zero false-positive diffs."""
    import openpyxl
    from openpyxl.worksheet.formula import ArrayFormula

    p1 = tmp_path / "arr1.xlsx"
    p2 = tmp_path / "arr2.xlsx"
    for p, include_empty in ((p1, True), (p2, False)):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Model"
        ws["A1"] = "Header"
        ws["A2"] = ArrayFormula("A2", '=CONCAT("Q", 1)')
        if include_empty:
            ws["B2"] = ""
        wb.save(p)

    analyzer = FrontierExcelAnalyzer(ExcelController(), AsyncMock())
    diff = await analyzer.diff_workbooks(
        baseline_file_path=str(p1), current_file_path=str(p2)
    )
    assert diff["identical"] is True
    assert diff["summary"]["total_direct_edits"] == 0
    assert diff["unchanged_sheets"] == ["Model"]


@pytest.mark.asyncio
async def test_frontier_in_memory_snapshot_serializes_with_workbook_lock():
    """FrontierSnapshotCache.get_snapshot holds _get_wb_lock so in-memory snapshots cannot race with mutations."""
    import asyncio
    from frontier.snapshot_cache import FrontierSnapshotCache

    excel = ExcelController()
    created = await excel.create_workbook(title="Lock Check", sheet_name="Inputs")
    wid = created["workbook_id"]
    cache = FrontierSnapshotCache()
    try:
        wb_lock = excel._get_wb_lock(wid)
        entered = asyncio.Event()
        release = asyncio.Event()

        async def _hold_lock():
            async with wb_lock:
                entered.set()
                await release.wait()

        holder = asyncio.create_task(_hold_lock())
        await entered.wait()

        snap_task = asyncio.create_task(cache.get_snapshot(excel, workbook_id=wid))
        await asyncio.sleep(0.05)
        assert not snap_task.done(), "get_snapshot must wait for workbook mutation lock"

        release.set()
        await holder
        snap, hit = await snap_task
        assert hit is False
        assert snap.sheet_order == ["Inputs"]
    finally:
        await excel.close_workbook(wid)


@pytest.mark.asyncio
async def test_frontier_map_comment_count_and_read_sheets_include_comments(tmp_path):
    """Frontier map surfaces comment_count per sheet and read_sheets(include_comments=True) returns clean Notes & Threaded Comments without boilerplate."""
    from frontier.analyzer import FrontierExcelAnalyzer

    excel = ExcelController()
    wb_path = tmp_path / "frontier_comments.xlsx"
    created = await excel.create_workbook(title="FrontierComments", sheet_names=["Assumptions", "Output"])
    wid = created["workbook_id"]
    try:
        await excel.batch_write_ranges(
            workbook_id=wid,
            operations=[
                {"sheet_name": "Assumptions", "start_cell": "A1", "data": [["Driver", "Val"], ["WACC", 0.14], ["Growth", 0.03]]},
                {"sheet_name": "Output", "start_cell": "A1", "data": [["NPV", "=Assumptions!B2*100"]]},
            ],
        )
        await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Assumptions",
                    "comments": [
                        {"cell": "B2", "text": "Source: Damodaran Jan 2026", "author": "Analyst"},
                        {"cell": "B3", "text": "Long-term US CPI anchor", "author": "Partner", "type": "threaded"},
                    ],
                }
            ],
        )
        await excel.save_workbook(wid, str(wb_path))
    finally:
        await excel.close_workbook(wid)

    analyzer = FrontierExcelAnalyzer(excel, None)
    mp = await analyzer.map_workbook(file_path=str(wb_path))
    sh_map = {s["sheet_name"]: s for s in mp["sheets"]}
    assert sh_map["Assumptions"]["comment_count"] == 2
    assert "comment_count" not in sh_map["Output"]

    rd_no = await analyzer.read_sheets(sheet_names=["Assumptions"], file_path=str(wb_path), include_comments=False)
    assert "comments" not in rd_no["sheets"][0]

    rd_yes = await analyzer.read_sheets(sheet_names=["Assumptions"], file_path=str(wb_path), include_comments=True)
    cm = rd_yes["sheets"][0]["comments"]
    assert cm["B2"]["type"] == "note" and cm["B2"]["text"] == "Source: Damodaran Jan 2026"
    assert cm["B3"]["type"] == "threaded" and cm["B3"]["text"] == "Long-term US CPI anchor"
    assert "[Threaded comment]" not in cm["B3"]["text"]


@pytest.mark.asyncio
async def test_audit_v342_frontier_security_chunking_diff_and_refs(tmp_path, monkeypatch):
    """Regression suite for v3.4.2 audit fixes in Frontier mode: .xlsb zip-bomb, ReDoS guard, wide-sheet live chunking, diff validation, lowercase refs."""
    import asyncio
    import zipfile
    from openpyxl import Workbook
    from frontier.analyzer import FrontierExcelAnalyzer
    from frontier.dependency_graph import extract_formula_refs
    from integrations.applescript.base import FocusCollisionError
    import utils.config as _cfg_mod

    # 1. dependency_graph handles lowercase refs & ignores unquoted sheet names with spaces
    refs = extract_formula_refs("=sum(a1:a5)+b2+'My Sheet'!c3", "Sheet1")
    coords = {(r["sheet"], r["ref"]) for r in refs}
    assert ("Sheet1", "A1:A5") in coords
    assert ("Sheet1", "B2") in coords
    assert ("My Sheet", "C3") in coords

    # 2. .xlsb zip-bomb rejected by FrontierSnapshotCache
    xlsb_bomb = tmp_path / "bomb.xlsb"
    with zipfile.ZipFile(xlsb_bomb, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/workbook.bin", b"A" * 2048)
    monkeypatch.setenv("M365_MCP_MAX_UNCOMPRESSED_MB", "0.0001")
    with pytest.raises(ValueError, match="safety limit"):
        _cfg_mod.assert_safe_zip_size(xlsb_bomb)
    monkeypatch.delenv("M365_MCP_MAX_UNCOMPRESSED_MB", raising=False)

    # Build a small test workbook for search / diff / wide-sheet live fallback
    wb_path = tmp_path / "wide_frontier.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Wide"
    # 100 rows x 50 cols = 5,000 cells (> 3,000 live band cap) with uncached formulas in row 1 & row 90
    ws["A1"] = 10
    ws["B1"] = "=A1*2"
    ws.cell(row=100, column=50, value="=A1*3")
    wb.save(str(wb_path))
    wb.close()

    # 3. ReDoS guard rejects nested quantifiers and overlapping alternations
    excel = ExcelController()
    analyzer = FrontierExcelAnalyzer(excel, AsyncMock())
    for evil in ("((a+))+", "(a|aa)+", "(a+)*", "((a|aa))+", "(?:(?:a|aa))+"):
        with pytest.raises(ValueError, match="Unsafe"):
            await analyzer.search_workbook(query=evil, regex=True, file_path=str(wb_path))

    # 4. Wide-sheet live_fallback auto-chunks 100x50 (5,000 cells) into <=3,000-cell bands
    band_calls = []

    class _FakeBridge:
        async def find_open_excel_workbook_by_path(self, _p):
            return {"name": "wide_frontier.xlsx", "full_name": str(wb_path), "saved": True}

        async def open_excel_file(self, _p, read_only=True, activate=False):
            return {"status": "success", "workbook_name": "wide_frontier.xlsx", "already_open": True}

        async def batch_read_live_excel_ranges(self, ranges, workbook_name=None, **_kw):
            band_calls.append(list(ranges))
            results = []
            for spec in ranges:
                rref = spec["range_ref"]
                # Parse start/end rows to synthesize matching grid
                parts = rref.split(":")
                r1 = int("".join(ch for ch in parts[0] if ch.isdigit()))
                r2 = int("".join(ch for ch in parts[1] if ch.isdigit()))
                grid = [[None] * 50 for _ in range(r2 - r1 + 1)]
                if r1 <= 1 <= r2:
                    grid[1 - r1][0] = 10
                    grid[1 - r1][1] = 20
                if r1 <= 100 <= r2:
                    grid[100 - r1][49] = 30
                results.append({"sheet_name": spec["sheet_name"], "range": rref, "values": grid, "truncated": False})
            return {"status": "success", "results": results}

        async def close_excel_workbook(self, **_kw):
            return {"status": "success"}

    analyzer_live = FrontierExcelAnalyzer(excel, _FakeBridge())
    rd = await analyzer_live.read_sheets(
        sheet_names=["Wide"], file_path=str(wb_path), max_rows=100, max_cols=50, live_fallback=True
    )
    assert len(band_calls) == 1
    assert len(band_calls[0]) >= 2, f"Expected >=2 chunked row bands, got {band_calls[0]}"
    assert rd["sheets"][0]["rows"]["1"]["B"] == 20
    assert rd["sheets"][0]["rows"]["100"]["AX"] == 30
    assert "uncached_formula_count" not in rd["sheets"][0]

    # 4b. FocusCollisionError & PermissionError surface awaiting_user_action=True in live_fallback
    for exc_obj in (
        FocusCollisionError("Excel busy", app_name="Microsoft Excel", active_document="User.xlsx", target_document="wide_frontier.xlsx"),
        PermissionError("Automation -1743 denied"),
    ):
        err_bridge = AsyncMock()
        err_bridge.find_open_excel_workbook_by_path = AsyncMock(side_effect=exc_obj)
        an_err = FrontierExcelAnalyzer(excel, err_bridge)
        res_err = await an_err.read_sheets(sheet_names=["Wide"], file_path=str(wb_path), live_fallback=True)
        assert res_err.get("awaiting_user_action") is True
        assert "HARD STOP" in (res_err.get("hint") or "")

    # 5. diff_workbooks rejects typoed sheet_names and maps timeout to ValueError
    with pytest.raises(ValueError, match="None of the requested sheet_names"):
        await analyzer.diff_workbooks(
            baseline_file_path=str(wb_path),
            current_file_path=str(wb_path),
            sheet_names=["TypoSheet"],
        )

    async def _slow_wait_for(coro, timeout=None):
        coro.close()
        raise asyncio.TimeoutError()

    monkeypatch.setattr(asyncio, "wait_for", _slow_wait_for)
    with pytest.raises(ValueError, match="timed out"):
        await analyzer.diff_workbooks(
            baseline_file_path=str(wb_path),
            current_file_path=str(wb_path),
        )


@pytest.mark.asyncio
async def test_frontier_map_scenario_count_and_read_sheets_include_scenarios(tmp_path):
    """Frontier map surfaces scenario_count per sheet and read_sheets(include_scenarios=True) returns clean Scenario Manager entries (zero new tools)."""
    from frontier.analyzer import FrontierExcelAnalyzer

    excel = ExcelController()
    wb_path = tmp_path / "frontier_scenarios.xlsx"
    created = await excel.create_workbook(title="FrontierScen", sheet_names=["Assumptions", "Output"])
    wid = created["workbook_id"]
    try:
        await excel.batch_write_ranges(
            wid,
            operations=[
                {"sheet_name": "Assumptions", "start_cell": "A1", "data": [["Cap", 62491], ["Sat", 41888]]},
                {"sheet_name": "Output", "start_cell": "A1", "data": [["Total", "=Assumptions!B1+Assumptions!B2"]]},
            ],
        )
        await excel.batch_format_workbook(
            wid,
            operations=[
                {
                    "sheet_name": "Assumptions",
                    "scenarios": [
                        {"name": "Base Case", "cells": {"B1": 62491, "B2": 41888}},
                        {"name": "Bull Case", "cells": {"B1": 69849, "B2": 48810}},
                    ],
                }
            ],
        )
        await excel.save_workbook(wid, str(wb_path))
    finally:
        await excel.close_workbook(wid)

    analyzer = FrontierExcelAnalyzer(excel, None)
    mp = await analyzer.map_workbook(file_path=str(wb_path))
    by_sh = {s["sheet_name"]: s for s in mp["sheets"]}
    assert by_sh["Assumptions"]["scenario_count"] == 2
    assert "scenario_count" not in by_sh["Output"]

    rd_no = await analyzer.read_sheets(sheet_names=["Assumptions"], file_path=str(wb_path), include_scenarios=False)
    assert "scenarios" not in rd_no["sheets"][0]

    rd_yes = await analyzer.read_sheets(sheet_names=["Assumptions"], file_path=str(wb_path), include_scenarios=True)
    sc = rd_yes["sheets"][0]["scenarios"]
    assert sc["scenario_count"] == 2
    assert sc["current_scenario"] == "Base Case"
    assert sc["scenarios"][1]["name"] == "Bull Case"
    assert sc["scenarios"][1]["cells"] == {"B1": 69849, "B2": 48810}

    # Frontier map & read_sheets also handle blank <inputCells r="B3"/> (missing val attr) without crashing openpyxl read_only=True
    import zipfile

    blank_path = tmp_path / "frontier_blank_scenario.xlsx"
    with zipfile.ZipFile(wb_path, "r") as zin, zipfile.ZipFile(blank_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(
                    b"</scenario>",
                    b'<inputCells r="B3"/></scenario>',
                    1,
                )
            zout.writestr(item, data)
    mp_blank = await analyzer.map_workbook(file_path=str(blank_path))
    assert mp_blank["status"] == "success"
    rd_blank = await analyzer.read_sheets(
        sheet_names=["Assumptions"], file_path=str(blank_path), include_scenarios=True
    )
    assert rd_blank["sheets"][0]["scenarios"]["scenarios"][0]["cells"]["B3"] is None


@pytest.mark.asyncio
async def test_frontier_45_sheet_map_compaction_and_full_workflow(tmp_path):
    """Frontier Mode handles 45-sheet workbooks end-to-end and auto-compacts excel_frontier_map above 25 tabs."""
    import openpyxl
    from frontier.analyzer import FrontierExcelAnalyzer

    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "Assumptions"
    ws0.append(["Driver", *[f"Y{i}" for i in range(1, 12)]])
    ws0.append(["BaseRev", *[100 + i * 10 for i in range(1, 12)]])

    for idx in range(1, 45):
        ws = wb.create_sheet(title=f"Tab_{idx:02d}")
        ws.append(["LineItem", *[f"C{c}" for c in range(1, 12)]])
        ws.append(["Rev", "=Assumptions!B2*1.05", *[idx * c for c in range(2, 12)]])

    wb_path = tmp_path / "model_45_sheets.xlsx"
    wb.save(wb_path)
    wb.close()

    analyzer = FrontierExcelAnalyzer(ExcelController(), None)
    mp = await analyzer.map_workbook(file_path=str(wb_path))
    assert mp["status"] == "success"
    assert mp["sheet_count"] == 45
    assert mp.get("map_compact") is True
    for s in mp["sheets"]:
        assert "references_sheets" not in s
        if "header_preview" in s:
            assert len(s["header_preview"]["columns"]) <= 6
    assert "Tab_44" in mp["sheet_dependency_graph"]
    assert mp["sheet_dependency_graph"]["Tab_44"] == ["Assumptions"]

    rd = await analyzer.read_sheets(sheet_names=["Assumptions", "Tab_44"], file_path=str(wb_path))
    assert rd["status"] == "success"
    assert len(rd["sheets"]) == 2
    assert rd["sheets"][1]["formulas"]["B2"] == "=Assumptions!B2*1.05"

    srch = await analyzer.search_workbook(query="BaseRev", file_path=str(wb_path))
    assert srch["status"] == "success"
    assert srch["total_matches"] >= 1

    aud = await analyzer.audit_workbook(file_path=str(wb_path))
    assert aud["status"] == "success"
    assert aud["sheets_audited"] == 45
    assert aud["clean"] is True

    diff = await analyzer.diff_workbooks(
        baseline_file_path=str(wb_path), current_file_path=str(wb_path)
    )
    assert diff["status"] == "success"
    assert diff["identical"] is True


@pytest.mark.asyncio
async def test_frontier_40k_formula_sheet_trace_and_slice_performance():
    """Frontier Mode handles a 40,000-formula sheet cleanly across window slicing, row-bucketed tracing, and auditing."""
    import time
    from frontier.analyzer import FrontierExcelAnalyzer
    from frontier.dependency_graph import trace_cell_dependencies
    from frontier.snapshot_cache import SheetSnapshot, WorkbookSnapshot

    # Build a 2,000-row x 20-col formula grid (40,000 formulas) + wide summary formula spanning >20 row buckets
    vals = {(1, 1): "Input", (2, 1): 100.0}
    fmls = {}
    for r in range(2, 2002):
        vals[(r, 2)] = float(r)
        for c in range(3, 23):
            if c == 3:
                fmls[(r, c)] = f"=SUM(B{r}:B{min(r + 2, 2001)})"
            else:
                fmls[(r, c)] = f"=C{r}*{c}"
            vals[(r, c)] = float(r * c)
    # Wide range formula spanning all 2,000 rows (>20 buckets of 64 rows -> wide overflow list)
    fmls[(2002, 3)] = "=SUM(B2:B2001)"
    vals[(2002, 3)] = 2003000.0

    sh = SheetSnapshot(
        name="Calc40K",
        hidden=False,
        max_row=2002,
        max_col=22,
        values=vals,
        formulas=fmls,
    )
    snap = WorkbookSnapshot(
        source_key="mem:40k",
        file_path=None,
        workbook_id="wb_40k",
        sheet_order=["Calc40K"],
        sheets={"Calc40K": sh},
        external_links_count=0,
        engine="in_memory",
        loaded_at=time.time(),
    )
    assert len(sh.formulas) == 40001

    t0 = time.monotonic()
    tr_dep = trace_cell_dependencies(snap, "Calc40K", "B500", direction="dependents", max_depth=1)
    tr_prec = trace_cell_dependencies(snap, "Calc40K", "C2002", direction="precedents", max_depth=1)
    elapsed_trace = time.monotonic() - t0
    assert elapsed_trace < 10.0, f"40K-formula trace took too long: {elapsed_trace:.2f}s"

    dep_cells = {d["dependent_cell"] for d in tr_dep["dependents"]}
    assert "C500" in dep_cells
    assert "C2002" in dep_cells
    assert tr_prec["precedents"][0]["to_ref"] == "B2:B2001"
    assert tr_prec["precedents"][0]["non_empty_cells"] == 2000

    # Window-first read_sheets slice on 40K-formula sheet
    analyzer = FrontierExcelAnalyzer(ExcelController(), None)

    async def _fake_get_snapshot(*args, **kwargs):
        return snap, True

    analyzer.cache.get_snapshot = _fake_get_snapshot  # type: ignore[method-assign]
    t1 = time.monotonic()
    rd = await analyzer.read_sheets(
        sheet_names=["Calc40K"], row_range="500:505", col_range="B:D", include_formulas=True
    )
    elapsed_slice = time.monotonic() - t1
    assert elapsed_slice < 2.0, f"40K-formula window slice took too long: {elapsed_slice:.2f}s"
    assert set(rd["sheets"][0]["rows"].keys()) == {"500", "501", "502", "503", "504", "505"}
    assert rd["sheets"][0]["formulas"]["C500"] == "=SUM(B500:B502)"

    aud = await analyzer.audit_workbook()
    assert aud["status"] == "success"
    assert aud["total_formulas"] == 40001
    assert aud["clean"] is True


def test_default_max_office_uncompressed_bytes_750mb(monkeypatch):
    """Default Office uncompressed archive ceiling is 750 MB and respects M365_MCP_MAX_UNCOMPRESSED_MB."""
    from utils.config import get_max_office_uncompressed_bytes

    monkeypatch.delenv("M365_MCP_MAX_UNCOMPRESSED_MB", raising=False)
    assert get_max_office_uncompressed_bytes() == 750 * 1024 * 1024

    monkeypatch.setenv("M365_MCP_MAX_UNCOMPRESSED_MB", "1024")
    assert get_max_office_uncompressed_bytes() == 1024 * 1024 * 1024









