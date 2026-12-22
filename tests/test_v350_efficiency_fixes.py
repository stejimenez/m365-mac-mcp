"""Regression tests for the 7 agent-efficiency upgrades (v3.5.0)."""

import sys
from pathlib import Path
from unittest.mock import AsyncMock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import openpyxl
import pytest

from controllers.excel_controller import ExcelController
from frontier.analyzer import FrontierExcelAnalyzer
from integrations.applescript.base import FocusCollisionError, _FS, _GS, _RS, _US
from integrations.applescript.excel_assertions import collect_assert_ranges, evaluate_assert_checks
from integrations.applescript_bridge import AppleScriptBridge


@pytest.mark.asyncio
async def test_fix1_frontier_audit_compact_default_and_sheets_alias(tmp_path: Path):
    """Fix 1: excel_frontier_audit is compact by default, gates heuristics behind include_heuristics=True, and accepts sheets=[...]."""
    wb_path = tmp_path / "compact_audit.xlsx"
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Schedule"
    for idx, col in enumerate(("B", "C", "D", "E", "F"), start=2):
        ws1[f"{col}2"] = f"Y{idx - 1}"
        ws1[f"{col}3"] = f"={col}1*2"
    ws1["E3"] = "=E1*3"  # R1C1 inconsistency
    ws1["F3"] = 999  # suspicious hardcoded literal
    ws2 = wb.create_sheet("CleanTab")
    ws2["A1"] = 42
    wb.save(wb_path)

    excel = ExcelController(applescript=None)
    analyzer = FrontierExcelAnalyzer(excel, AsyncMock())

    # Default compact mode: clean=True (no errors/broken refs/circulars), heuristics omitted
    res_compact = await analyzer.audit_workbook(file_path=str(wb_path))
    assert res_compact["status"] == "success"
    assert res_compact["clean"] is True
    assert "r1c1_inconsistencies" not in res_compact
    assert "suspicious_literals" not in res_compact
    assert "r1c1_inconsistencies" not in res_compact["summary"]
    assert "external_links" in res_compact

    # Opt-in heuristics + sheets=[...] alias
    res_heur = await analyzer.audit_workbook(
        file_path=str(wb_path),
        sheets=["Schedule"],
        include_heuristics=True,
    )
    assert res_heur["sheets_audited"] == 1
    assert res_heur["clean"] is False
    assert len(res_heur["r1c1_inconsistencies"]) >= 1
    assert len(res_heur["suspicious_literals"]) >= 1


@pytest.mark.asyncio
async def test_fix2_excel_live_test_scenarios_single_call_with_assertions():
    """Fix 2: excel_live_test_scenarios runs snapshot + base + N scenarios + restore in 1 AppleScript call and evaluates assertions."""
    bridge = AppleScriptBridge(default_timeout=30.0)
    captured = {}

    esc = "\x1b"
    # Build mock response: wbName <ESC> __BASE__ <FS> block1 <FS> block2 <ESC> CD Cap Off <FS> block1 <FS> block2
    base_blk1 = "Scorecard" + _US + "C5" + _GS + "150000" + _GS + "$150,000"
    base_blk2 = "Cashflow" + _US + "L57:M57" + _GS + ("0" + _US + "0") + _GS + ("0" + _US + "0")
    s1_blk1 = "Scorecard" + _US + "C5" + _GS + "125000" + _GS + "$125,000"
    s1_blk2 = "Cashflow" + _US + "L57:M57" + _GS + ("0.001" + _US + "0") + _GS + ("0" + _US + "0")
    mock_raw = esc.join([
        "Model.xlsx",
        _FS.join(["__BASE__", base_blk1, base_blk2]),
        _FS.join(["CD Cap Off", s1_blk1, s1_blk2]),
    ])

    async def _fake_exec(script, args=None, **kwargs):
        captured["args"] = args
        return mock_raw

    bridge._execute_live_excel_write = _fake_exec  # type: ignore[method-assign]

    res = await bridge.test_live_excel_scenarios(
        scenarios=[
            {
                "name": "CD Cap Off",
                "overrides": [{"sheet_name": "Assumptions", "cell": "E228", "value": "No"}],
            }
        ],
        watch_ranges=["Scorecard!C5"],
        workbook_name="Model.xlsx",
        restore_original=True,
        include_base=True,
        assert_checks=[{"name": "CF Zero", "range": "Cashflow!L57:M57", "equals": 0, "tolerance": 0.01}],
    )
    assert res["status"] == "success"
    assert res["restored_original"] is True
    assert res["scenarios_tested"] == 1
    assert captured["args"][4] == "true"  # doRestore
    assert res["baseline"]["watch_results"][0]["values"] == [["150000"]]
    assert res["baseline"]["assertions"]["all_passed"] is True
    assert res["scenarios"][0]["name"] == "CD Cap Off"
    assert res["scenarios"][0]["watch_results"][0]["values"] == [["125000"]]
    assert res["scenarios"][0]["assertions"]["all_passed"] is True
    # Assert-only range (Cashflow!L57:M57) is NOT dumped in watch_results
    assert len(res["scenarios"][0]["watch_results"]) == 1


@pytest.mark.asyncio
async def test_fix3_save_workbook_recalc_after_save_and_afk_focus_guard(tmp_path: Path):
    """Fix 3: save_workbook(recalc_after_save=True) chains live recalc + assertions in 1 call and guards FocusCollisionError."""
    as_mock = AsyncMock()
    as_mock.find_open_excel_workbook_by_path.return_value = None
    as_mock.recalc_and_save_live_excel.return_value = {
        "status": "success",
        "workbook_name": "chained.xlsx",
        "file_path": str(tmp_path / "chained.xlsx"),
        "closed": False,
        "error_count": 0,
        "clipped_count": 0,
        "check_results": [{"sheet_name": "Sheet1", "range": "A2", "values": [[30]]}],
        "assertions": {"all_passed": True, "passed": 1, "failed": 0, "results": [{"name": "A2==30", "status": "PASS"}]},
    }
    excel = ExcelController(applescript=as_mock)
    created = await excel.create_workbook(title="Chained", sheet_names=["Sheet1"])
    wb_id = created["workbook_id"]
    await excel.write_cell(wb_id, "Sheet1", "A1", 10)
    await excel.write_cell(wb_id, "Sheet1", "A2", "=A1*3")

    out_path = tmp_path / "chained.xlsx"
    res = await excel.save_workbook(
        wb_id,
        str(out_path),
        close_after_save=True,
        recalc_after_save=True,
        keep_open=True,
        check_ranges=[{"sheet_name": "Sheet1", "range": "A2"}],
        assert_checks=[{"range": "Sheet1!A2", "equals": 30}],
    )
    assert res["status"] == "success"
    assert res["recalculated"] is True
    assert res["reloaded_in_excel"] is True
    assert res["closed_after_save"] is True
    assert res["assertions"]["all_passed"] is True
    as_mock.recalc_and_save_live_excel.assert_awaited_once()
    call_kw = as_mock.recalc_and_save_live_excel.call_args.kwargs
    assert call_kw["close_after"] is False

    # FocusCollisionError during recalc_after_save must keep disk save ok and emit awaiting_user_action=True
    as_mock2 = AsyncMock()
    as_mock2.find_open_excel_workbook_by_path.return_value = None
    as_mock2.recalc_and_save_live_excel.side_effect = FocusCollisionError(
        "Focus collision",
        app_name="Microsoft Excel",
        active_document="Other.xlsx",
        target_document="chained2.xlsx",
    )
    excel2 = ExcelController(applescript=as_mock2)
    c2 = await excel2.create_workbook(title="Chained2", sheet_names=["Sheet1"])
    res2 = await excel2.save_workbook(
        c2["workbook_id"], str(tmp_path / "chained2.xlsx"), recalc_after_save=True
    )
    assert res2["status"] == "success"
    assert res2["awaiting_user_action"] is True
    assert "HARD STOP" in res2["hint"]


@pytest.mark.asyncio
async def test_fix4_batch_format_schema_and_shorthand_normalization(tmp_path: Path):
    """Fix 4: Explicit batch_format_workbook sub-schema + top-level fonts/fills/borders/alignment, nested cell_is, and comment action."""
    import m365_mac_mcp_server as srv

    bf_schema = srv.mcp._tool_manager._tools["batch_format_workbook"].parameters
    op_props = bf_schema["properties"]["operations"]["items"]["properties"]
    assert "styles" in op_props and "fonts" in op_props and "fills" in op_props
    assert "conditional_formatting" in op_props and "comments" in op_props

    excel = ExcelController(applescript=None)
    created = await excel.create_workbook(title="Shorthand", sheet_names=["Model"])
    wb_id = created["workbook_id"]
    await excel.write_cell(wb_id, "Model", "A1", "Header")
    await excel.write_cell(wb_id, "Model", "B2", -5)

    res = await excel.batch_format_workbook(
        wb_id,
        [
            {
                "sheet_name": "Model",
                "fonts": {"A1": {"bold": True, "color": "#FFFFFF"}},
                "fills": {"A1": "#1F4E78"},
                "borders": {"A1": {"bottom": "medium"}},
                "alignment": {"A1": "center"},
                "conditional_formatting": [
                    {
                        "range": "B2:B5",
                        "cell_is": {
                            "operator": "lessThan",
                            "formula": 0,
                            "bg_color": "#FFC7CE",
                            "font_color": "#9C0006",
                        },
                    }
                ],
                "comments": [
                    {"cell": "A1", "action": "add", "text": "Title note"},
                    {"cell": "B2", "action": "add", "type": "threaded", "text": "Check sign"},
                ],
            }
        ],
    )
    assert res["status"] == "success"
    assert not res.get("warnings"), f"Unexpected warnings: {res.get('warnings')}"

    ws = excel.active_workbooks[wb_id]["workbook_object"]["Model"]
    assert ws["A1"].font.bold is True
    assert ws["A1"].fill.start_color.rgb.endswith("1F4E78")
    assert ws["A1"].border.bottom.style == "medium"
    assert ws["A1"].alignment.horizontal == "center"
    assert ws["A1"].comment is not None and "Title note" in ws["A1"].comment.text
    assert len(list(ws.conditional_formatting)) == 1


@pytest.mark.asyncio
async def test_fix5_read_range_fails_fast_on_unknown_kwargs():
    """Fix 5: read_range rejects unrecognized kwargs (e.g. start_cell/end_cell) via MCP call_tool instead of dumping full sheet."""
    import m365_mac_mcp_server as srv

    with pytest.raises(ValueError, match="unrecognized parameter.*start_cell"):
        await srv.mcp.call_tool(
            "read_range",
            {"sheet_name": "Assumptions", "start_cell": "A1", "end_cell": "D10"},
        )


@pytest.mark.asyncio
async def test_fix6_declarative_assert_checks_and_live_recalc_ledger():
    """Fix 6: assert_checks evaluates range tolerances, cross-sheet arithmetic lhs==rhs, errors, and returns compact ledger."""
    checks = [
        {"name": "CF Balance", "range": "Consolidated Projected Cashflow!L57:N57", "equals": 0, "tolerance": 0.01},
        {"name": "Dep Check", "range": "Depreciation!E20", "equals": 0, "tolerance": 0.01},
        {"name": "Cap Structure Tie", "lhs": "Capital Structure!B8+B9", "rhs": "B11+B12", "tolerance": 0.01},
        {"name": "DSCR Floor", "range": "Capital Structure!C10", "gte": 1.25},
        {"name": "Broken Tie", "lhs": "Cashflow!AX76", "rhs": "Cashflow!E69", "tolerance": 0.01},
    ]
    needed = collect_assert_ranges(checks)
    assert len(needed) == 9  # deduplicated ranges/cells

    fetched = [
        {"sheet_name": "Consolidated Projected Cashflow", "range": "L57:N57", "values": [[0.0, "", -0.004]]},
        {"sheet_name": "Depreciation", "range": "E20", "values": [[0]]},
        {"sheet_name": "Capital Structure", "range": "B8", "values": [[1000000]]},
        {"sheet_name": "Capital Structure", "range": "B9", "values": [[462900]]},
        {"sheet_name": "Capital Structure", "range": "B11", "values": [[900000]]},
        {"sheet_name": "Capital Structure", "range": "B12", "values": [[562900]]},
        {"sheet_name": "Capital Structure", "range": "C10", "values": [[1.71]]},
        {"sheet_name": "Cashflow", "range": "AX76", "values": [[500]]},
        {"sheet_name": "Cashflow", "range": "E69", "values": [[450]]},
    ]
    ledger = evaluate_assert_checks(checks, fetched)
    assert ledger["all_passed"] is False
    assert ledger["passed"] == 4
    assert ledger["failed"] == 1
    by_name = {r["name"]: r for r in ledger["results"]}
    assert by_name["CF Balance"]["status"] == "PASS"
    assert by_name["CF Balance"]["cells_checked"] == 2  # blank spacer skipped
    assert by_name["Cap Structure Tie"]["status"] == "PASS"
    assert by_name["Cap Structure Tie"]["deviation"] == 0.0
    assert by_name["DSCR Floor"]["status"] == "PASS"
    assert by_name["Broken Tie"]["status"] == "FAIL"
    assert by_name["Broken Tie"]["deviation"] == 50.0


@pytest.mark.asyncio
async def test_fix7_dirty_flag_recalc_only_vs_real_user_edits(tmp_path: Path):
    """Fix 7: Distinguishes harmless recalc-on-open dirty flag from real cell/formula edits across open_workbook & save_workbook."""
    wb_path = tmp_path / "dirty_check.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"] = 100
    ws["A2"] = "=A1*2"
    wb.save(wb_path)

    bridge = AppleScriptBridge(default_timeout=15.0)
    # 1. Live workbook matches disk formulas & literals 100% -> recalc-only (False)
    live_same = "Model" + _US + "1" + _US + "1" + _GS + ("100.0" + _RS + "=A1*2")
    bridge.execute_applescript = AsyncMock(return_value=live_same)
    is_real, reason = await bridge.has_real_live_excel_edits(str(wb_path), workbook_name="dirty_check.xlsx")
    assert is_real is False
    assert "recalc-only" in reason

    # 2. Live workbook has a real user edit (A1 changed 100 -> 125) -> real edit (True -> HARD STOP)
    live_edited = "Model" + _US + "1" + _US + "1" + _GS + ("125" + _RS + "=A1*2")
    bridge.execute_applescript = AsyncMock(return_value=live_edited)
    is_real2, reason2 = await bridge.has_real_live_excel_edits(str(wb_path), workbook_name="dirty_check.xlsx")
    assert is_real2 is True
    assert "Model" in reason2 and "A1" in reason2

    # 3. open_workbook(auto_close_live=True) proceeds when recalc-only, blocks when real edit
    as_mock = AsyncMock()
    as_mock.find_open_excel_workbook_by_path.return_value = {"name": "dirty_check.xlsx", "saved": False}
    as_mock.has_real_live_excel_edits.return_value = (False, "recalc-only")
    excel = ExcelController(applescript=as_mock)
    opened = await excel.open_workbook(str(wb_path), auto_close_live=True)
    assert opened["closed_live_excel"] is True
    as_mock.close_excel_workbook.assert_awaited_once()

    as_mock.has_real_live_excel_edits.return_value = (True, "cell edit detected at 'Model'!A1")
    with pytest.raises(RuntimeError, match="unsaved manual changes"):
        await excel.open_workbook(str(wb_path), auto_close_live=True)


@pytest.mark.asyncio
async def test_v350_audit_regressions_all_p0_p1_must_fix(tmp_path: Path):
    """Regression locks for every P0/P1/Must-fix audit item in v3.5.0."""
    from datetime import date
    from openpyxl.worksheet.formula import ArrayFormula
    import m365_mac_mcp_server as srv

    # 1. P0/P1: test_live_excel_scenarios AppleScript guards (calculation automatic inside tell, strict guard, error backfill, AFK error)
    bridge = AppleScriptBridge(default_timeout=30.0)
    captured_script = {}
    esc = "\x1b"
    err_blk = "Scorecard" + _US + "C5" + _GS + "" + _GS + "#DIV/0!"
    mock_err_raw = esc.join([
        "Model.xlsx",
        _FS.join(["__M365_BASE__", err_blk]),
        _FS.join(["Shock", err_blk]),
    ])

    async def _cap_exec(script, args=None, **kwargs):
        captured_script["script"] = script
        captured_script["kwargs"] = kwargs
        return mock_err_raw

    bridge._execute_live_excel_write = _cap_exec  # type: ignore[method-assign]
    res_sc = await bridge.test_live_excel_scenarios(
        scenarios=[{"name": "Shock", "overrides": [{"sheet_name": "Assumptions", "cell": "E1", "value": 0}]}],
        watch_ranges=["Scorecard!C5"],
        workbook_name="Model.xlsx",
        assert_checks=[{"name": "No Div0", "range": "Scorecard!C5", "equals": 0}],
    )
    sc_txt = captured_script["script"]
    assert sc_txt.index('tell application "Microsoft Excel"') < sc_txt.index("set prevCalc to calculation automatic")
    assert 'guardMode is not "off"' in sc_txt
    assert captured_script["kwargs"]["partial_write_possible"] is True
    assert res_sc["scenarios"][0]["assertions"]["all_passed"] is False
    assert res_sc["scenarios"][0]["assertions"]["results"][0]["first_failure"]["error"] == "#DIV/0!"

    # FORMULA_GUARD_BLOCKED emits awaiting_user_action=True + HARD STOP
    fg_err = srv._error_response("excel_live_test_scenarios", RuntimeError("FORMULA_GUARD_BLOCKED: Assumptions!E5"))
    assert fg_err["awaiting_user_action"] is True
    assert "HARD STOP" in fg_err["hint"]

    # 2. P0/P1/Must-fix: excel_assertions blank single cell, all-blank range, subtraction/paren/digit-sheet, strict >, null comparator
    expr_checks = [
        {"lhs": "A1 - Sheet2!B2", "rhs": 5, "sheet_name": "Sheet1"},
        {"lhs": "Capital Structure!B8 - B9 - Summary!C1", "rhs": 10},
        {"lhs": "(A1) - Summary!C1", "rhs": 7, "sheet_name": "Sheet1"},
        {"lhs": "2026_Plan!B5 + 1", "rhs": 101},
        {"lhs": "Sheet1!Z9", "rhs": 0},  # blank single cell -> 0.0
        {"lhs": 0.0, "rhs": 0.0, "operator": ">"},  # strict > must FAIL on equality
        {"name": "Blank Single GTE", "range": "Sheet1!Z9", "gte": 1.25},  # blank single cell must FAIL gte 1.25
        {"name": "All Blank Range", "range": "Sheet1!A10:C10", "equals": 0},  # all-blank range must FAIL
    ]
    fetched = [
        {"sheet_name": "Sheet1", "range": "A1", "values": [[10]]},
        {"sheet_name": "Sheet2", "range": "B2", "values": [[5]]},
        {"sheet_name": "Capital Structure", "range": "B8", "values": [[20]]},
        {"sheet_name": "Capital Structure", "range": "B9", "values": [[7]]},
        {"sheet_name": "Summary", "range": "C1", "values": [[3]]},
        {"sheet_name": "2026_Plan", "range": "B5", "values": [[100]]},
        {"sheet_name": "Sheet1", "range": "Z9", "values": []},
        {"sheet_name": "Sheet1", "range": "A10:C10", "values": []},
    ]
    ev = evaluate_assert_checks(expr_checks, fetched)
    res_list = ev["results"]
    assert res_list[0]["status"] == "PASS"
    assert res_list[1]["status"] == "PASS"
    assert res_list[2]["status"] == "PASS"
    assert res_list[3]["status"] == "PASS"
    assert res_list[4]["status"] == "PASS"
    assert res_list[5]["status"] == "FAIL" and res_list[5]["name"] == "0.0 > 0.0"
    assert res_list[6]["status"] == "FAIL"
    assert res_list[7]["status"] == "FAIL"
    with pytest.raises(ValueError, match="non-null comparator"):
        collect_assert_ranges([{"range": "Sheet1!A1", "equals": None}])

    # 3. P1: formatter shorthand regressions (flat string alignment, list fonts/fills/borders, fills bg_color, nested formula CF)
    excel = ExcelController(applescript=None)
    cr = await excel.create_workbook(title="FmtReg", sheet_names=["IS"])
    wb_id = cr["workbook_id"]
    await excel.write_cell(wb_id, "IS", "A1", "Title")
    await excel.write_cell(wb_id, "IS", "B2", 5)
    fmt_res = await excel.batch_format_workbook(
        wb_id,
        [
            {"sheet_name": "IS", "range": "A1", "alignment": "right"},
            {
                "sheet_name": "IS",
                "fonts": [{"range": "B2", "name": "Calibri", "size": 12, "bold": True}],
                "fills": {"B2": {"bg_color": "#D9E1F2"}},
                "borders": [{"range": "B2", "bottom": "double"}],
                "conditional_formatting": [
                    {"range": "B2:B4", "formula": {"formula": "=B2>0", "bg_color": "#E2EFDA"}}
                ],
                "comments": [{"cell": "A1", "action": "resolve"}],  # no threaded comment -> warn, do not create empty TC
            },
        ],
    )
    assert fmt_res["status"] == "success"
    ws_is = excel.active_workbooks[wb_id]["workbook_object"]["IS"]
    assert ws_is["A1"].alignment.horizontal == "right"
    assert ws_is["B2"].font.name == "Calibri" and ws_is["B2"].font.size == 12
    assert ws_is["B2"].fill.start_color.rgb.endswith("D9E1F2")
    assert ws_is["B2"].border.bottom.style == "double"
    cf_rules = list(ws_is.conditional_formatting)
    assert len(cf_rules) == 1 and cf_rules[0].rules[0].formula == ["B2>0"]
    assert ws_is["A1"].comment is None  # resolve on non-existent threaded comment did not fabricate one

    # 4. P1: has_real_live_excel_edits handles date serials, _xlfn. prefixes, and ArrayFormula
    dt_path = tmp_path / "dates_xlfn.xlsx"
    wb_dt = openpyxl.Workbook()
    ws_dt = wb_dt.active
    ws_dt.title = "Dates"
    ws_dt["A1"] = date(2026, 1, 15)
    ws_dt["A2"] = "=_xlfn.XLOOKUP(B1,C1:C5,D1:D5)"
    ws_dt["A3"] = ArrayFormula("A3", "=_xlfn._xlws.FILTER(C1:C5,D1:D5>0)")
    wb_dt.save(dt_path)

    from openpyxl.utils.datetime import to_excel
    serial_str = str(int(to_excel(date(2026, 1, 15), epoch=wb_dt.epoch)))
    live_dt = "Dates" + _US + "1" + _US + "1" + _GS + _RS.join([
        serial_str,
        "=XLOOKUP(B1,C1:C5,D1:D5)",
        "=FILTER(C1:C5,D1:D5>0)",
    ])
    bridge_dt = AppleScriptBridge(default_timeout=15.0)
    bridge_dt.execute_applescript = AsyncMock(return_value=live_dt)
    is_real_dt, _ = await bridge_dt.has_real_live_excel_edits(str(dt_path), workbook_name="dates_xlfn.xlsx")
    assert is_real_dt is False

    # 5. Must-fix: save_workbook validation (csv + recalc_after_save -> ValueError; focus_blocked keeps workbook open)
    with pytest.raises(ValueError, match="only supported for 'xlsx' and 'xlsm'"):
        await excel.save_workbook(wb_id, str(tmp_path / "x.csv"), format="csv", recalc_after_save=True)
    with pytest.raises(ValueError, match="require recalc_after_save=True"):
        await excel.save_workbook(wb_id, str(tmp_path / "x.xlsx"), check_ranges=[{"sheet_name": "IS", "range": "A1"}])
    as_focus = AsyncMock()
    as_focus.find_open_excel_workbook_by_path.return_value = None
    as_focus.recalc_and_save_live_excel.side_effect = FocusCollisionError(
        "Focus", app_name="Microsoft Excel", active_document="User.xlsx", target_document="x.xlsx"
    )
    excel_f = ExcelController(applescript=as_focus)
    cf_wb = await excel_f.create_workbook(title="FocusStay", sheet_names=["S1"])
    r_f = await excel_f.save_workbook(
        cf_wb["workbook_id"], str(tmp_path / "focus_stay.xlsx"), close_after_save=True, recalc_after_save=True
    )
    assert r_f["awaiting_user_action"] is True
    assert "closed_after_save" not in r_f
    assert cf_wb["workbook_id"] in excel_f.active_workbooks

