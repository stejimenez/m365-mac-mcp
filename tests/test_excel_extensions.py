"""Regression tests for lossless Excel 365 worksheet <extLst> preservation (x14 DVs, x14 CFs, sparklines)."""

import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import openpyxl
import pytest

from controllers.excel.extensions_ooxml import _splice_extensions_into_sheet_xml
from controllers.excel_controller import ExcelController
from utils.sheet_layout import collect_data_validation_cells

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
NS_XM = "http://schemas.microsoft.com/office/excel/2006/main"
NS_XR = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


def _inject_sheet_xml_before_close(xlsx_path: Path, sheet_title: str, xml_fragment: bytes) -> None:
    """Helper to inject raw OOXML fragments right before </worksheet> on a named sheet."""
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rid_map = {}
        for rel in rels_root.findall(f"{{{NS_PKG}}}Relationship"):
            tgt = rel.attrib["Target"].lstrip("/")
            if not tgt.startswith("xl/"):
                tgt = "xl/" + tgt
            rid_map[rel.attrib["Id"]] = tgt
        target_part = None
        for sh in wb_root.findall(f".//{{{NS_MAIN}}}sheet"):
            if sh.attrib["name"] == sheet_title:
                target_part = rid_map[sh.attrib[f"{{{NS_REL}}}id"]]
                break
        assert target_part is not None
        entries = {name: zin.read(name) for name in zin.namelist()}

    raw = entries[target_part]
    idx = raw.rfind(b"</worksheet>")
    assert idx != -1
    entries[target_part] = raw[:idx] + xml_fragment + raw[idx:]

    with zipfile.ZipFile(xlsx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)


def _read_sheet_root(xlsx_path: Path, sheet_title: str) -> ET.Element:
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rid_map = {}
        for rel in rels_root.findall(f"{{{NS_PKG}}}Relationship"):
            tgt = rel.attrib["Target"].lstrip("/")
            if not tgt.startswith("xl/"):
                tgt = "xl/" + tgt
            rid_map[rel.attrib["Id"]] = tgt
        for sh in wb_root.findall(f".//{{{NS_MAIN}}}sheet"):
            if sh.attrib["name"] == sheet_title:
                return ET.fromstring(zin.read(rid_map[sh.attrib[f"{{{NS_REL}}}id"]]))
    raise AssertionError(f"Sheet '{sheet_title}' not found in {xlsx_path}")


@pytest.mark.asyncio
async def test_x14_data_validations_roundtrip_preserved(tmp_path: Path):
    """x14:dataValidations (single-cell, multi-range, prompts, errors, showDropDown) survive open -> edit -> save."""
    src = tmp_path / "x14_dv_source.xlsx"
    wb = openpyxl.Workbook()
    ws_a = wb.active
    ws_a.title = "Assumptions"
    ws_a["E216"] = "Lump Sum"
    ws_i = wb.create_sheet("Income Statement")
    ws_i["K197"] = "Pure Prop"
    ws_l = wb.create_sheet("Lists")
    ws_l["B9"] = "Pure Prop"
    ws_l["B10"] = "Mixed"
    ws_l["B11"] = "Full"
    ws_l["B20"] = "Lump Sum"
    ws_l["B21"] = "Level Quarterly Amortization"
    wb.save(src)

    _inject_sheet_xml_before_close(
        src,
        "Assumptions",
        (
            b'<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}">'
            b'<x14:dataValidations xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
            b'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" '
            b'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
            b'disablePrompts="1" count="2">'
            b'<x14:dataValidation type="list" showInputMessage="1" showErrorMessage="1" '
            b'xr:uid="{7A8A89F3-6021-724C-A85B-2563B7127E97}">'
            b'<x14:formula1><xm:f>Lists!$B$20:$B$21</xm:f></x14:formula1>'
            b'<xm:sqref>E216</xm:sqref>'
            b'</x14:dataValidation>'
            b'<x14:dataValidation type="list" allowBlank="1" showDropDown="1" '
            b'xr:uid="{11111111-2222-3333-4444-555555555555}">'
            b'<x14:formula1><xm:f>Lists!$B$9:$B$11</xm:f></x14:formula1>'
            b'<xm:sqref>E220</xm:sqref>'
            b'</x14:dataValidation>'
            b'</x14:dataValidations></ext></extLst>'
        ),
    )
    _inject_sheet_xml_before_close(
        src,
        "Income Statement",
        (
            b'<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}">'
            b'<x14:dataValidations xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
            b'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" '
            b'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
            b'disablePrompts="1" count="1">'
            b'<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" '
            b'errorTitle="Not a valid option" error="Enter Pure Prop, Mixed or Full" '
            b'promptTitle="Allocation type " prompt="Line 1_x000a_Line 2 &amp; &quot;Mixed&quot;" '
            b'xr:uid="{DDB92AD9-8782-7E49-BE26-2BF24333F78D}">'
            b'<x14:formula1><xm:f>Lists!$B$9:$B$11</xm:f></x14:formula1>'
            b'<xm:sqref>K247 K197:K201</xm:sqref>'
            b'</x14:dataValidation>'
            b'</x14:dataValidations></ext></extLst>'
        ),
    )

    excel = ExcelController(applescript=None)
    opened = await excel.open_workbook(str(src))
    wb_id = opened["workbook_id"]

    # Inspect, list_data_validations, and sheet_layout all see x14 DVs
    listed_a = await excel.list_data_validations(wb_id, "Assumptions")
    assert listed_a["count"] == 2
    assert listed_a["validations"][0]["formula1"] == "Lists!$B$20:$B$21"
    assert listed_a["validations"][0]["ranges"] == "E216"
    assert listed_a["validations"][0]["extension"] is True

    insp = await excel.inspect_workbook(wb_id, sections=["sheet_meta"])
    meta_by_name = {s["sheet_name"]: s for s in insp["sheets"]}
    assert meta_by_name["Assumptions"]["data_validation_count"] == 2
    assert meta_by_name["Income Statement"]["data_validation_count"] == 1

    wb_obj = excel.active_workbooks[wb_id]["workbook_object"]
    dv_coords = collect_data_validation_cells(wb_obj["Income Statement"])
    assert (247, 11) in dv_coords and (197, 11) in dv_coords and (201, 11) in dv_coords

    # Mutate cell and save to new file
    await excel.write_cell(wb_id, "Assumptions", "A1", "Updated")
    out = tmp_path / "x14_dv_saved.xlsx"
    await excel.save_workbook(wb_id, str(out))

    # Verify XML structure, attributes, and element ordering
    root_a = _read_sheet_root(out, "Assumptions")
    assert list(root_a)[-1].tag == f"{{{NS_MAIN}}}extLst"
    dvs_a = root_a.find(f".//{{{NS_X14}}}dataValidations")
    assert dvs_a is not None
    assert dvs_a.attrib.get("disablePrompts") == "1"
    assert dvs_a.attrib.get("count") == "2"
    rules_a = dvs_a.findall(f"{{{NS_X14}}}dataValidation")
    assert len(rules_a) == 2
    assert "showDropDown" not in rules_a[0].attrib  # visible dropdown
    assert rules_a[1].attrib.get("showDropDown") == "1"  # hidden dropdown preserved
    assert rules_a[0].find(f"{{{NS_X14}}}formula1/{{{NS_XM}}}f").text == "Lists!$B$20:$B$21"
    assert rules_a[0].find(f"{{{NS_XM}}}sqref").text == "E216"

    root_i = _read_sheet_root(out, "Income Statement")
    assert list(root_i)[-1].tag == f"{{{NS_MAIN}}}extLst"
    dv_i = root_i.find(f".//{{{NS_X14}}}dataValidation")
    assert dv_i is not None
    assert dv_i.attrib.get("errorTitle") == "Not a valid option"
    assert dv_i.attrib.get("promptTitle") == "Allocation type "
    assert 'Line 2 & "Mixed"' in dv_i.attrib.get("prompt", "")
    assert dv_i.find(f"{{{NS_XM}}}sqref").text == "K247 K197:K201"


@pytest.mark.asyncio
async def test_x14_cf_and_sparklines_preserved_and_rel_bound_skipped(tmp_path: Path):
    """x14:conditionalFormattings and x14:sparklineGroups survive save; relationship-bound r:id exts are excluded."""
    src = tmp_path / "x14_cf_spark.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = 10
    ws2 = wb.create_sheet("RefSheet")
    ws2["A1"] = 5
    wb.save(src)

    _inject_sheet_xml_before_close(
        src,
        "Summary",
        (
            b'<extLst>'
            b'<ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}">'
            b'<x14:conditionalFormattings xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
            b'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
            b'<x14:conditionalFormatting>'
            b'<x14:cfRule type="expression" id="{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}">'
            b'<xm:f>A1&gt;RefSheet!$A$1</xm:f>'
            b'<x14:dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></x14:dxf>'
            b'</x14:cfRule>'
            b'<xm:sqref>A1:A10</xm:sqref>'
            b'</x14:conditionalFormatting>'
            b'</x14:conditionalFormattings></ext>'
            b'<ext uri="{05C60535-1F16-4FD2-B633-F4F36F0B64E0}">'
            b'<x14:sparklineGroups xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
            b'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
            b'<x14:sparklineGroup><x14:sparklines><x14:sparkline>'
            b'<xm:f>RefSheet!A1:A5</xm:f><xm:sqref>B1</xm:sqref>'
            b'</x14:sparkline></x14:sparklines></x14:sparklineGroup>'
            b'</x14:sparklineGroups></ext>'
            b'<ext uri="{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}">'
            b'<x14:slicerList xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
            b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            b'<x14:slicer r:id="rId99"/></x14:slicerList></ext>'
            b'</extLst>'
        ),
    )

    excel = ExcelController(applescript=None)
    opened = await excel.open_workbook(str(src))
    wb_id = opened["workbook_id"]
    await excel.write_cell(wb_id, "Summary", "C1", 99)
    out = tmp_path / "x14_cf_spark_saved.xlsx"
    await excel.save_workbook(wb_id, str(out))

    root = _read_sheet_root(out, "Summary")
    assert list(root)[-1].tag == f"{{{NS_MAIN}}}extLst"
    exts = root.findall(f"{{{NS_MAIN}}}extLst/{{{NS_MAIN}}}ext")
    uris = {e.attrib["uri"].upper() for e in exts}
    assert "{78C0D931-6437-407D-A8EE-F0AAD7539E65}" in uris
    assert "{05C60535-1F16-4FD2-B633-F4F36F0B64E0}" in uris
    assert "{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}" not in uris  # dangling r:id excluded
    cf_f = root.find(f".//{{{NS_X14}}}cfRule/{{{NS_XM}}}f")
    assert cf_f is not None and cf_f.text == "A1>RefSheet!$A$1"


@pytest.mark.asyncio
async def test_add_list_clear_cross_sheet_dv_and_inline_exclam(tmp_path: Path):
    """Cross-sheet add_data_validation writes native x14 XML; quoted '!' stays standard; clear handles partial & full."""
    excel = ExcelController(applescript=None)
    created = await excel.create_workbook(title="DVTest", sheet_names=["Assumptions", "My Lists"])
    wb_id = created["workbook_id"]

    # 1. Cross-sheet dropdown with space in sheet name & multi-range sqref
    res_x14 = await excel.add_data_validation(
        wb_id,
        "Assumptions",
        cell_range="K197:K201 K206:K222 K247",
        validation_type="list",
        formula1="My Lists!$B$9:$B$12",
        allow_blank=True,
        prompt_title="Allocation",
        prompt='Pick "Pure Prop" & review\nNext line',
        error_title="Invalid",
        error="Must match list",
    )
    assert res_x14["extension"] is True
    assert res_x14["formula1"] == "'My Lists'!$B$9:$B$12"
    assert res_x14["range"] == "K197:K201 K206:K222 K247"

    # 2. Inline literal list containing '!' stays standard (NOT x14)
    res_std = await excel.add_data_validation(
        wb_id,
        "Assumptions",
        cell_range="E255",
        validation_type="list",
        formula1=["Yes!", "No!"],
    )
    assert res_std["extension"] is False
    assert res_std["total_validations_on_sheet"] == 2

    out1 = tmp_path / "dv_both.xlsx"
    await excel.save_workbook(wb_id, str(out1))

    root1 = _read_sheet_root(out1, "Assumptions")
    std_dvs = root1.findall(f".//{{{NS_MAIN}}}dataValidations/{{{NS_MAIN}}}dataValidation")
    x14_dvs = root1.findall(f".//{{{NS_X14}}}dataValidations/{{{NS_X14}}}dataValidation")
    assert len(std_dvs) == 1
    assert len(x14_dvs) == 1
    assert x14_dvs[0].find(f"{{{NS_X14}}}formula1/{{{NS_XM}}}f").text == "'My Lists'!$B$9:$B$12"
    assert x14_dvs[0].find(f"{{{NS_XM}}}sqref").text == "K197:K201 K206:K222 K247"

    # 3. Partial clear removes K247 from multi-range x14 rule while preserving remaining ranges
    cl_part = await excel.clear_data_validations(wb_id, "Assumptions", cell_range="K247")
    assert cl_part["removed_count"] == 1
    assert cl_part["remaining_count"] == 2
    listed = await excel.list_data_validations(wb_id, "Assumptions")
    x14_entry = [r for r in listed["validations"] if r.get("extension")][0]
    assert x14_entry["ranges"] == "K197:K201 K206:K222"

    # 4. Full clear removes both standard and x14 rules and omits <x14:dataValidations> on save
    cl_all = await excel.clear_data_validations(wb_id, "Assumptions")
    assert cl_all["removed_count"] == 2
    assert cl_all["remaining_count"] == 0
    out2 = tmp_path / "dv_cleared.xlsx"
    await excel.save_workbook(wb_id, str(out2))
    root2 = _read_sheet_root(out2, "Assumptions")
    assert root2.find(f".//{{{NS_X14}}}dataValidations") is None


@pytest.mark.asyncio
async def test_rename_and_delete_worksheet_updates_x14_extensions(tmp_path: Path):
    """Renaming a referenced sheet updates x14 DV & CF formulas; renaming/deleting owner sheet updates map cleanly."""
    src = tmp_path / "rename_src.xlsx"
    wb = openpyxl.Workbook()
    ws_a = wb.active
    ws_a.title = "Assumptions"
    ws_a["E10"] = "A"
    ws_l = wb.create_sheet("Lists")
    ws_l["B1"] = "A"
    ws_l["B2"] = "B"
    wb.save(src)

    _inject_sheet_xml_before_close(
        src,
        "Assumptions",
        (
            b'<extLst>'
            b'<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}">'
            b'<x14:dataValidations xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
            b'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" '
            b'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" count="1">'
            b'<x14:dataValidation type="list" xr:uid="{12345678-1234-1234-1234-1234567890AB}">'
            b'<x14:formula1><xm:f>Lists!$B$1:$B$2</xm:f></x14:formula1>'
            b'<xm:sqref>E10</xm:sqref>'
            b'</x14:dataValidation></x14:dataValidations></ext>'
            b'<ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}">'
            b'<x14:conditionalFormattings xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
            b'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
            b'<x14:conditionalFormatting><x14:cfRule type="expression" id="{11111111-1111-1111-1111-111111111111}">'
            b'<xm:f>E10=Lists!$B$1</xm:f>'
            b'</x14:cfRule><xm:sqref>E10</xm:sqref></x14:conditionalFormatting>'
            b'</x14:conditionalFormattings></ext>'
            b'</extLst>'
        ),
    )

    excel = ExcelController(applescript=None)
    opened = await excel.open_workbook(str(src))
    wb_id = opened["workbook_id"]

    await excel.rename_worksheet(wb_id, "Lists", "Lookup Lists")
    await excel.rename_worksheet(wb_id, "Assumptions", "Model Inputs")

    out = tmp_path / "renamed.xlsx"
    await excel.save_workbook(wb_id, str(out))

    root = _read_sheet_root(out, "Model Inputs")
    dv_f = root.find(f".//{{{NS_X14}}}dataValidation/{{{NS_X14}}}formula1/{{{NS_XM}}}f")
    cf_f = root.find(f".//{{{NS_X14}}}cfRule/{{{NS_XM}}}f")
    assert dv_f is not None and dv_f.text == "'Lookup Lists'!$B$1:$B$2"
    assert cf_f is not None and cf_f.text == "E10='Lookup Lists'!$B$1"

    # Deleting the owner sheet cleanly drops its extension state
    await excel.delete_worksheet(wb_id, "Model Inputs")
    ext_map = excel.active_workbooks[wb_id]["workbook_object"]._m365_sheet_extensions
    assert "Model Inputs" not in ext_map


@pytest.mark.asyncio
async def test_coexistence_comments_scenarios_x14_and_template(tmp_path: Path):
    """Notes, Threaded Comments, Scenario Manager, and x14 extensions coexist cleanly and survive template creation."""
    excel = ExcelController(applescript=None)
    created = await excel.create_workbook(title="Coexist", sheet_names=["Model", "Lists"])
    wb_id = created["workbook_id"]
    await excel.write_cell(wb_id, "Model", "B2", 100)
    await excel.write_cell(wb_id, "Lists", "A1", "Opt1")
    await excel.write_cell(wb_id, "Lists", "A2", "Opt2")

    await excel.add_data_validation(
        wb_id, "Model", cell_range="B3", validation_type="list", formula1="Lists!$A$1:$A$2"
    )
    await excel.batch_format_workbook(
        wb_id,
        [
            {
                "sheet_name": "Model",
                "comments": [
                    {"cell": "B2", "text": "Legacy note", "type": "note"},
                    {"cell": "B3", "text": "Threaded review", "type": "threaded", "author": "Reviewer"},
                ],
                "scenarios": [{"name": "Base", "cells": {"B2": 100}}, {"name": "Upside", "cells": {"B2": 150}}],
            }
        ],
    )
    tpl = tmp_path / "coexist_tpl.xlsx"
    await excel.save_workbook(wb_id, str(tpl))

    # Create a new workbook from the template and save it again
    from_tpl = await excel.create_workbook(title="FromTpl", template_path=str(tpl))
    wb2_id = from_tpl["workbook_id"]
    out = tmp_path / "from_tpl_saved.xlsx"
    await excel.save_workbook(wb2_id, str(out))

    root = _read_sheet_root(out, "Model")
    children_tags = [c.tag for c in list(root)]
    assert f"{{{NS_MAIN}}}scenarios" in children_tags
    assert children_tags[-1] == f"{{{NS_MAIN}}}extLst"
    dv_f = root.find(f".//{{{NS_X14}}}dataValidation/{{{NS_X14}}}formula1/{{{NS_XM}}}f")
    assert dv_f is not None and dv_f.text == "Lists!$A$1:$A$2"
    with zipfile.ZipFile(out, "r") as zf:
        assert any("threadedComment" in n for n in zf.namelist())


@pytest.mark.asyncio
async def test_audit_regressions_nested_extlst_switching_quoting_clear_and_flags(tmp_path: Path):
    """Regression locks for nested <extLst>, std<->x14 switching, comma-string '!', bare non-list cross-sheet, $ clear, and disabled popup flags."""
    # 1. Nested <extLst> inside <conditionalFormatting> must NOT be corrupted by worksheet-level splicing
    sheet_xml = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData/>'
        b'<conditionalFormatting sqref="A1"><cfRule type="cellIs" priority="1" operator="equal">'
        b'<formula>0</formula><extLst><ext uri="{INNER-URI}"><inner/></ext></extLst>'
        b'</cfRule></conditionalFormatting>'
        b'</worksheet>'
    )
    spliced = _splice_extensions_into_sheet_xml(
        sheet_xml,
        [("{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}", b'<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><dv/></ext>')],
    )
    root_s = ET.fromstring(spliced)
    assert list(root_s)[-1].tag == f"{{{NS_MAIN}}}extLst"
    assert root_s.find(f"{{{NS_MAIN}}}conditionalFormatting/{{{NS_MAIN}}}cfRule/{{{NS_MAIN}}}extLst") is not None

    # 2. Existing trailing worksheet <extLst> containing a nested <extLst> merges cleanly without truncation
    sheet_xml_nested = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData/>'
        b'<extLst><ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}"><cf><extLst><ext uri="{SUB}"/></extLst></cf></ext></extLst>'
        b'</worksheet>'
    )
    spliced2 = _splice_extensions_into_sheet_xml(
        sheet_xml_nested,
        [("{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}", b'<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><dv/></ext>')],
    )
    root_s2 = ET.fromstring(spliced2)
    top_exts = root_s2.findall(f"{{{NS_MAIN}}}extLst/{{{NS_MAIN}}}ext")
    assert {e.attrib["uri"] for e in top_exts} == {
        "{78C0D931-6437-407D-A8EE-F0AAD7539E65}",
        "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}",
    }

    # 3. Switching std <-> x14 on same cell prunes old store; comma-string "Yes!,No!" stays standard; bare non-list cross-sheet normalizes
    excel = ExcelController(applescript=None)
    created = await excel.create_workbook(title="Switch", sheet_names=["Main", "My Lists"])
    wb_id = created["workbook_id"]

    r1 = await excel.add_data_validation(wb_id, "Main", cell_range="E10", validation_type="list", formula1="Yes!,No!")
    assert r1["extension"] is False
    assert r1["formula1"] == '"Yes!,No!"'

    # Switch E10 from standard DV to x14 cross-sheet DV (must prune standard DV)
    r2 = await excel.add_data_validation(wb_id, "Main", cell_range="E10", validation_type="list", formula1="My Lists!$A$1:$A$3", error_style="warning")
    assert r2["extension"] is True
    assert r2["total_validations_on_sheet"] == 1

    # Switch E10 back to standard DV (must prune x14 DV)
    r3 = await excel.add_data_validation(wb_id, "Main", cell_range="E10", validation_type="list", formula1=["A", "B"])
    assert r3["extension"] is False
    assert r3["total_validations_on_sheet"] == 1

    # Bare non-list cross-sheet formula1 quotes sheet name with space cleanly
    r4 = await excel.add_data_validation(wb_id, "Main", cell_range="F5", validation_type="whole", operator="greaterThan", formula1="My Lists!A1")
    assert r4["extension"] is True
    assert r4["formula1"] == "'My Lists'!A1"

    # clear_data_validations handles $ / lowercase on existing sqref
    ws_main = excel.active_workbooks[wb_id]["workbook_object"]["Main"]
    excel.active_workbooks[wb_id]["workbook_object"]._m365_sheet_extensions["Main"]["x14_dvs"][0]["sqref"] = "$f$5"
    cl = await excel.clear_data_validations(wb_id, "Main", cell_range="F5")
    assert cl["removed_count"] == 1
    assert cl["remaining_count"] == 1
    assert len(ws_main.data_validations.dataValidation) == 1

    # 4. Disabled showInputMessage / showErrorMessage with existing text stays disabled on round-trip
    src = tmp_path / "disabled_msgs.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1"
    wb.create_sheet("Lists")
    wb.save(src)
    _inject_sheet_xml_before_close(
        src,
        "Sheet1",
        (
            b'<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}">'
            b'<x14:dataValidations xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
            b'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" '
            b'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" count="1">'
            b'<x14:dataValidation type="list" promptTitle="HiddenPrompt" prompt="Should stay hidden" '
            b'errorTitle="HiddenErr" error="Stay hidden" xr:uid="{11111111-1111-1111-1111-111111111111}">'
            b'<x14:formula1><xm:f>Lists!$A$1:$A$2</xm:f></x14:formula1><xm:sqref>B2</xm:sqref>'
            b'</x14:dataValidation></x14:dataValidations></ext></extLst>'
        ),
    )
    op = await excel.open_workbook(str(src))
    out = tmp_path / "disabled_msgs_out.xlsx"
    await excel.save_workbook(op["workbook_id"], str(out))
    root_d = _read_sheet_root(out, "Sheet1")
    dv_d = root_d.find(f".//{{{NS_X14}}}dataValidation")
    assert dv_d is not None
    assert "showInputMessage" not in dv_d.attrib
    assert "showErrorMessage" not in dv_d.attrib

