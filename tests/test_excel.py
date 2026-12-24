#!/usr/bin/env python3
"""
Excel controller roundtrip test using isolated pytest tmp_path (never writes to ~/Desktop).
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent / "src"))

from controllers.excel_controller import ExcelController


@pytest.mark.asyncio
async def test_excel_operations(tmp_path):
    """Verify workbook creation, sheet addition, writes, formulas, charts, and isolated save/close."""
    excel = ExcelController()
    workbook = await excel.create_workbook(title="Test Workbook")
    workbook_id = workbook["workbook_id"]
    try:
        worksheet = await excel.add_worksheet(workbook_id=workbook_id, sheet_name="Sales Data")
        assert worksheet["sheet_name"] == "Sales Data"

        await excel.write_cell(
            workbook_id=workbook_id,
            sheet_name="Sheet1",
            cell="A1",
            value="Product",
            formatting={"bold": True, "font_size": 14},
        )
        await excel.write_range(
            workbook_id=workbook_id,
            sheet_name="Sales Data",
            start_cell="A1",
            data=[
                ["Product", "Q1", "Q2", "Q3", "Q4"],
                ["Laptops", 100, 150, 200, 180],
                ["Tablets", 80, 90, 110, 120],
                ["Phones", 200, 250, 300, 350],
            ],
            formatting={"bold": True},
        )
        fml = await excel.add_formula(
            workbook_id=workbook_id,
            sheet_name="Sales Data",
            cell="F2",
            formula="=SUM(B2:E2)",
        )
        assert fml["formula"] == "=SUM(B2:E2)"

        chart = await excel.create_chart(
            workbook_id=workbook_id,
            sheet_name="Sales Data",
            chart_type="bar",
            data_range="A1:E4",
            chart_title="Quarterly Sales",
            position="G2",
        )
        assert chart["status"] == "success"

        sheets = await excel.list_worksheets(workbook_id)
        assert sheets == ["Sheet1", "Sales Data"]

        save_path = tmp_path / "test_excel_output.xlsx"
        result = await excel.save_workbook(workbook_id=workbook_id, file_path=str(save_path))
        assert result["status"] == "success"
        assert save_path.exists()
    finally:
        await excel.close_workbook(workbook_id)


@pytest.mark.asyncio
async def test_key_value_and_dropdown_rows_never_misclassified_as_navy_header():
    """Verify Row 2 dropdown/text input rows (e.g. 'Active Scenario | Base' or 'Accounting Basis | US GAAP')
    are styled as Wall Street input cells (#0000FF) rather than a 2nd stacked navy header (#1F4E79)."""
    excel = ExcelController()
    wb = await excel.create_workbook(
        title="HeaderGuard",
        sheet_names=["Summary", "Assumptions", "MultiPeriod"],
        include_title_header=False,
    )
    wid = wb["workbook_id"]
    try:
        await excel.batch_write_ranges(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Summary",
                    "range": "A1:B3",
                    "data": [
                        ["Summary Metric", "Value ($)"],
                        ["Active Scenario", "Base"],
                        ["Quarterly Sales Grand Total", "='MultiPeriod'!C4"],
                    ],
                },
                {
                    "sheet_name": "Assumptions",
                    "range": "A1:C4",
                    "data": [
                        ["Parameter", "Value", "Notes"],
                        ["Accounting Basis", "US GAAP", "ASC 360"],
                        ["Corporate Tax Rate", 0.25, "Statutory"],
                        ["WACC", 0.105, "CAPM"],
                    ],
                },
                {
                    "sheet_name": "MultiPeriod",
                    "range": "A1:C4",
                    "data": [
                        [None, "Historical", "Projected"],
                        ["Line Item", "FY25A", "FY26E"],
                        ["Revenue", 100, 120],
                        ["Total", "=B3", "=C3"],
                    ],
                },
            ],
        )
        await excel.add_data_validation(
            workbook_id=wid,
            sheet_name="Summary",
            cell_range="B2",
            validation_type="list",
            formula1=["Base", "Upside", "Downside"],
        )
        fmt_res = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "auto_color_financial_model": True,
                    "auto_fit_columns": True,
                    "freeze_panes": "auto",
                }
            ],
        )
        by_sheet = {s["sheet_name"]: s for s in fmt_res["sheets"]}
        assert by_sheet["Summary"]["freeze_panes"] == "B2"
        assert by_sheet["Assumptions"]["freeze_panes"] == "B2"
        assert by_sheet["MultiPeriod"]["freeze_panes"] == "B3"

        wb_obj = excel.active_workbooks[wid]["workbook_object"]
        sum_ws = wb_obj["Summary"]
        assert sum_ws["A1"].fill.start_color.rgb.endswith("1F4E79")
        assert not (sum_ws["A2"].fill.start_color.rgb or "").endswith("1F4E79")
        assert sum_ws["B2"].font.color.rgb.endswith("0000FF")
        assert sum_ws["B2"].fill.start_color.rgb.endswith("EEF4FF")
        assert sum_ws["B3"].font.color.rgb.endswith("008000")

        assump_ws = wb_obj["Assumptions"]
        assert assump_ws["A1"].fill.start_color.rgb.endswith("1F4E79")
        assert not (assump_ws["A2"].fill.start_color.rgb or "").endswith("1F4E79")
        assert assump_ws["B2"].font.color.rgb.endswith("0000FF")
    finally:
        await excel.close_workbook(wid)


@pytest.mark.asyncio
async def test_parenthetical_pct_labels_and_fragile_column_linter(tmp_path):
    """Regression lock: '(WACC)' and '(% of Revenue)' format as 0.0% (never $0), '(Gordon Growth)' stays currency, and COLUMN()-offset triggers a non-blocking warning."""
    excel = ExcelController()
    create_res = await excel.create_workbook(
        title="Mexico CapEx Regression",
        sheet_names=["Executive Summary", "Assumptions", "Project Cash Flows"],
        header_metadata={
            "entity": "Mexico Manufacturing Line Expansion",
            "period": "Y0-Y6",
            "currency": "USD",
            "magnitude": "auto",
        },
    )
    wid = create_res["workbook_id"]
    try:
        await excel.batch_write_ranges(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Assumptions",
                    "range": "A6:B15",
                    "data": [
                        ["Parameter", "Value"],
                        ["Project Useful Life (Years)", 6],
                        ["Initial Capital Expenditure (Year 0)", 25000000],
                        ["Year 1 Revenue", 10000000],
                        ["Annual Revenue Growth Rate", 0.12],
                        ["EBITDA Margin", 0.38],
                        ["Corporate Tax Rate", 0.25],
                        ["Weighted Average Cost of Capital (WACC)", 0.105],
                        ["Net Working Capital (% of Revenue)", 0.08],
                        ["Enterprise Value (Gordon Growth)", 42000000],
                    ],
                },
                {
                    "sheet_name": "Executive Summary",
                    "range": "A6:B9",
                    "data": [
                        ["Metric", "Value"],
                        ["Net Present Value (NPV)", -3225000],
                        ["Equity Value (Exit Multiple)", 35000000],
                        ["Investment Decision", '=IF(B7>0,"Go","No-Go")'],
                    ],
                },
                {
                    "sheet_name": "Project Cash Flows",
                    "range": "A6:D8",
                    "data": [
                        ["Line Item", 0, 1, 2],
                        ["Depreciation", 0, "=IF(C$6<=Assumptions!$B$7,Assumptions!$B$8/Assumptions!$B$7,0)", "=IF(D$6<=Assumptions!$B$7,Assumptions!$B$8/Assumptions!$B$7,0)"],
                        ["Legacy Fragile Factor", 1, "=1/(1+Assumptions!$B$13)^(COLUMN()-2)", "=1/(1+Assumptions!$B$13)^(COLUMN()-2)"],
                    ],
                },
            ],
        )
        await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[{"auto_color_financial_model": True, "auto_fit_columns": True, "freeze_panes": "auto"}],
        )
        wb_obj = excel.active_workbooks[wid]["workbook_object"]
        assump_ws = wb_obj["Assumptions"]
        exec_ws = wb_obj["Executive Summary"]

        assert assump_ws["B13"].number_format == "0.0%"
        assert assump_ws["B14"].number_format == "0.0%"
        assert "$" in assump_ws["B15"].number_format and "%" not in assump_ws["B15"].number_format
        assert "$" in exec_ws["B8"].number_format and "x" not in exec_ws["B8"].number_format
        assert exec_ws["B9"].number_format == "General"

        out_file = tmp_path / "CapEx_Regression.xlsx"
        save_res = await excel.save_workbook(workbook_id=wid, file_path=str(out_file))
        assert save_res["status"] == "success"
        assert any("COLUMN()-offset" in w for w in save_res.get("sanity_warnings", []))

        audit_res = await excel.audit_workbook_formulas(workbook_id=wid)
        assert audit_res["status"] == "success"
        assert audit_res["clean"] is True
        assert any("COLUMN()-offset" in w for w in audit_res.get("warnings", []))
    finally:
        await excel.close_workbook(wid)


@pytest.mark.asyncio
async def test_ooxml_table_header_trailing_space_and_column_sync(tmp_path):
    """Preserve valid table headers with trailing spaces and keep tableColumn names synced on repair."""
    import xml.etree.ElementTree as ET
    import zipfile
    from openpyxl import Workbook
    from openpyxl.worksheet.table import Table, TableColumn

    src = tmp_path / "table_headers_src.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Metrics"
    ws["A1"] = "Cohort"
    ws["B1"] = "Minimum HHI "  # Intentional trailing space in original workbook
    ws["C1"] = None  # Blank header requiring repair
    ws["D1"] = "Cohort"  # Duplicate header requiring repair
    ws.append(["Tier 1", 1200, 50, 99])

    tbl = Table(displayName="MetricsTable", ref="A1:D2")
    tbl.tableColumns = [
        TableColumn(id=1, name="Cohort"),
        TableColumn(id=2, name="Minimum HHI "),
        TableColumn(id=3, name="OldBlank"),
        TableColumn(id=4, name="Cohort"),
    ]
    ws.add_table(tbl)
    wb.save(str(src))

    excel = ExcelController(applescript=None)
    opened = await excel.open_workbook(str(src))
    wid = opened["workbook_id"]
    out = tmp_path / "table_headers_out.xlsx"
    try:
        save_res = await excel.save_workbook(workbook_id=wid, file_path=str(out))
        assert save_res["status"] == "success"
    finally:
        await excel.close_workbook(wid)

    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(out, "r") as zf:
        assert zf.testzip() is None
        t_root = ET.fromstring(zf.read("xl/tables/table1.xml"))
        col_names = [c.attrib["name"] for c in t_root.findall(".//m:tableColumn", ns)]
        s_root = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        row1_vals = []
        for coord in ("A1", "B1", "C1", "D1"):
            c_el = s_root.find(f".//m:c[@r='{coord}']", ns)
            t_el = c_el.find(".//m:is/m:t", ns) if c_el is not None else None
            row1_vals.append(t_el.text if t_el is not None else None)

    assert row1_vals == ["Cohort", "Minimum HHI ", "Column3", "Cohort_2"]
    assert col_names == row1_vals


@pytest.mark.asyncio
async def test_ooxml_external_link_rid_alignment_on_roundtrip(tmp_path):
    """Align externalBook r:id with externalLink.xml.rels when source workbook lists rId3 before rId1."""
    import xml.etree.ElementTree as ET
    import zipfile
    from openpyxl import Workbook

    base = tmp_path / "extlink_base.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Value"
    ws["B1"] = 42
    wb.save(str(base))

    # Inject a macOS-Excel-style externalLink1 part whose .rels lists rId3 first while externalBook uses rId1
    src = tmp_path / "extlink_src.xlsx"
    ext_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">'
        '<sheetNames><sheetName val="Sheet1"/></sheetNames>'
        "</externalBook></externalLink>"
    ).encode("utf-8")
    ext_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
        'Target="../RefModel.xlsx" TargetMode="External"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
        'Target="/Users/example/RefModel.xlsx" TargetMode="External"/>'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
        'Target="/Users/example/RefModel.xlsx" TargetMode="External"/>'
        "</Relationships>"
    ).encode("utf-8")

    with zipfile.ZipFile(base, "r") as zin, zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(
                    b"</Types>",
                    b'<Override PartName="/xl/externalLinks/externalLink1.xml" '
                    b'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>',
                )
            elif item.filename == "xl/_rels/workbook.xml.rels":
                data = data.replace(
                    b"</Relationships>",
                    b'<Relationship Id="rId99" '
                    b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" '
                    b'Target="externalLinks/externalLink1.xml"/></Relationships>',
                )
            elif item.filename == "xl/workbook.xml":
                data = data.replace(
                    b"</sheets>",
                    b'</sheets><externalReferences><externalReference '
                    b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                    b'r:id="rId99"/></externalReferences>',
                )
            zout.writestr(item.filename, data)
        zout.writestr("xl/externalLinks/externalLink1.xml", ext_xml)
        zout.writestr("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels)

    excel = ExcelController(applescript=None)
    opened = await excel.open_workbook(str(src))
    wid = opened["workbook_id"]
    out = tmp_path / "extlink_out.xlsx"
    try:
        save_res = await excel.save_workbook(workbook_id=wid, file_path=str(out))
        assert save_res["status"] == "success"
    finally:
        await excel.close_workbook(wid)

    with zipfile.ZipFile(out, "r") as zf:
        assert zf.testzip() is None
        el_root = ET.fromstring(zf.read("xl/externalLinks/externalLink1.xml"))
        eb = el_root.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}externalBook")
        assert eb is not None
        eb_rid = eb.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
        rels_root = ET.fromstring(zf.read("xl/externalLinks/_rels/externalLink1.xml.rels"))
        rel_ids = [r.attrib["Id"] for r in rels_root]
        assert eb_rid in rel_ids


@pytest.mark.asyncio
async def test_ooxml_vml_comment_namespace_normalization(tmp_path):
    """Normalize openpyxl ns0/ns1/ns2 VML comment drawing prefixes to standard v/o/x prefixes."""
    import zipfile
    from openpyxl import Workbook
    from openpyxl.comments import Comment

    src = tmp_path / "comment_src.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Notes"
    ws["B2"] = 100
    ws["B2"].comment = Comment("Check unit basis", "Analyst")
    wb.save(str(src))

    excel = ExcelController(applescript=None)
    opened = await excel.open_workbook(str(src))
    wid = opened["workbook_id"]
    out = tmp_path / "comment_out.xlsx"
    try:
        save_res = await excel.save_workbook(workbook_id=wid, file_path=str(out))
        assert save_res["status"] == "success"
    finally:
        await excel.close_workbook(wid)

    with zipfile.ZipFile(out, "r") as zf:
        assert zf.testzip() is None
        vml_files = [n for n in zf.namelist() if n.lower().endswith(".vml")]
        assert len(vml_files) == 1
        vml_text = zf.read(vml_files[0]).decode("utf-8")
        assert "ns0:" not in vml_text
        assert "ns1:" not in vml_text
        assert "ns2:" not in vml_text
        assert 'xmlns:v="urn:schemas-microsoft-com:vml"' in vml_text
        assert 'xmlns:o="urn:schemas-microsoft-com:office:office"' in vml_text
        assert 'xmlns:x="urn:schemas-microsoft-com:office:excel"' in vml_text
        assert "<v:shape" in vml_text
        assert "<o:shapelayout" in vml_text
        assert "<x:ClientData" in vml_text


@pytest.mark.asyncio
async def test_batch_format_outline_groups_hidden_merges_image_cloning_and_trailing_space(tmp_path):
    """Verify outline groups, hidden rows/cols, overlap-safe merges, image cloning, inspect_workbook image metadata, and trailing-space tab names."""
    import base64
    import io
    import zipfile
    from openpyxl import Workbook, load_workbook
    from openpyxl.drawing.image import Image as OpenpyxlImage

    # Valid 1x1 transparent PNG
    png_bytes = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
    )

    src = tmp_path / "layout_src.xlsx"
    wb = Workbook()
    ws_is = wb.active
    ws_is.title = "Income Statement"
    ws_is["A1"] = "Entity"
    ws_is["A2"] = "Title"
    img = OpenpyxlImage(io.BytesIO(png_bytes))
    img.width = 180
    img.height = 40
    ws_is.add_image(img, "B1")

    ws_new = wb.create_sheet("Depreciation")
    ws_new["A1"] = "Entity"
    ws_new["A2"] = "Title"
    ws_new["A8"] = "Year Index Helper"
    ws_new.merge_cells("A1:E1")  # Prior overlapping merge to test overlap-safe re-merge

    ws_space = wb.create_sheet("Unit Forecast (S-Curve) ")
    ws_space["A1"] = "Trailing Space Tab"
    wb.save(str(src))

    excel = ExcelController(applescript=None)
    opened = await excel.open_workbook(str(src))
    wid = opened["workbook_id"]
    out = tmp_path / "layout_out.xlsx"
    try:
        # 1. inspect_workbook surfaces image metadata on Income Statement
        insp = await excel.inspect_workbook(workbook_id=wid, sheet_names=["Income Statement"])
        assert insp["status"] == "success"
        is_meta = insp["sheets"][0]
        assert len(is_meta["images"]) == 1
        assert is_meta["images"][0]["index"] == 0
        assert is_meta["images"][0]["from_cell"] == "B1"

        # 2. Batch format: merges, hidden rows/cols, outline groups, image cloning, and trailing-space tab
        fmt_res = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Depreciation",
                    "column_widths": {"L:O": 14},
                    "merge_cells": ["A1:P1", "A2:P2"],
                    "hidden_rows": [8],
                    "hidden_columns": ["H"],
                    "row_groups": [{"start": 20, "end": 25, "outline_level": 1, "hidden": True}],
                    "column_groups": [{"start": "L", "end": "O", "outline_level": 1, "hidden": False}],
                    "outline_summary_below": False,
                    "outline_summary_right": True,
                    "clone_images_from": {"source_sheet": "Income Statement", "image_indices": [0]},
                    "show_gridlines": False,
                },
                {
                    "sheet_name": "Unit Forecast (S-Curve) ",
                    "clone_images_from": {"source_sheet": "Income Statement", "image_indices": [0]},
                    "show_gridlines": False,
                },
            ],
        )
        assert fmt_res["status"] == "success"
        assert fmt_res["sheets_formatted"] == 2
        dep_sum = fmt_res["sheets"][0]
        assert dep_sum["merged_ranges_applied"] == 2
        assert dep_sum["rows_visibility_updated"] == 1
        assert dep_sum["columns_visibility_updated"] == 1
        assert dep_sum["outline_groups_applied"] == 2
        assert dep_sum["images_cloned"] == 1
        assert fmt_res["sheets"][1]["sheet_name"] == "Unit Forecast (S-Curve) "
        assert fmt_res["sheets"][1]["images_cloned"] == 1

        save_res = await excel.save_workbook(workbook_id=wid, file_path=str(out))
        assert save_res["status"] == "success"
    finally:
        await excel.close_workbook(wid)

    # 3. Verify round-tripped OOXML integrity & persisted features
    with zipfile.ZipFile(out, "r") as zf:
        assert zf.testzip() is None
        media = [n for n in zf.namelist() if n.startswith("xl/media/")]
        assert len(media) >= 2  # Independent image files for Income Statement + Depreciation

    wb_check = load_workbook(str(out))
    ws_d = wb_check["Depreciation"]
    merged_strs = {str(r) for r in ws_d.merged_cells.ranges}
    assert "A1:P1" in merged_strs and "A2:P2" in merged_strs
    assert "A1:E1" not in merged_strs  # Overlapping prior merge cleanly replaced
    assert ws_d.row_dimensions[8].hidden is True
    assert ws_d.column_dimensions["H"].hidden is True
    assert ws_d.row_dimensions[20].outlineLevel == 1 and ws_d.row_dimensions[20].hidden is True
    assert ws_d.row_dimensions[25].outlineLevel == 1 and ws_d.row_dimensions[25].hidden is True
    assert ws_d.column_dimensions["L"].outlineLevel == 1 and ws_d.column_dimensions["L"].width == 14
    assert ws_d.column_dimensions["O"].outlineLevel == 1 and ws_d.column_dimensions["O"].width == 14
    assert ws_d.sheet_properties.outlinePr.summaryBelow is False
    assert ws_d.sheet_properties.outlinePr.summaryRight is True
    assert ws_d.views.sheetView[0].showGridLines is False
    assert len(ws_d._images) == 1
    assert ws_d._images[0].anchor.pos.x > 0 and ws_d._images[0].anchor.ext.cx > 0
    assert len(wb_check["Unit Forecast (S-Curve) "]._images) == 1
    assert wb_check["Unit Forecast (S-Curve) "].views.sheetView[0].showGridLines is False


@pytest.mark.asyncio
async def test_complete_excel_formatting_suite_and_native_style_discovery(tmp_path):
    """Verify shrink_to_fit, box_border, clear_formatting, middle->center alias, tab_color, auto_filter, zoom, page_setup, conditional_formatting, copy_style_from, and inspect_workbook(include_styles=True)."""
    import zipfile
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    src = tmp_path / "style_suite_src.xlsx"
    wb = Workbook()
    ws_src = wb.active
    ws_src.title = "Native_IS"
    ws_src["A1"] = "Entity Name"
    ws_src["A1"].font = Font(name="Calibri", size=14, bold=True, color="112233")
    ws_src["A1"].fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    ws_src["A1"].border = Border(bottom=Side(style="medium", color="000000"))
    ws_src["A1"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws_src["B2"] = 12500.5
    ws_src["B2"].number_format = "$#,##0.00"
    ws_src.column_dimensions["A"].width = 28.0
    ws_src.row_dimensions[1].height = 24.0
    ws_src.sheet_properties.tabColor = "2E7D32"
    ws_src.views.sheetView[0].showGridLines = False

    ws_tgt = wb.create_sheet("New_Tab")
    ws_tgt["A1"] = "Entity Name"
    ws_tgt["B2"] = -450.0
    ws_tgt["C2"] = "FAIL"
    ws_tgt["D5"] = "Old Bold Red"
    ws_tgt["D5"].font = Font(bold=True, color="FF0000")
    ws_tgt["D5"].fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    wb.save(str(src))

    excel = ExcelController(applescript=None)
    opened = await excel.open_workbook(str(src))
    wid = opened["workbook_id"]
    out = tmp_path / "style_suite_out.xlsx"
    try:
        # 1. Native Style Discovery via inspect_workbook(include_styles=True)
        insp = await excel.inspect_workbook(workbook_id=wid, sheet_names=["Native_IS"], include_styles=True)
        assert insp["status"] == "success"
        sp = insp["sheets"][0]["style_profile"]
        assert sp["show_gridlines"] is False
        assert sp["tab_color"] == "#2E7D32"
        assert sp["column_widths"]["A"] == 28.0
        assert sp["row_heights"]["1"] == 24.0
        a1_sample = next(s for s in sp["sampled_cells"] if s["cell"] == "A1")
        assert a1_sample["font"]["name"] == "Calibri"
        assert a1_sample["font"]["bold"] is True
        assert a1_sample["font"]["color"] == "#112233"
        assert a1_sample["fill"] == "#C6EFCE"
        assert a1_sample["alignment"]["wrap_text"] is True
        assert "bottom" in a1_sample["border"]

        # 2. Apply full formatting suite on New_Tab
        fmt = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "New_Tab",
                    "copy_style_from": {
                        "source_sheet": "Native_IS",
                        "source_range": "A1:B2",
                        "target_cell": "A1",
                        "copy_widths": True,
                        "copy_heights": True,
                    },
                    "styles": [
                        {
                            "range": "A4:C6",
                            "box_border": {"style": "medium", "color": "#1F4E79"},
                            "valign": "middle",
                            "align": "center",
                            "wrap": True,
                            "shrink_to_fit": True,
                        },
                        {
                            "range": "D5",
                            "clear_formatting": True,
                        },
                    ],
                    "tab_color": "#1565C0",
                    "auto_filter": "A1:C6",
                    "zoom": 90,
                    "page_setup": {
                        "orientation": "landscape",
                        "fit_to_width": 1,
                        "fit_to_height": 0,
                        "print_area": "A1:D10",
                        "print_title_rows": "1:2",
                        "center_horizontally": True,
                    },
                    "conditional_formatting": [
                        {"type": "cell_is", "range": "B2:B6", "operator": "lessThan", "formula": "0", "font_color": "#9C0006", "bg_color": "#FFC7CE"},
                        {"type": "contains_text", "range": "C2:C6", "text": "FAIL", "font_color": "#9C0006", "bg_color": "#FFC7CE", "bold": True},
                        {"type": "color_scale", "range": "B2:B6", "min_color": "#F8696B", "mid_color": "#FFEB84", "max_color": "#63BE7B"},
                        {"type": "data_bar", "range": "B2:B6", "color": "#638EC6"},
                    ],
                }
            ],
        )
        assert fmt["status"] == "success"
        sh_res = fmt["sheets"][0]
        assert sh_res["styles_copied_cells"] >= 2
        assert sh_res["conditional_formatting_rules_added"] == 4

        save_res = await excel.save_workbook(workbook_id=wid, file_path=str(out))
        assert save_res["status"] == "success"
    finally:
        await excel.close_workbook(wid)

    with zipfile.ZipFile(out, "r") as zf:
        assert zf.testzip() is None

    wb_re = load_workbook(str(out))
    ws_n = wb_re["New_Tab"]
    # Cloned native styles + widths/heights
    assert ws_n["A1"].font.name == "Calibri" and ws_n["A1"].font.bold is True
    assert ws_n["A1"].fill.start_color.rgb.endswith("C6EFCE")
    assert ws_n["B2"].number_format == "$#,##0.00"
    assert ws_n.column_dimensions["A"].width == 28.0
    assert ws_n.row_dimensions[1].height == 24.0
    # Outer box_border only on perimeter (B5 interior cell has no border!)
    assert ws_n["A4"].border.top.style == "medium" and ws_n["A4"].border.left.style == "medium"
    assert ws_n["A4"].border.bottom.style is None and ws_n["A4"].border.right.style is None
    assert ws_n["C6"].border.bottom.style == "medium" and ws_n["C6"].border.right.style == "medium"
    assert ws_n["B5"].border.top.style is None and ws_n["B5"].border.left.style is None
    # Alignment aliases + shrink_to_fit
    assert ws_n["A4"].alignment.vertical == "center"
    assert ws_n["A4"].alignment.horizontal == "center"
    assert ws_n["A4"].alignment.wrap_text is True
    assert ws_n["A4"].alignment.shrink_to_fit is True
    # clear_formatting stripped D5
    assert not ws_n["D5"].font.bold
    assert ws_n["D5"].fill.fill_type is None
    # Sheet polish + conditional formatting
    assert ws_n.sheet_properties.tabColor.rgb.endswith("1565C0")
    assert ws_n.auto_filter.ref == "A1:C6"
    assert ws_n.views.sheetView[0].zoomScale == 90
    assert ws_n.page_setup.orientation == ws_n.ORIENTATION_LANDSCAPE
    assert ws_n.page_setup.fitToWidth == 1
    assert ws_n.print_title_rows == "$1:$2"
    assert sum(len(cf.rules) for cf in ws_n.conditional_formatting) == 4


@pytest.mark.asyncio
async def test_edge_cases_absolute_anchor_dedup_whitespace_and_alignment_warnings(tmp_path):
    """Verify (1) AbsoluteAnchor fixed-size floating image cloning + deduplication + replace_images, (2) workbook-wide & case-insensitive trailing-space sheet lookups, and (3) alignment string shorthand, horizontal_alignment alias, and unknown-key warnings."""
    import base64
    import io
    from openpyxl import Workbook, load_workbook
    from openpyxl.drawing.image import Image as OpenpyxlImage
    from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor, AnchorMarker, OneCellAnchor, TwoCellAnchor

    png_bytes = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
    )

    src = tmp_path / "edge_src.xlsx"
    wb = Workbook()
    ws_is = wb.active
    ws_is.title = "Income Statement"
    ws_is.column_dimensions["D"].width = 43.0
    ws_is.row_dimensions[1].height = 19.0
    img = OpenpyxlImage(io.BytesIO(png_bytes))
    img.width = 404
    img.height = 65
    # TwoCellAnchor spanning inside wide Column D (rendered ~153x31 px)
    img.anchor = TwoCellAnchor(
        _from=AnchorMarker(col=3, colOff=228600, row=0, rowOff=50800),
        to=AnchorMarker(col=3, colOff=1685701, row=1, rowOff=104352),
    )
    ws_is.add_image(img)

    ws_dep = wb.create_sheet("Depreciation")
    ws_dep["A1"] = "Header"
    ws_dep["A2"] = "Subheader"
    ws_dep["A3"] = "Note"
    ws_dep.column_dimensions["D"].width = 8.43  # Narrow column on target tab

    ws_trailing = wb.create_sheet("Unit Forecast (S-Curve) ")
    ws_trailing["A1"] = "Trailing Space"
    wb.save(str(src))

    excel = ExcelController(applescript=None)
    opened = await excel.open_workbook(str(src))
    wid = opened["workbook_id"]
    out = tmp_path / "edge_out.xlsx"
    try:
        # 1. Workbook-wide op (no sheet_name) succeeds even with trailing-space tab
        wb_wide = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[{"show_gridlines": False}],
        )
        assert wb_wide["status"] == "success"
        assert wb_wide["sheets_formatted"] == 3

        # 2. Clone image (AbsoluteAnchor default) + alignment shorthand + horizontal_alignment + unknown key warning
        r1 = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Depreciation",
                    "clone_images_from": {"source_sheet": "Income Statement", "image_indices": [0]},
                    "styles": [
                        {"range": "A1", "formatting": {"alignment": "center"}},
                        {"range": "A2", "formatting": {"horizontal_alignment": "right", "vertical_alignment": "middle"}},
                        {"range": "A3", "formatting": {"bogus_style_key": True, "bold": True}},
                    ],
                },
                # Trimmed & case-insensitive lookup for trailing-space tab
                {
                    "sheet_name": "unit forecast (s-curve)",
                    "styles": [{"range": "A1", "formatting": {"alignment": "center"}}],
                },
            ],
        )
        assert r1["status"] == "success"
        assert r1["sheets"][0]["images_cloned"] == 1
        assert any("bogus_style_key" in w for w in r1.get("warnings", []))

        # 3. Calling clone_images_from a SECOND time auto-deduplicates (zero stacking!)
        r2 = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Depreciation",
                    "clone_images_from": {"source_sheet": "Income Statement", "image_indices": [0]},
                }
            ],
        )
        assert r2["status"] == "success"
        assert r2["sheets"][0].get("images_cloned", 0) == 0
        assert r2["sheets"][0]["images_skipped_duplicates"] == 1

        # 4. replace_images=True + custom anchor="B1" produces OneCellAnchor with exact aspect-preserving width_px
        r3 = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Unit Forecast (S-Curve) ",
                    "clone_images_from": {
                        "source_sheet": "Income Statement",
                        "image_indices": [0],
                        "anchor": "B1",
                        "width_px": 200,
                        "replace_images": True,
                    },
                }
            ],
        )
        assert r3["status"] == "success"
        assert r3["sheets"][0]["images_cloned"] == 1

        await excel.save_workbook(workbook_id=wid, file_path=str(out))
    finally:
        await excel.close_workbook(wid)

    wb_re = load_workbook(str(out))
    ws_d = wb_re["Depreciation"]
    assert len(ws_d._images) == 1
    assert isinstance(ws_d._images[0].anchor, AbsoluteAnchor)
    # Preserved exact source rendered EMU dimensions (1685701 - 228600 = 1457101) despite narrow Col D!
    assert ws_d._images[0].anchor.ext.cx == 1457101
    assert ws_d._images[0].anchor.ext.cy == 294852
    assert ws_d["A1"].alignment.horizontal == "center"
    assert ws_d["A2"].alignment.horizontal == "right"
    assert ws_d["A2"].alignment.vertical == "center"
    assert ws_d["A3"].font.bold is True

    ws_t = wb_re["Unit Forecast (S-Curve) "]
    assert ws_t.views.sheetView[0].showGridLines is False
    assert ws_t["A1"].alignment.horizontal == "center"
    assert len(ws_t._images) == 1
    assert isinstance(ws_t._images[0].anchor, OneCellAnchor)
    assert ws_t._images[0].anchor._from.col == 1 and ws_t._images[0].anchor._from.row == 0


@pytest.mark.asyncio
async def test_batch_format_workbook_sheet_order_and_active_tab_sync(tmp_path):
    """Workbook-level sheet_order + active_sheet reorders losslessly, syncs activeTab, and clears multi-tab selection."""
    from openpyxl import Workbook, load_workbook

    src = tmp_path / "reorder_src.xlsx"
    out = tmp_path / "reorder_out.xlsx"

    wb_in = Workbook()
    ws0 = wb_in.active
    ws0.title = "Income Statement"
    ws0["A1"] = "Revenue"
    ws0["B1"] = "=Assumptions!B1*2"

    ws1 = wb_in.create_sheet("Assumptions")
    ws1["A1"] = "Base"
    ws1["B1"] = 100

    ws2 = wb_in.create_sheet("Unit Forecast (S-Curve) ")
    ws2["A1"] = "Trailing Space"

    ws3 = wb_in.create_sheet("Executive DCF Scorecard")
    ws3["A1"] = "NPV"
    ws3["B1"] = "='Income Statement'!B1"

    ws4 = wb_in.create_sheet("Notes")
    ws4["A1"] = "Appendix"

    # Simulate stale multi-tab selection before reorder
    for ws in wb_in.worksheets:
        ws.views.sheetView[0].tabSelected = True
    wb_in.active = 2
    wb_in.save(str(src))

    excel = ExcelController()
    opened = await excel.open_workbook(str(src))
    wid = opened["workbook_id"]
    try:
        # 1. Atomic partial-list reorder + active_sheet + per-sheet tab_color in one call
        res = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_order": [
                        "Assumptions",
                        "Executive DCF Scorecard",
                        "Unit Forecast (S-Curve)",  # trimmed lookup resolves trailing-space tab
                        "Assumptions",  # duplicate safely ignored
                    ],
                    "active_sheet": "Executive DCF Scorecard",
                },
                {
                    "sheet_name": "Assumptions",
                    "tab_color": "#1F4E78",
                },
                {
                    "sheet_name": "Executive DCF Scorecard",
                    "tab_color": "#548235",
                },
            ],
        )
        assert res["status"] == "success"
        expected_order = [
            "Assumptions",
            "Executive DCF Scorecard",
            "Unit Forecast (S-Curve) ",
            "Income Statement",
            "Notes",
        ]
        assert res["sheet_order"] == expected_order
        assert res["active_sheet"] == "Executive DCF Scorecard"

        # list_worksheets reflects synced handle metadata immediately
        listed = await excel.list_worksheets(wid)
        assert listed == expected_order

        # Missing sheet name raises clear ValueError listing available sheets
        with pytest.raises(ValueError, match="not found"):
            await excel.batch_format_workbook(
                workbook_id=wid,
                operations=[{"sheet_order": ["Nonexistent Tab"]}],
            )

        # Reordering without active_sheet defaults cleanly to index 0
        res2 = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[{"sheet_order": ["Assumptions", "Executive DCF Scorecard"]}],
        )
        assert res2["active_sheet"] == "Assumptions"

        await excel.save_workbook(workbook_id=wid, file_path=str(out))
    finally:
        await excel.close_workbook(wid)

    wb_re = load_workbook(str(out))
    assert wb_re.sheetnames == expected_order
    assert wb_re.active.title == "Assumptions"
    assert wb_re.views[0].activeTab == 0
    selected_flags = [ws.views.sheetView[0].tabSelected for ws in wb_re.worksheets]
    assert selected_flags == [True, False, False, False, False]
    assert wb_re["Assumptions"].sheet_properties.tabColor.rgb.endswith("1F4E78")
    assert wb_re["Executive DCF Scorecard"].sheet_properties.tabColor.rgb.endswith("548235")
    # Formulas preserved losslessly
    assert wb_re["Income Statement"]["B1"].value == "=Assumptions!B1*2"
    assert wb_re["Executive DCF Scorecard"]["B1"].value == "='Income Statement'!B1"


@pytest.mark.asyncio
async def test_worksheet_crud_trailing_space_and_set_active_syncs_tab_selected(tmp_path):
    """set_active_worksheet, rename_worksheet, and delete_worksheet resolve trailing-space names and keep activeTab/tabSelected synced."""
    from openpyxl import Workbook, load_workbook

    src = tmp_path / "crud_src.xlsx"
    out = tmp_path / "crud_out.xlsx"

    wb_in = Workbook()
    ws0 = wb_in.active
    ws0.title = "Summary"
    ws1 = wb_in.create_sheet("Unit Forecast (S-Curve) ")
    ws2 = wb_in.create_sheet("Scratch ")
    for ws in wb_in.worksheets:
        ws.views.sheetView[0].tabSelected = True
    wb_in.save(str(src))

    excel = ExcelController()
    opened = await excel.open_workbook(str(src))
    wid = opened["workbook_id"]
    try:
        # Trimmed lookup works on set_active_worksheet and clears multi-tab selection
        act = await excel.set_active_worksheet(wid, "Unit Forecast (S-Curve)")
        assert act["active_sheet"] == "Unit Forecast (S-Curve) "

        # Trimmed lookup works on rename_worksheet and delete_worksheet
        ren = await excel.rename_worksheet(wid, "Unit Forecast (S-Curve)", "Unit Forecast")
        assert ren["old_name"] == "Unit Forecast (S-Curve) "
        assert ren["new_name"] == "Unit Forecast"

        dele = await excel.delete_worksheet(wid, "scratch")
        assert dele["deleted_sheet"] == "Scratch "

        # Re-set active tab cleanly before save
        act2 = await excel.set_active_worksheet(wid, "Unit Forecast")
        assert act2["active_sheet"] == "Unit Forecast"
        await excel.save_workbook(wid, str(out))
    finally:
        await excel.close_workbook(wid)

    wb_re = load_workbook(str(out))
    assert wb_re.sheetnames == ["Summary", "Unit Forecast"]
    assert wb_re.active.title == "Unit Forecast"
    assert wb_re.views[0].activeTab == 1
    assert [ws.views.sheetView[0].tabSelected for ws in wb_re.worksheets] == [False, True]


@pytest.mark.asyncio
async def test_column_group_non_overlapping_xml_replace_groups_and_replace_colors(tmp_path):
    """Verify (1) zero overlapping <col> XML when combining column_groups + column_widths, (2) idempotent replace_row_groups/replace_column_groups, and (3) workbook-wide replace_colors palette swap."""
    import xml.etree.ElementTree as ET
    import zipfile
    from openpyxl import Workbook, load_workbook
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Font, PatternFill

    src = tmp_path / "palette_groups_src.xlsx"
    out = tmp_path / "palette_groups_out.xlsx"

    wb_in = Workbook()
    ws_is = wb_in.active
    ws_is.title = "Income Statement"
    # Pre-seed an overlapping/multi-column range just like Excel emits on save
    ws_is.column_dimensions.group("AK", "AN", outline_level=1, hidden=False)
    ws_is.column_dimensions["AI"].min = 35
    ws_is.column_dimensions["AI"].max = 45
    ws_is.column_dimensions["AI"].width = 12.0

    # Styled cells + unstyled blank separator + navy header + CF rule
    ws_is["A1"] = "Section Heading"
    ws_is["A1"].fill = PatternFill("solid", start_color="1F4E78", end_color="1F4E78")
    ws_is["A1"].font = Font(name="Arial", size=11, bold=True, color="FFFFFF")

    ws_is["A2"] = "Green Highlight"
    ws_is["A2"].fill = PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")
    ws_is["A2"].font = Font(name="Arial", size=11, bold=True, color="006100")

    ws_is["A3"] = "Green Fill Only"
    ws_is["A3"].fill = PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")
    ws_is["A3"].font = Font(name="Arial", size=10, color="000000")

    ws_is["A4"] = "Green Font Only"
    ws_is["A4"].font = Font(name="Arial", size=10, color="006100")

    ws_is["A5"] = "Unstyled Separator"  # No fill, default font -> MUST NOT be tinted!
    ws_is.conditional_formatting.add(
        "B2:B5",
        CellIsRule(
            operator="greaterThan",
            formula=["0"],
            font=Font(color="006100"),
            fill=PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE"),
        ),
    )

    ws_cf = wb_in.create_sheet("Cash Flow")
    ws_cf["A1"] = "CF Green"
    ws_cf["A1"].fill = PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")
    ws_cf["A1"].font = Font(name="Arial", size=11, color="006100")
    ws_cf["A2"] = "CF Plain"
    wb_in.save(str(src))

    excel = ExcelController()
    opened = await excel.open_workbook(str(src))
    wid = opened["workbook_id"]
    try:
        # Step 1: Set column_widths + column_groups (AK..AN) + initial row_groups + standalone hidden row 20
        r1 = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Income Statement",
                    "column_widths": {"AK": 17, "AL": 17, "AM": 17, "AN": 17},
                    "column_groups": [
                        {"start": "D", "end": "F", "level": 1, "collapsed": False},
                        {"start": "AK", "end": "AN", "level": 1, "collapsed": True},
                    ],
                    "row_groups": [
                        {"start": 5, "end": 8, "level": 1, "collapsed": True},
                        {"start": 12, "end": 15, "level": 1, "collapsed": False},
                    ],
                    "hidden_rows": [20],
                }
            ],
        )
        assert r1["status"] == "success"

        # Step 2: Idempotent replace_row_groups (leaves column_groups & standalone hidden row 20 intact)
        r2 = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Income Statement",
                    "replace_row_groups": True,
                    "row_groups": [{"start": 10, "end": 11, "level": 1, "collapsed": False}],
                }
            ],
        )
        assert r2["status"] == "success"

        # Step 3: Idempotent replace_column_groups (drops D:F, keeps AK:AN with exact widths)
        r3 = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Income Statement",
                    "replace_column_groups": True,
                    "column_groups": [{"start": "AK", "end": "AN", "level": 1, "collapsed": True}],
                }
            ],
        )
        assert r3["status"] == "success"

        # Step 4: Workbook-wide replace_colors (no sheet_name required!) across both sheets
        r4 = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "replace_colors": [
                        {
                            "from_fill": "#C6EFCE",
                            "to_fill": "#D9EAF7",
                            "from_font": "#006100",
                            "to_font": "#004E89",
                        }
                    ]
                }
            ],
        )
        assert r4["status"] == "success"
        assert r4["sheets_formatted"] == 2
        assert r4["total_colors_replaced"] == 6  # IS: 2 fills + 2 fonts; CF: 1 fill + 1 font

        await excel.save_workbook(wid, str(out))
    finally:
        await excel.close_workbook(wid)

    # Verify raw OOXML <cols> has ZERO overlapping [min, max] entries and ascending order!
    with zipfile.ZipFile(str(out), "r") as zf:
        sheet1_xml = zf.read("xl/worksheets/sheet1.xml")
    root = ET.fromstring(sheet1_xml)
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    col_els = root.findall(".//m:cols/m:col", ns)
    assert col_els, "Expected <col> elements in sheet1.xml"
    intervals = []
    ak_an_by_idx = {}
    for el in col_els:
        cmin, cmax = int(el.attrib["min"]), int(el.attrib["max"])
        assert cmin <= cmax
        intervals.append((cmin, cmax))
        if cmin == cmax and 37 <= cmin <= 40:
            ak_an_by_idx[cmin] = el.attrib
    for prev, curr in zip(intervals, intervals[1:]):
        assert prev[1] < curr[0], f"Overlapping or unsorted <col> intervals: {intervals}"
    assert set(ak_an_by_idx.keys()) == {37, 38, 39, 40}
    for idx in (37, 38, 39, 40):
        assert float(ak_an_by_idx[idx]["width"]) == 17.0
        assert ak_an_by_idx[idx].get("outlineLevel") == "1"
        assert ak_an_by_idx[idx].get("hidden") == "1"

    # Reload via openpyxl and check groups + palette swap
    wb_re = load_workbook(str(out))
    ws_re = wb_re["Income Statement"]
    # Old row groups cleared, standalone row 20 stayed hidden, new rows 10..11 grouped
    for r_old in (5, 6, 7, 8, 12, 13, 14, 15):
        assert (ws_re.row_dimensions[r_old].outlineLevel or 0) == 0
        assert not ws_re.row_dimensions[r_old].hidden
    assert ws_re.row_dimensions[20].hidden is True
    assert ws_re.row_dimensions[10].outlineLevel == 1
    assert ws_re.row_dimensions[11].outlineLevel == 1
    # Old column group D..F cleared, AK..AN preserved with width=17 & outlineLevel=1
    for c_old in ("D", "E", "F"):
        assert (ws_re.column_dimensions[c_old].outlineLevel or 0) == 0
    for c_new in ("AK", "AL", "AM", "AN"):
        assert ws_re.column_dimensions[c_new].width == 17.0
        assert ws_re.column_dimensions[c_new].outlineLevel == 1
        assert ws_re.column_dimensions[c_new].hidden is True

    # Palette swap verified with zero tinting of unstyled or navy cells
    assert ws_re["A1"].fill.start_color.rgb.endswith("1F4E78")
    assert ws_re["A1"].font.color.rgb.endswith("FFFFFF")
    assert ws_re["A2"].fill.start_color.rgb.endswith("D9EAF7")
    assert ws_re["A2"].font.color.rgb.endswith("004E89")
    assert ws_re["A2"].font.bold is True and ws_re["A2"].font.name == "Arial"
    assert ws_re["A3"].fill.start_color.rgb.endswith("D9EAF7")
    assert ws_re["A3"].font.color.rgb.endswith("000000")
    assert ws_re["A4"].fill.fill_type is None
    assert ws_re["A4"].font.color.rgb.endswith("004E89")
    assert ws_re["A5"].fill.fill_type is None

    ws_cf_re = wb_re["Cash Flow"]
    assert ws_cf_re["A1"].fill.start_color.rgb.endswith("D9EAF7")
    assert ws_cf_re["A1"].font.color.rgb.endswith("004E89")
    assert ws_cf_re["A2"].fill.fill_type is None


@pytest.mark.asyncio
async def test_multirange_styles_selective_inspect_sections_and_modified_save_warnings(tmp_path):
    """Verify multi-range 'ranges' styles, selective inspect_workbook sections, modified-only save warnings, close_after_save, and verbose controls."""
    from openpyxl import Workbook, load_workbook

    seed_path = tmp_path / "ExistingModel.xlsx"
    wb_seed = Workbook()
    ws_untouched = wb_seed.active
    ws_untouched.title = "Untouched"
    ws_untouched["A1"] = "Legacy Tab"
    ws_untouched["B1"] = "#REF!"  # Pre-existing error on an untouched sheet

    ws_edit = wb_seed.create_sheet("Summary")
    ws_edit["A1"] = "Metric"
    ws_edit["B1"] = "Y1"
    ws_edit["C1"] = "Y2"
    ws_edit["D1"] = "Y3"
    ws_edit["A2"] = "Revenue"
    ws_edit["B2"] = 100
    ws_edit["C2"] = 120
    ws_edit["D2"] = 150
    ws_edit.merge_cells("A5:D5")
    ws_edit["A5"] = "Notes"
    wb_seed.save(str(seed_path))
    wb_seed.close()

    excel = ExcelController()
    opened = await excel.open_workbook(str(seed_path))
    wid = opened["workbook_id"]

    # 1. Multi-range 'ranges' inside styles + flat multi-range op + slice column_widths & row_heights + verbose=False
    fmt_res = await excel.batch_format_workbook(
        workbook_id=wid,
        operations=[
            {
                "sheet_name": "Summary",
                "column_widths": {"B:D": 16},
                "row_heights": {"2:3": 22},
                "styles": [
                    {
                        "ranges": ["B2:B2", "D2:D2"],
                        "bold": True,
                        "bg_color": "#D9EAF7",
                        "number_format": "$#,##0",
                    }
                ],
            },
            {
                "sheet_name": "Summary",
                "ranges": ["A1:A1", "D1:D1"],
                "italic": True,
            },
        ],
        verbose=False,
    )
    assert fmt_res["status"] == "success"
    assert "sheets" not in fmt_res
    assert fmt_res.get("compact_summary") is True
    assert fmt_res["sheets_modified"] == ["Summary"]

    # 2. batch_write_ranges(verbose=False) omits per-range results while verbose=True (default) keeps them
    w_quiet = await excel.batch_write_ranges(
        workbook_id=wid,
        operations=[{"sheet_name": "Summary", "start_cell": "B3", "data": [[200, 220, 250]]}],
        verbose=False,
    )
    assert w_quiet["status"] == "success"
    assert w_quiet["total_cells_written"] == 3
    assert "results" not in w_quiet
    assert "workbook_progress" not in w_quiet

    w_default = await excel.batch_write_ranges(
        workbook_id=wid,
        operations=[{"sheet_name": "Summary", "start_cell": "A3", "data": [["EBITDA"]]}],
    )
    assert w_default["status"] == "success"
    assert "results" in w_default
    assert "workbook_progress" in w_default

    # 3. save_workbook default warnings_scope='modified' skips untouched tab's pre-existing #REF!
    save_mod = await excel.save_workbook(wid, str(seed_path))
    assert save_mod["status"] == "success"
    assert "sanity_warnings" not in save_mod

    # warnings_scope='all' surfaces the untouched tab's #REF! warning, and close_after_save=True releases the handle
    save_all = await excel.save_workbook(
        wid, str(seed_path), close_after_save=True, warnings_scope="all"
    )
    assert save_all["status"] == "success"
    assert save_all.get("closed_after_save") is True
    assert wid not in excel.active_workbooks
    assert any("Untouched" in w and "#REF!" in w for w in save_all.get("sanity_warnings", []))

    # 4. Selective sections on inspect_workbook returns compact metadata/styles without values/tables/formulas
    insp_compact = await excel.inspect_workbook(
        file_path=str(seed_path),
        sheet_names=["Summary"],
        sections=["sheet_meta", "styles", "merges", "images"],
    )
    assert insp_compact["status"] == "success"
    assert insp_compact["sections"] == ["images", "merges", "sheet_meta", "styles"]
    sh_info = insp_compact["sheets"][0]
    assert sh_info["sheet_name"] == "Summary"
    assert "style_profile" in sh_info
    assert "A5:D5" in sh_info.get("merged_ranges_sample", [])
    assert "values" not in sh_info
    assert "formulas" not in sh_info
    assert "detected_tables" not in sh_info

    with pytest.raises(ValueError, match="Invalid sections"):
        await excel.inspect_workbook(file_path=str(seed_path), sections=["bogus_section"])

    # Verify multi-range formatting & slice dimensions persisted on disk
    wb_check = load_workbook(str(seed_path))
    ws_check = wb_check["Summary"]
    assert ws_check["B2"].font.bold is True
    assert ws_check["D2"].font.bold is True
    assert ws_check["C2"].font.bold is not True
    assert ws_check["B2"].fill.start_color.rgb.endswith("D9EAF7")
    assert ws_check["D2"].fill.start_color.rgb.endswith("D9EAF7")
    assert ws_check["A1"].font.italic is True
    assert ws_check["D1"].font.italic is True
    for col_l in ("B", "C", "D"):
        assert ws_check.column_dimensions[col_l].width == 16.0
    assert ws_check.row_dimensions[2].height == 22.0
    assert ws_check.row_dimensions[3].height == 22.0
    wb_check.close()

    # 5. Auto-compact >10 sheets on batch_format_workbook when verbose is omitted
    many_wb = await excel.create_workbook(
        title="ManySheets", sheet_names=[f"Tab_{i:02d}" for i in range(1, 13)]
    )
    many_id = many_wb["workbook_id"]
    try:
        auto_compact = await excel.batch_format_workbook(
            workbook_id=many_id,
            operations=[{"show_gridlines": False}],
        )
        assert auto_compact["status"] == "success"
        assert auto_compact["sheets_formatted"] == 12
        assert "sheets" not in auto_compact
        assert auto_compact.get("compact_summary") is True

        explicit_verbose = await excel.batch_format_workbook(
            workbook_id=many_id,
            operations=[{"show_gridlines": True}],
            verbose=True,
        )
        assert explicit_verbose["status"] == "success"
        assert len(explicit_verbose["sheets"]) == 12
    finally:
        await excel.close_workbook(many_id)


@pytest.mark.asyncio
async def test_audit_fixes_image_resave_delete_rename_warnings_csv_close_and_ranges_noop(tmp_path):
    """Regression locks for repeated image saves + _save_workbook_ooxml, delete/rename modified_sheets tracking, csv close_after_save, and flat ranges no-op."""
    import io
    from openpyxl import Workbook, load_workbook
    from openpyxl.drawing.image import Image as XLImage
    from PIL import Image as PILImage

    # 1. Embedded image saved twice on the same open handle + staged via _save_workbook_ooxml
    excel = ExcelController()
    wb_created = await excel.create_workbook(title="ImageSaveTest", sheet_names=["Cover"])
    wid_img = wb_created["workbook_id"]
    wb_obj = excel.active_workbooks[wid_img]["workbook_object"]
    buf = io.BytesIO()
    PILImage.new("RGB", (8, 8), color=(31, 78, 120)).save(buf, format="PNG")
    buf.seek(0)
    wb_obj["Cover"].add_image(XLImage(buf), "A1")

    out_xlsx = tmp_path / "WithLogo.xlsx"
    stage_xlsx = tmp_path / "StageLogo.xlsx"
    try:
        r_s1 = await excel.save_workbook(wid_img, str(out_xlsx))
        assert r_s1["status"] == "success"
        r_s2 = await excel.save_workbook(wid_img, str(out_xlsx))
        assert r_s2["status"] == "success"
        excel._save_workbook_ooxml(wb_obj, stage_xlsx)
        r_s3 = await excel.save_workbook(wid_img, str(out_xlsx))
        assert r_s3["status"] == "success"
    finally:
        await excel.close_workbook(wid_img)

    for check_p in (out_xlsx, stage_xlsx):
        re_wb = load_workbook(str(check_p))
        assert len(re_wb["Cover"]._images) == 1
        re_wb.close()

    # 2. delete_worksheet marks downstream referencing sheets so default warnings_scope='modified' catches broken refs
    seed_refs = tmp_path / "CrossRefs.xlsx"
    wb_seed = Workbook()
    ws_in = wb_seed.active
    ws_in.title = "Inputs"
    ws_in["A1"] = "Rev"
    ws_in["B1"] = 100
    ws_sum = wb_seed.create_sheet("Summary")
    ws_sum["A1"] = "Total"
    ws_sum["B1"] = "=Inputs!B1"
    wb_seed.save(str(seed_refs))
    wb_seed.close()

    op_ref = await excel.open_workbook(str(seed_refs))
    wid_ref = op_ref["workbook_id"]
    try:
        await excel.rename_worksheet(wid_ref, "Inputs", "Drivers")
        mod_after_ren = excel.active_workbooks[wid_ref]["modified_sheets"]
        assert "Inputs" not in mod_after_ren
        assert "Drivers" in mod_after_ren
        assert "Summary" in mod_after_ren

        # Flat op with 'ranges' + column_widths only (no style keys) must not run a spurious no-op style loop
        noop_fmt = await excel.batch_format_workbook(
            workbook_id=wid_ref,
            operations=[
                {"sheet_name": "Summary", "ranges": ["A1:B1"], "column_widths": {"A:B": 14}}
            ],
        )
        assert noop_fmt["status"] == "success"
        assert noop_fmt["total_cells_formatted"] == 0
        assert noop_fmt["sheets"][0]["styled_ranges"] == 0

        await excel.save_workbook(wid_ref, str(seed_refs))
        assert excel.active_workbooks[wid_ref]["modified_sheets"] == set()

        await excel.delete_worksheet(wid_ref, "Drivers")
        assert "Summary" in excel.active_workbooks[wid_ref]["modified_sheets"]
        broken_save = await excel.save_workbook(wid_ref, str(seed_refs))
        assert any("Drivers" in w for w in broken_save.get("sanity_warnings", []))

        # 3. CSV export honors close_after_save=True
        csv_out = tmp_path / "Summary.csv"
        csv_res = await excel.save_workbook(
            wid_ref, str(csv_out), format="csv", sheet_name="Summary", close_after_save=True
        )
        assert csv_res["status"] == "success"
        assert csv_res.get("closed_after_save") is True
        assert wid_ref not in excel.active_workbooks
        assert csv_out.exists()
    finally:
        if wid_ref in excel.active_workbooks:
            await excel.close_workbook(wid_ref)


@pytest.mark.asyncio
async def test_copy_style_from_target_range_tiling_and_quoted_dimension_keys(tmp_path):
    """copy_style_from honors target_range with multi-row tiling, defaults source_sheet, warns on self-copy/unknown keys, and row_heights/column_widths accept quoted keys."""
    excel = ExcelController()
    wb_path = tmp_path / "copy_style_tile.xlsx"
    created = await excel.create_workbook(title="StyleTile", sheet_names=["Model"])
    wid = created["workbook_id"]
    try:
        await excel.batch_write_ranges(
            workbook_id=wid,
            operations=[
                {"sheet_name": "Model", "start_cell": "A2", "data": [["Total", 100, 200, 300]]},
                {"sheet_name": "Model", "start_cell": "A4", "data": [["New Row 1", 10, 20, 30], ["New Row 2", 40, 50, 60]]},
            ],
        )
        # Seed source style on A2:D2 and test quoted row_heights + column_widths
        seed_res = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Model",
                    "styles": [
                        {
                            "range": "A2:D2",
                            "formatting": {
                                "bold": True,
                                "font_name": "Aptos Narrow",
                                "font_size": 12,
                                "font_color": "#004E89",
                                "bg_color": "#D9EAF7",
                                "number_format": "#,##0.00",
                            },
                        }
                    ],
                    "row_heights": {'"2"': 22, '"38"': 7, '"39:40"': 19},
                    "column_widths": {'"A"': 18, '"B:D"': 14},
                }
            ],
        )
        assert seed_res["status"] == "success"
        ws = excel.active_workbooks[wid]["workbook_object"]["Model"]
        assert ws.row_dimensions[2].height == 22
        assert ws.row_dimensions[38].height == 7
        assert ws.row_dimensions[39].height == 19
        assert ws.row_dimensions[40].height == 19
        assert ws.column_dimensions["A"].width == 18
        assert ws.column_dimensions["D"].width == 14

        # Copy 1-row A2:D2 onto 2-row target_range A4:D5 without repeating source_sheet
        tile_res = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Model",
                    "copy_style_from": [
                        {
                            "source_range": "A2:D2",
                            "target_range": "A4:D5",
                            "copy_heights": True,
                        }
                    ],
                }
            ],
        )
        assert tile_res["status"] == "success"
        assert tile_res["total_cells_formatted"] == 8
        for r in (4, 5):
            assert ws.row_dimensions[r].height == 22
            for col in ("A", "B", "C", "D"):
                cell = ws[f"{col}{r}"]
                assert cell.font.bold is True
                assert cell.font.name == "Aptos Narrow"
                assert cell.number_format == "#,##0.00"
                assert "D9EAF7" in str(cell.fill.start_color.rgb or "").upper()

        # Self-copy no-op and unrecognized keys surface actionable warnings
        warn_res = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Model",
                    "copy_style_from": {
                        "source_sheet": "Model",
                        "source_range": "A2:D2",
                        "bad_key": "ignored",
                    },
                }
            ],
        )
        warns = warn_res.get("warnings") or []
        assert any("bad_key" in w for w in warns)
        assert any("same range" in w for w in warns)
        await excel.save_workbook(wid, str(wb_path))
    finally:
        if wid in excel.active_workbooks:
            await excel.close_workbook(wid)


@pytest.mark.asyncio
async def test_lossless_threaded_comments_notes_preservation_and_crud(tmp_path):
    """Preserve Excel 365 Threaded Comments + person.xml across tab add/rename/reorder/save, and support full Note/Threaded CRUD + clean reads."""
    import zipfile

    excel = ExcelController()
    wb_path = tmp_path / "comments_roundtrip.xlsx"
    created = await excel.create_workbook(title="CommentsModel", sheet_names=["Assumptions", "CashFlow"])
    wid = created["workbook_id"]
    try:
        await excel.batch_write_ranges(
            workbook_id=wid,
            operations=[
                {"sheet_name": "Assumptions", "start_cell": "A1", "data": [["Driver", "Value"], ["WACC", 0.12], ["Tax", 0.25]]},
                {"sheet_name": "CashFlow", "start_cell": "A1", "data": [["Metric", "Y1"], ["FCFF", 100]]},
            ],
        )
        # 1. Create a classic Note (default) on B2 and a Modern Threaded Comment on B3
        fmt_res = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Assumptions",
                    "comments": [
                        {"cell": "B2", "text": "Source: FDD Item 7", "author": "Reviewer"},
                        {"cell": "B3", "text": "Verify statutory federal + state rate", "author": "CPA", "type": "threaded"},
                    ],
                },
                {
                    "sheet_name": "CashFlow",
                    "comments": {"B2": "Unlevered free cash flow before financing"},
                },
            ],
        )
        assert fmt_res["status"] == "success"
        assert fmt_res["sheets"][0]["comments_updated"] == 2
        assert fmt_res["sheets"][0]["cells_formatted"] == 2
        assert fmt_res["sheets"][1]["comments_updated"] == 1
        assert fmt_res["total_cells_formatted"] == 3

        # Resolve without passing author -> must NOT inject a phantom 'Analyst' person
        resolve_only = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[{"sheet_name": "Assumptions", "comments": [{"cell": "B3", "resolved": True}]}],
        )
        assert resolve_only["status"] == "success"
        persons_now = getattr(excel.active_workbooks[wid]["workbook_object"], "_m365_comment_persons", {})
        assert all(p.get("displayName") != "Analyst" for p in persons_now.values())

        # Edit root text with explicit new author -> updates author on root record
        edit_root = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Assumptions",
                    "comments": [{"cell": "B3", "text": "Verify statutory federal + state rate", "author": "TaxLead"}],
                }
            ],
        )
        assert edit_root["status"] == "success"

        # Reply to and resolve the threaded comment on B3
        rep_res = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Assumptions",
                    "comments": [
                        {"cell": "B3", "text": "Confirmed 25% blended rate.", "author": "Analyst", "reply": True, "resolved": True}
                    ],
                }
            ],
        )
        assert rep_res["status"] == "success"
        await excel.save_workbook(wid, str(wb_path))
    finally:
        if wid in excel.active_workbooks:
            await excel.close_workbook(wid)

    # Verify OOXML zip has person.xml, threadedComment1.xml, default-namespace [Content_Types].xml, normalized VML (no ns0:), and proper relationships
    with zipfile.ZipFile(wb_path, "r") as z:
        names = set(z.namelist())
        assert "xl/persons/person.xml" in names
        assert "xl/threadedComments/threadedComment1.xml" in names
        ct_xml = z.read("[Content_Types].xml").decode("utf-8")
        assert "<ns0:Types" not in ct_xml
        assert '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' in ct_xml
        assert "application/vnd.ms-excel.person+xml" in ct_xml
        assert "application/vnd.ms-excel.threadedcomments+xml" in ct_xml
        wb_rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        assert "relationships/person" in wb_rels
        for vml_name in [n for n in names if n.endswith(".vml")]:
            assert b"ns0:" not in z.read(vml_name)

    # 2. Reopen, add a new tab, rename a tab, reorder tabs, and re-save -> threaded comments MUST survive 100% intact!
    op2 = await excel.open_workbook(str(wb_path))
    wid2 = op2["workbook_id"]
    try:
        await excel.add_worksheet(wid2, "Audit_Log")
        await excel.rename_worksheet(wid2, "Assumptions", "Drivers")
        await excel.batch_format_workbook(
            workbook_id=wid2,
            operations=[{"sheet_order": ["Audit_Log", "CashFlow", "Drivers"], "active_sheet": "Drivers"}],
        )
        wb_path2 = tmp_path / "comments_after_tab_ops.xlsx"
        await excel.save_workbook(wid2, str(wb_path2))

        # Clean reads via inspect_workbook(sections=['comments']) & read_range(include_comments=True)
        insp = await excel.inspect_workbook(workbook_id=wid2, sections=["comments"])
        by_sh = {s["sheet_name"]: s for s in insp["sheets"]}
        assert by_sh["Drivers"]["comment_count"] == 2
        assert by_sh["Drivers"]["comments"]["B2"]["type"] == "note"
        assert by_sh["Drivers"]["comments"]["B2"]["text"] == "Source: FDD Item 7"
        assert by_sh["Drivers"]["comments"]["B3"]["type"] == "threaded"
        assert by_sh["Drivers"]["comments"]["B3"]["author"] == "TaxLead"
        assert by_sh["Drivers"]["comments"]["B3"]["text"] == "Verify statutory federal + state rate"
        assert by_sh["Drivers"]["comments"]["B3"]["resolved"] is True
        assert len(by_sh["Drivers"]["comments"]["B3"]["replies"]) == 1
        assert by_sh["Drivers"]["comments"]["B3"]["replies"][0]["text"] == "Confirmed 25% blended rate."
        assert by_sh["CashFlow"]["comments"]["B2"]["text"] == "Unlevered free cash flow before financing"

        rr = await excel.read_range(wid2, sheet_name="Drivers", cell_range="A1:B3", include_comments=True)
        assert "B2" in rr["comments"] and "B3" in rr["comments"]

        # Delete the threaded comment on B3 and confirm no orphaned tc={GUID} fallback remains
        del_res = await excel.batch_format_workbook(
            workbook_id=wid2,
            operations=[{"sheet_name": "Drivers", "comments": [{"cell": "B3", "delete": True}]}],
        )
        assert del_res["sheets"][0]["comments_deleted"] == 1
        assert del_res["sheets"][0]["cells_formatted"] == 1
        wb_path3 = tmp_path / "comments_after_delete.xlsx"
        await excel.save_workbook(wid2, str(wb_path3))

        # Inject a stray orphaned tc={GUID} fallback comment when threaded map is empty -> save must strip it
        from openpyxl.comments import Comment as _OpxComment

        wb2_obj = excel.active_workbooks[wid2]["workbook_object"]
        wb2_obj["Drivers"]["A1"].comment = _OpxComment("stale fallback", "tc={11111111-1111-1111-1111-111111111111}")
        wb_path4 = tmp_path / "comments_orphan_scrubbed.xlsx"
        await excel.save_workbook(wid2, str(wb_path4))
    finally:
        if wid2 in excel.active_workbooks:
            await excel.close_workbook(wid2)

    # Confirm wb_path2 preserved threadedComment1.xml on renamed/reordered sheet 3, and wb_path3/wb_path4 cleanly dropped orphaned tc={GUID}
    with zipfile.ZipFile(wb_path2, "r") as z2:
        assert "xl/persons/person.xml" in z2.namelist()
        assert "xl/threadedComments/threadedComment1.xml" in z2.namelist()
        assert "<ns0:Types" not in z2.read("[Content_Types].xml").decode("utf-8")
        s3_rels = z2.read("xl/worksheets/_rels/sheet3.xml.rels").decode("utf-8")
        assert "relationships/threadedComment" in s3_rels

    for cleaned_zip in (wb_path3, wb_path4):
        with zipfile.ZipFile(cleaned_zip, "r") as zc:
            assert not any("threadedComment" in n for n in zc.namelist())
            for cn in [n for n in zc.namelist() if "comment" in n.lower() and n.endswith(".xml")]:
                assert b"tc={" not in zc.read(cn)


@pytest.mark.asyncio
async def test_audit_v342_excel_controllers_comments_and_layout(tmp_path, monkeypatch):
    """Regression suite for v3.4.2 audit fixes across Excel controllers, OOXML comments, and sheet_layout."""
    import asyncio
    import zipfile
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from utils.sheet_layout import analyze_worksheet_layout, resolve_workbook_magnitude

    excel = ExcelController()

    # 1. Concurrent save_workbook with threaded comments produces clean default-namespace XML (zero <ns0: races)
    async def _create_and_save_threaded(idx: int):
        cr = await excel.create_workbook(title=f"Conc_{idx}", sheet_names=["Main"])
        wid_i = cr["workbook_id"]
        out_i = tmp_path / f"conc_{idx}.xlsx"
        try:
            await excel.batch_format_workbook(
                wid_i,
                operations=[{
                    "sheet_name": "Main",
                    "comments": [{"cell": "A1", "text": f"Thread {idx}", "author": "CPA", "type": "threaded"}],
                }],
            )
            await excel.save_workbook(wid_i, str(out_i))
        finally:
            await excel.close_workbook(wid_i)
        return out_i

    saved_conc = await asyncio.gather(*(_create_and_save_threaded(i) for i in range(4)))
    for p_conc in saved_conc:
        with zipfile.ZipFile(p_conc, "r") as zf:
            ct = zf.read("[Content_Types].xml").decode("utf-8")
            tc = zf.read("xl/threadedComments/threadedComment1.xml").decode("utf-8")
            assert "<ns0:" not in ct and "<Types xmlns=" in ct
            assert "<ns0:" not in tc and "<ThreadedComments xmlns=" in tc

    # 2. save_workbook(format='csv', file_path=None) derives sibling .csv, never overwrites .xlsx;
    #    extensionless symlink blocked after suffix append; $A$0 does not crash or allocate ghost cells;
    #    cross-sheet range Summary!B2 = =SUM(Assumptions!A1:B2) is NOT flagged #CIRCULAR!
    wb_main = await excel.create_workbook(title="SaveChecks", sheet_names=["Assumptions", "Summary"])
    wid = wb_main["workbook_id"]
    xlsx_path = tmp_path / "Model.xlsx"
    try:
        # add_worksheet rejects case-insensitive duplicates and forbidden characters
        with pytest.raises(ValueError, match="already exists"):
            await excel.add_worksheet(wid, "assumptions")
        with pytest.raises(ValueError, match="cannot contain"):
            await excel.add_worksheet(wid, "Bad/Name")

        # writer.py: prose with space before '(' is NOT auto-prefixed with '=', add_formula strips leading space,
        # and fill_formula sanitizes escaped quotes before Translator
        await excel.batch_write_ranges(
            wid,
            operations=[
                {"sheet_name": "Assumptions", "start_cell": "A1", "data": [[10, 20], [30, 40]]},
                {
                    "sheet_name": "Summary",
                    "start_cell": "A1",
                    "data": [
                        ["Prose", "Sum (see Assumptions!A1)"],
                        ["CrossSheet", "=SUM(Assumptions!A1:B2)"],
                        ["BadRowZero", "=SUM($A$0:A1)"],
                    ],
                },
                {
                    "sheet_name": "Summary",
                    "fill_formulas": [
                        {"range": "C2:D2", "formula": '=IF(B2>0, \\"OK\\", \\"NO\\")'},
                    ],
                },
            ],
        )
        await excel.add_formula(wid, "Summary", "E2", "  =B2*2")
        ws_sum = excel.active_workbooks[wid]["workbook_object"]["Summary"]
        assert ws_sum["B1"].value == "Sum (see Assumptions!A1)"
        assert ws_sum["C2"].value == '=IF(B2>0, "OK", "NO")'
        assert ws_sum["D2"].value == '=IF(C2>0, "OK", "NO")'
        assert ws_sum["E2"].value == "=B2*2"

        # read_range(include_comments=True) preserves comments on empty cells inside requested range
        await excel.batch_format_workbook(
            wid,
            operations=[{"sheet_name": "Summary", "comments": {"B4": "Empty cell note"}}],
        )
        rr = await excel.read_range(wid, "Summary", "A1:C5", include_comments=True)
        assert "B4" in (rr.get("comments") or {})
        assert rr["comments"]["B4"]["text"] == "Empty cell note"

        # replace_colors matches 8-char ARGB 'FF1F4E79'
        ws_sum["A1"].fill = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
        ws_sum["A1"].font = Font(color="1F4E79")
        rc_res = await excel.batch_format_workbook(
            wid,
            operations=[{
                "sheet_name": "Summary",
                "replace_colors": [{"from_fill": "FF1F4E79", "to_fill": "#D9EAF7", "from_font": "FF1F4E79", "to_font": "#004E89"}],
            }],
        )
        assert rc_res["total_colors_replaced"] == 2

        # >100,000-cell explicit format range raises actionable ValueError
        with pytest.raises(ValueError, match="100,000"):
            await excel.batch_format_workbook(
                wid,
                operations=[{"sheet_name": "Summary", "range": "A1:Z5000", "bold": True}],
            )

        # Save .xlsx and verify no false #CIRCULAR! on cross-sheet range and no crash on $A$0
        sv = await excel.save_workbook(wid, str(xlsx_path))
        assert sv["status"] == "success"
        warns_txt = " | ".join(sv.get("sanity_warnings") or [])
        assert "#CIRCULAR!" not in warns_txt
        aud = await excel.audit_workbook_formulas(workbook_id=wid)
        assert not any(e.get("error") == "#CIRCULAR!" for e in aud.get("error_cells", []))

        # Sibling .csv export with file_path=None writes Model.csv and leaves Model.xlsx intact
        xlsx_bytes = xlsx_path.read_bytes()
        csv_res = await excel.save_workbook(wid, file_path=None, format="csv", sheet_name="Summary")
        assert csv_res["status"] == "success"
        assert (tmp_path / "Model.csv").exists()
        assert xlsx_path.read_bytes() == xlsx_bytes

        # Extensionless symlink target pointing into a blocked dir is caught after .xlsx suffix append
        blocked_dir = tmp_path / "blocked_zone"
        blocked_dir.mkdir()
        real_outside = blocked_dir / "real_target.xlsx"
        real_outside.write_bytes(b"secret")
        sym_base = tmp_path / "sneaky"
        sym_xlsx = tmp_path / "sneaky.xlsx"
        sym_xlsx.symlink_to(real_outside)
        monkeypatch.setenv("M365_MCP_BLOCKED_DIRS", str(blocked_dir))
        try:
            with pytest.raises(PermissionError, match="blocked"):
                await excel.save_workbook(wid, str(sym_base))
            assert real_outside.read_bytes() == b"secret"
        finally:
            monkeypatch.delenv("M365_MCP_BLOCKED_DIRS", raising=False)
    finally:
        await excel.close_workbook(wid)

    # 3. sheet_layout: resolve_workbook_magnitude false positives, 2-col blank-label unit sub-header, and read-only _cells
    wb_lay = Workbook()
    ws_l = wb_lay.active
    ws_l.title = "DCF"
    ws_l["A1"] = "Line Item"
    ws_l["B1"] = "FY25"
    ws_l["B2"] = "$M"  # 2-col blank-Col-A unit sub-header
    ws_l["A3"] = "Terminal Value (Gordon Growth)"
    ws_l["B3"] = 500_000_000
    ws_l["A4"] = "Corporate Overhead"
    ws_l["B4"] = 25_000_000
    ws_l["A5"] = "5-Year Total Revenue"
    ws_l["B5"] = 2_000_000_000

    cells_before = set(ws_l._cells.keys())
    mag_spec = resolve_workbook_magnitude(wb_lay)
    assert mag_spec.scale_name == "millions", f"Expected millions from large values, got {mag_spec}"
    lay = analyze_worksheet_layout(ws_l)
    assert set(ws_l._cells.keys()) == cells_before, "analyze_worksheet_layout must never mutate ws._cells"
    assert lay.data_blocks() and 2 in lay.data_blocks()[0].header_rows


@pytest.mark.asyncio
async def test_lossless_scenario_manager_preservation_numfmt_remap_blank_cells_crud_restore_and_apply(tmp_path):
    """Lossless Excel Scenario Manager preservation across saves/tab ops, custom numFmtId remapping, blank <inputCells/> load safety, CRUD, cross-file restore, and native apply_scenario."""
    import xml.etree.ElementTree as ET
    import zipfile
    from openpyxl import Workbook
    from controllers.excel.scenarios_ooxml import extract_workbook_scenarios_from_zip

    # 1. Seed a workbook containing custom-formatted integer units + a blank <inputCells/> (which crashes raw openpyxl)
    src_xlsx = tmp_path / "Original_Scenarios.xlsx"
    wb_seed = Workbook()
    ws_a = wb_seed.active
    ws_a.title = "Assumptions"
    ws_a["C54"] = "Target Mature Units (Cap):"
    ws_a["E54"] = 55133
    ws_a["E54"].number_format = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)'
    ws_a["C60"] = "Satellite Mature Units (Cap):"
    ws_a["E60"] = 41888
    ws_a["E60"].number_format = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)'
    ws_a["E61"] = "=100+200"  # formula cell to verify native Excel Show semantics overwrite directly
    wb_seed.save(str(src_xlsx))
    wb_seed.close()

    # Inject a realistic Excel <scenarios> block referencing the exact custom numFmtId from xl/styles.xml + a blank <inputCells r="E62"/>
    ns_m = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(src_xlsx, "r") as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    st_root = ET.fromstring(items["xl/styles.xml"])
    unit_fmt_id = None
    for nf in st_root.findall(".//m:numFmts/m:numFmt", ns_m):
        if "#,##0" in nf.attrib.get("formatCode", ""):
            unit_fmt_id = nf.attrib["numFmtId"]
            break
    assert unit_fmt_id is not None

    scen_xml = (
        f'<scenarios current="0" show="0">'
        f'<scenario name="Base Scenario" locked="1" count="3" user="Analyst" comment="Baseline">'
        f'<inputCells r="E54" val="62491" numFmtId="{unit_fmt_id}"/>'
        f'<inputCells r="E60" val="41888" numFmtId="{unit_fmt_id}"/>'
        f'<inputCells r="E62"/>'
        f"</scenario>"
        f'<scenario name="Bullish Scenario" locked="1" count="3" user="Analyst">'
        f'<inputCells r="E54" val="69849" numFmtId="{unit_fmt_id}"/>'
        f'<inputCells r="E60" val="48810" numFmtId="{unit_fmt_id}"/>'
        f'<inputCells r="E61" val="999"/>'
        f"</scenario>"
        f"</scenarios>"
    ).encode("utf-8")
    items["xl/worksheets/sheet1.xml"] = items["xl/worksheets/sheet1.xml"].replace(
        b"</sheetData>", b"</sheetData>" + scen_xml
    )
    with zipfile.ZipFile(src_xlsx, "w", zipfile.ZIP_DEFLATED) as zout:
        for k, v in items.items():
            zout.writestr(k, v)

    excel = ExcelController()

    # 2. inspect_workbook(file_path=...) loads cleanly despite blank <inputCells r="E62"/> and reports scenario_count + scenarios
    insp_disk = await excel.inspect_workbook(file_path=str(src_xlsx), sections=["sheet_meta", "scenarios"])
    sh_d = insp_disk["sheets"][0]
    assert sh_d["scenario_count"] == 2
    assert sh_d["scenarios"]["current_scenario"] == "Base Scenario"
    assert sh_d["scenarios"]["scenarios"][0]["cells"] == {"E54": 62491, "E60": 41888, "E62": None}

    # 3. open_workbook -> add new tab with extra custom styles + rename + reorder -> save_workbook preserves exact formatCode -> numFmtId mapping & ECMA-376 order
    op = await excel.open_workbook(str(src_xlsx))
    wid = op["workbook_id"]
    out_rt = tmp_path / "Roundtrip_Scenarios.xlsx"
    try:
        await excel.add_worksheet(wid, "Audit_Log")
        # Introduce new custom number formats that force openpyxl to renumber styles.xml numFmtIds!
        await excel.batch_format_workbook(
            wid,
            operations=[
                {"sheet_name": "Audit_Log", "range": "A1:A3", "number_format": '"$"#,##0.000'},
                {"sheet_name": "Audit_Log", "range": "B1:B3", "number_format": "0.000%"},
                {"sheet_order": ["Audit_Log", "Assumptions"], "active_sheet": "Audit_Log"},
            ],
        )
        await excel.rename_worksheet(wid, "Assumptions", "Drivers")
        await excel.save_workbook(wid, str(out_rt))

        # Verify in-memory inspect_workbook(sections=['scenarios']) tracks renamed sheet
        insp_mem = await excel.inspect_workbook(workbook_id=wid, sections=["scenarios"])
        by_sh = {s["sheet_name"]: s for s in insp_mem["sheets"]}
        assert by_sh["Drivers"]["scenario_count"] == 2
        assert "scenario_count" not in by_sh["Audit_Log"]

        # 4. CRUD (create Bearish, update Base comment, delete Bearish) + native apply_scenario("Bullish Scenario")
        crud_res = await excel.batch_format_workbook(
            wid,
            operations=[
                {
                    "sheet_name": "Drivers",
                    "scenarios": [
                        {"name": "Bearish Scenario", "cells": {"E54": 55133, "E60": 34966}, "user": "CFO"},
                        {"name": "Base Scenario", "comment": "Updated baseline"},
                    ],
                    "apply_scenario": "Bullish Scenario",
                }
            ],
        )
        sh_crud = crud_res["sheets"][0]
        assert sh_crud["scenarios_updated"] == 2
        assert sh_crud["scenario_applied"] == "Bullish Scenario"
        ws_drv = excel.active_workbooks[wid]["workbook_object"]["Drivers"]
        assert ws_drv["E54"].value == 69849
        assert ws_drv["E60"].value == 48810
        assert ws_drv["E61"].value == 999  # Native Excel Show overwrites formula cell directly
        assert "#,##0" in ws_drv["E54"].number_format

        del_res = await excel.batch_format_workbook(
            wid,
            operations=[{"sheet_name": "Drivers", "scenarios": [{"name": "Bearish Scenario", "delete": True}]}],
        )
        assert del_res["sheets"][0]["scenarios_deleted"] == 1
        out_crud = tmp_path / "After_CRUD.xlsx"
        await excel.save_workbook(wid, str(out_crud))

        # Deleting index 0 while current=1 shifts current/show to 0 (staying pinned on 'Bullish Scenario')
        await excel.batch_format_workbook(
            wid,
            operations=[{"sheet_name": "Drivers", "scenarios": [{"name": "Base Scenario", "delete": True}]}],
        )
        insp_after_del0 = await excel.inspect_workbook(workbook_id=wid, sections=["scenarios"])
        drv_after = {s["sheet_name"]: s for s in insp_after_del0["sheets"]}["Drivers"]["scenarios"]
        assert drv_after["current_index"] == 0 and drv_after["current_scenario"] == "Bullish Scenario"

        # NaN/Inf and single-quote formula sanitization in scenarios
        await excel.batch_format_workbook(
            wid,
            operations=[
                {
                    "sheet_name": "Drivers",
                    "scenarios": [
                        {
                            "name": "Edge Case",
                            "cells": {"E54": float("nan"), "E61": "=IF(E54>0,'Yes','No')"},
                        }
                    ],
                    "apply_scenario": "Edge Case",
                }
            ],
        )
        assert ws_drv["E54"].value is None
        assert ws_drv["E61"].value == '=IF(E54>0,"Yes","No")'
    finally:
        await excel.close_workbook(wid)

    # audit_workbook_formulas(file_path=...) also handles blank <inputCells r="E62"/> cleanly
    aud_blank = await excel.audit_workbook_formulas(file_path=str(src_xlsx))
    assert aud_blank["status"] == "success"

    # Verify round-tripped XML: format_code preserved, valid ECMA-376 order (<scenarios> after <sheetData> and before <pageMargins>)
    rt_map, _ = extract_workbook_scenarios_from_zip(out_rt)
    assert "Drivers" in rt_map
    base_ics = {ic["r"]: ic for ic in rt_map["Drivers"]["scenarios"][0]["input_cells"]}
    assert base_ics["E54"]["format_code"] == '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)'
    assert base_ics["E62"]["val"] == ""
    with zipfile.ZipFile(out_rt, "r") as zrt:
        s2_root = ET.fromstring(zrt.read("xl/worksheets/sheet2.xml"))
        tags = [c.tag.split("}")[-1] for c in s2_root]
        assert "scenarios" in tags
        assert tags.index("sheetData") < tags.index("scenarios")
        if "pageMargins" in tags:
            assert tags.index("scenarios") < tags.index("pageMargins")

    # Verify out_crud persisted current=1 / show=1 (Bullish Scenario) and updated Base comment
    crud_map, _ = extract_workbook_scenarios_from_zip(out_crud)
    assert crud_map["Drivers"]["current"] == 1
    assert crud_map["Drivers"]["show"] == 1
    assert len(crud_map["Drivers"]["scenarios"]) == 2
    assert crud_map["Drivers"]["scenarios"][0]["comment"] == "Updated baseline"

    # 5. Cross-file restore via copy_scenarios_from into a brand-new workbook with zero scenarios
    #    Also verify non-Office extension is rejected and source current/show=1 is preserved!
    bad_zip = tmp_path / "not_office.zip"
    bad_zip.write_bytes(b"PK")
    fresh = await excel.create_workbook(title="RestoredTarget", sheet_names=["Assumptions"])
    wid_f = fresh["workbook_id"]
    out_restored = tmp_path / "Restored_From_Backup.xlsx"
    try:
        with pytest.raises(ValueError, match="extensions"):
            await excel.batch_format_workbook(
                wid_f,
                operations=[
                    {"sheet_name": "Assumptions", "copy_scenarios_from": {"source_file": str(bad_zip), "source_sheet": "Assumptions"}}
                ],
            )
        rest_res = await excel.batch_format_workbook(
            wid_f,
            operations=[
                {
                    "sheet_name": "Assumptions",
                    "copy_scenarios_from": {
                        "source_file": str(out_crud),
                        "source_sheet": "Drivers",
                    },
                }
            ],
        )
        assert rest_res["sheets"][0]["scenarios_restored"] == 2
        await excel.save_workbook(wid_f, str(out_restored))
    finally:
        await excel.close_workbook(wid_f)

    rest_map, _ = extract_workbook_scenarios_from_zip(out_restored)
    assert len(rest_map["Assumptions"]["scenarios"]) == 2
    assert rest_map["Assumptions"]["current"] == 1 and rest_map["Assumptions"]["show"] == 1
    r_e54 = {ic["r"]: ic for ic in rest_map["Assumptions"]["scenarios"][0]["input_cells"]}["E54"]
    assert r_e54["val"] == "62491"
    # Even though fresh workbook had self-closing <numFmts count="0"/>, xl/styles.xml must have EXACTLY ONE <numFmts> element!
    assert r_e54["format_code"] == '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)'
    with zipfile.ZipFile(out_restored, "r") as zrest:
        st_rest = ET.fromstring(zrest.read("xl/styles.xml"))
        assert len(st_rest.findall(".//m:numFmts", ns_m)) == 1


@pytest.mark.asyncio
async def test_excel_create_chart_stacked_horizontal_doughnut_scatter_and_styling(tmp_path):
    """Regression: Excel stacked charts set overlap=100, bar_clustered uses horizontal 'bar', doughnut uses DoughnutChart, scatter uses XY Series."""
    import openpyxl

    excel = ExcelController()
    wb = await excel.create_workbook(title="Charts", sheet_names=["Data"], include_title_header=False)
    wid = wb["workbook_id"]
    try:
        await excel.batch_write_ranges(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Data",
                    "range": "A1:C4",
                    "data": [
                        ["Quarter", "Revenue", "EBITDA"],
                        ["Q1", 100, 22],
                        ["Q2", 120, 28],
                        ["Q3", 145, 36],
                    ],
                },
                {
                    "sheet_name": "Data",
                    "range": "A6:B9",
                    "data": [
                        ["X", "Y"],
                        [10, 25],
                        [20, 42],
                        [30, 61],
                    ],
                },
            ],
        )
        c_stk = await excel.create_chart(wid, "Data", "column_stacked", "A1:C4", "Stacked Rev/EBITDA", "E1")
        assert c_stk["theme"] == "executive_petrol"
        c_bar = await excel.create_chart(wid, "Data", "bar_clustered", "A1:C4", "Horizontal Bar", "E16", theme="bcg_teal")
        assert c_bar["theme"] == "bcg_teal"
        await excel.create_chart(wid, "Data", "doughnut", "A1:B4", "Mix", "N1")
        await excel.create_chart(wid, "Data", "scatter", "A6:B9", "XY Correlation", "N16")
        await excel.create_chart(wid, "Data", "area_stacked", "A1:C4", "Stacked Area", "W1")
        await excel.create_chart(wid, "Data", "line_markers", "A1:B4", "Line Markers", "W16")

        out = tmp_path / "excel_charts_verified.xlsx"
        await excel.save_workbook(wid, str(out))
    finally:
        await excel.close_workbook(wid)

    loaded = openpyxl.load_workbook(str(out))
    charts = loaded["Data"]._charts
    assert len(charts) == 6
    assert charts[0].grouping == "stacked" and charts[0].overlap == 100
    assert charts[0].series[0].graphicalProperties.solidFill.srgbClr == "005F74"
    assert charts[0].series[1].graphicalProperties.solidFill.srgbClr == "8A7F70"
    assert charts[1].type == "bar" and charts[1].series[0].graphicalProperties.solidFill.srgbClr == "004B3E"
    assert charts[2].__class__.__name__ == "DoughnutChart"
    assert [dp.graphicalProperties.solidFill.srgbClr for dp in charts[2].series[0].data_points] == ["005F74", "8A7F70", "0284A0"]
    assert charts[3].__class__.__name__ == "ScatterChart" and len(charts[3].series) == 1
    assert charts[3].series[0].marker.symbol == "circle" and charts[3].series[0].graphicalProperties.line.noFill is True
    assert charts[4].__class__.__name__ == "AreaChart" and charts[4].grouping == "stacked"
    assert charts[5].__class__.__name__ == "LineChart" and charts[5].series[0].marker.symbol == "circle"


@pytest.mark.asyncio
async def test_excel_chart_custom_palette_sizing_axes_and_combo_ooxml(tmp_path):
    """Verify custom hex palette, inch sizing, axis controls, data labels, and Mac-safe combo secondary-axis OOXML."""
    import xml.etree.ElementTree as ET
    import zipfile

    excel = ExcelController()
    wb_res = await excel.create_workbook(sheet_name="Data")
    wid = wb_res["workbook_id"]
    try:
        await excel.batch_write_ranges(
            wid,
            [
                {
                    "sheet_name": "Data",
                    "start_cell": "A1",
                    "data": [
                        ["Quarter", "Revenue", "EBITDA", "Margin"],
                        ["Q1", 120, 36, 0.30],
                        ["Q2", 150, 48, 0.32],
                        ["Q3", 180, 63, 0.35],
                    ],
                },
            ],
        )
        c1 = await excel.create_chart(
            wid,
            "Data",
            "column",
            "A1:C4",
            chart_title="Revenue vs EBITDA",
            position="F2",
            colors=["#004E89", "#D9EAF7"],
            width=8.5,
            height=4.5,
            x_axis_title="Quarter",
            y_axis_title="USD ($M)",
            y_axis_format="$#,##0",
            y_axis_min=0,
            y_axis_max=250,
            legend_position="t",
            show_data_labels=True,
            data_label_format="$#,##0",
        )
        assert c1["status"] == "success"
        assert c1["chart_id"] == "Data!chart_1"
        assert c1["colors"] == ["#004E89", "#D9EAF7"]
        assert c1["width_in"] == 8.5 and c1["height_in"] == 4.5
        assert c1["has_secondary_axis"] is False

        c2 = await excel.create_chart(
            wid,
            "Data",
            "column",
            "A1:B4",
            chart_title="Revenue & Margin Combo",
            position="F26",
            colors=["#004E89", "#C67B30"],
            width=9.0,
            height=5.0,
            x_axis_title="Quarter",
            y_axis_title="Revenue ($M)",
            secondary_data_range="D1:D4",
            secondary_chart_type="line_markers",
            secondary_y_axis_title="Margin (%)",
            secondary_y_axis_format="0.0%",
            secondary_y_axis_min=0.0,
            secondary_y_axis_max=0.5,
        )
        assert c2["status"] == "success"
        assert c2["chart_id"] == "Data!chart_2"
        assert c2["has_secondary_axis"] is True

        # Negative validation checks
        with pytest.raises(ValueError, match="Invalid hex color"):
            await excel.create_chart(wid, "Data", "column", "A1:B4", colors=["not-a-hex"])
        with pytest.raises(ValueError, match="out of range"):
            await excel.create_chart(wid, "Data", "column", "A1:B4", width=0.5)
        with pytest.raises(ValueError, match="vertical column, line, or area"):
            await excel.create_chart(wid, "Data", "bar_clustered", "A1:B4", secondary_data_range="D1:D4")

        out = tmp_path / "excel_combo_custom.xlsx"
        await excel.save_workbook(wid, str(out))
    finally:
        await excel.close_workbook(wid)

    # Verify raw OOXML inside saved ZIP for Mac Excel conformance
    with zipfile.ZipFile(out, "r") as zf:
        chart1_xml = zf.read("xl/charts/chart1.xml").decode("utf-8")
        chart2_xml = zf.read("xl/charts/chart2.xml").decode("utf-8")
        drawing_xml = zf.read("xl/drawings/drawing1.xml").decode("utf-8")

    assert 'val="004E89"' in chart1_xml
    assert 'val="D9EAF7"' in chart1_xml
    assert 'formatCode="$#,##0"' in chart1_xml
    assert "USD ($M)" in chart1_xml
    assert "Quarter" in chart1_xml
    assert "<dLbls>" in chart1_xml or ":dLbls" in chart1_xml

    # Check EMU dimensions for 8.5 x 4.5 in (tolerance 20000 EMU due to cm round-trip)
    d_root = ET.fromstring(drawing_xml)
    xdr_ns = {"xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"}
    exts = d_root.findall(".//xdr:oneCellAnchor/xdr:ext", xdr_ns)
    assert len(exts) == 2
    assert abs(int(exts[0].attrib["cx"]) - int(8.5 * 914400)) < 25000
    assert abs(int(exts[0].attrib["cy"]) - int(4.5 * 914400)) < 25000

    # Check combo chart Mac Excel OOXML invariants: 2 valAx, secondary axId=200, axPos='r', crosses='max'
    c2_root = ET.fromstring(chart2_xml)
    c_ns = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
    val_axes = c2_root.findall(".//c:plotArea/c:valAx", c_ns)
    cat_axes = c2_root.findall(".//c:plotArea/c:catAx", c_ns)
    assert len(val_axes) == 2
    assert len(cat_axes) >= 1
    cat_ax_id = cat_axes[0].find("c:axId", c_ns).attrib["val"]
    sec_axes = [ax for ax in val_axes if ax.find("c:axId", c_ns).attrib["val"] == "200"]
    assert len(sec_axes) == 1
    assert sec_axes[0].find("c:axPos", c_ns).attrib["val"] == "r"
    assert sec_axes[0].find("c:crosses", c_ns).attrib["val"] == "max"
    assert sec_axes[0].find("c:crossAx", c_ns).attrib["val"] == cat_ax_id
    prim_axes = [ax for ax in val_axes if ax.find("c:axId", c_ns).attrib["val"] != "200"]
    assert prim_axes[0].find("c:axPos", c_ns).attrib["val"] == "l"
    assert prim_axes[0].find("c:crosses", c_ns).attrib["val"] == "autoZero"
    assert 'val="004E89"' in chart2_xml
    assert 'val="C67B30"' in chart2_xml
    assert 'val="circle"' in chart2_xml

    # Run automated OOXML chart collision & layout audit (must report 0 issues)
    from charts.design_system import audit_chart_xml_layout, audit_ooxml_package_charts

    audit_res = audit_ooxml_package_charts(out)
    assert audit_res["status"] == "ok", f"Unexpected chart layout collisions: {audit_res['issues']}"
    assert audit_res["charts_checked"] == 2

    # Negative test: collision checker must catch omitted axis-title overlay and swapped combo crosses
    bad_xml = chart2_xml.replace('<overlay val="0" />', "").replace('<overlay val="0"/>', "").replace(
        '<c:overlay val="0"/>', ""
    )
    bad_issues = audit_chart_xml_layout(bad_xml.encode("utf-8"), "bad_chart.xml")
    assert any("missing <c:overlay val='0'/>" in msg for msg in bad_issues)


@pytest.mark.asyncio
async def test_excel_chart_list_inspect_update_delete_roundtrip(tmp_path):
    """Verify list, inspect, in-place update (including resizing a reloaded OneCellAnchor chart), and delete."""
    excel = ExcelController()
    wb_res = await excel.create_workbook(sheet_name="Summary")
    wid = wb_res["workbook_id"]
    first_path = tmp_path / "charts_v1.xlsx"
    second_path = tmp_path / "charts_v2.xlsx"
    third_path = tmp_path / "charts_v3.xlsx"
    try:
        await excel.batch_write_ranges(
            wid,
            [
                {
                    "sheet_name": "Summary",
                    "start_cell": "A1",
                    "data": [
                        ["Year", "Sales", "Cost"],
                        ["FY2024", 100, 60],
                        ["FY2025", 130, 75],
                        ["FY2026", 165, 90],
                    ],
                },
            ],
        )
        await excel.create_chart(wid, "Summary", "column", "A1:C4", chart_title="Initial Chart", position="E2")
        await excel.create_chart(wid, "Summary", "line", "A1:B4", chart_title="Trend Chart", position="E20")
        await excel.save_workbook(wid, str(first_path))
    finally:
        await excel.close_workbook(wid)

    # Reopen from disk so chart.anchor is an openpyxl _AnchorBase object
    open_res = await excel.open_workbook(str(first_path))
    wid2 = open_res["workbook_id"]
    try:
        listed = await excel.list_charts(wid2)
        assert listed["chart_count"] == 2
        assert [c["chart_id"] for c in listed["charts"]] == ["Summary!chart_1", "Summary!chart_2"]
        assert listed["charts"][0]["title"] == "Initial Chart"

        # Ambiguous selector when 2 charts exist must raise actionable error
        with pytest.raises(ValueError, match="Ambiguous chart selector"):
            await excel.inspect_chart(wid2)

        insp = await excel.inspect_chart(wid2, chart_id="Summary!chart_1")
        assert insp["title"] == "Initial Chart"
        assert insp["position"] == "E2"
        assert len(insp["series"]) == 2

        upd = await excel.update_chart(
            wid2,
            chart_id="Summary!chart_1",
            chart_title="Updated Brand Chart",
            position="G4",
            width=10.0,
            height=5.5,
            colors=["#1B7F5C", "#D96B27"],
            x_axis_title="Fiscal Year",
            y_axis_title="Amount ($M)",
            y_axis_format="$#,##0",
            legend_position="r",
            show_data_labels=True,
        )
        assert upd["status"] == "success"
        assert upd["position"] == "G4"
        assert upd["width_in"] == 10.0 and upd["height_in"] == 5.5
        assert upd["colors"] == ["#1B7F5C", "#D96B27"]

        await excel.save_workbook(wid2, str(second_path))
    finally:
        await excel.close_workbook(wid2)

    # Reload v2 to verify resized/repositioned/recolored chart persisted cleanly
    open_res2 = await excel.open_workbook(str(second_path))
    wid3 = open_res2["workbook_id"]
    try:
        insp2 = await excel.inspect_chart(wid3, chart_id="Summary!chart_1")
        assert insp2["title"] == "Updated Brand Chart"
        assert insp2["position"] == "G4"
        assert abs(insp2["width_in"] - 10.0) <= 0.05
        assert abs(insp2["height_in"] - 5.5) <= 0.05
        assert insp2["x_axis"]["title"] == "Fiscal Year"
        assert insp2["y_axis"]["title"] == "Amount ($M)"
        assert insp2["y_axis"]["number_format"] == "$#,##0"
        assert insp2["legend_position"] == "r"
        assert insp2["show_data_labels"] is True
        assert [s["color"] for s in insp2["series"]] == ["#1B7F5C", "#D96B27"]

        # Delete first chart and save v3
        del_res = await excel.delete_chart(wid3, chart_id="Summary!chart_1")
        assert del_res["status"] == "success"
        assert del_res["deleted_chart_id"] == "Summary!chart_1"
        assert del_res["remaining_charts_on_sheet"] == 1
        await excel.save_workbook(wid3, str(third_path))
    finally:
        await excel.close_workbook(wid3)

    import openpyxl
    from charts.design_system import audit_ooxml_package_charts

    assert audit_ooxml_package_charts(second_path)["status"] == "ok"
    reloaded_final = openpyxl.load_workbook(str(third_path))
    assert len(reloaded_final["Summary"]._charts) == 1


@pytest.mark.asyncio
async def test_excel_chart_formula_categories_autodetect_cached_and_direct_refs(tmp_path):
    """Formula-linked string categories (=A31..=A38 and cached data_only formulas) must bind as categories, not Series 1."""
    import xml.etree.ElementTree as ET
    import zipfile

    excel = ExcelController()
    wb_res = await excel.create_workbook(sheet_name="Sensitivity Analysis")
    wid = wb_res["workbook_id"]
    uncached_out = tmp_path / "tornado_direct_ref.xlsx"
    cached_seed = tmp_path / "tornado_cached_seed.xlsx"
    cached_out = tmp_path / "tornado_cached_out.xlsx"
    try:
        scenarios = [
            ["CapEx -10%", -12.5],
            ["CapEx +10%", 11.8],
            ["Price -5%", -18.2],
            ["Price +5%", 18.4],
            ["Volume -5%", -9.1],
            ["Volume +5%", 9.3],
            ["WACC -1%", 14.0],
            ["WACC +1%", -13.2],
        ]
        # Source table in A31:B38
        await excel.batch_write_ranges(
            wid,
            [
                {
                    "sheet_name": "Sensitivity Analysis",
                    "start_cell": "A31",
                    "data": scenarios,
                },
                {
                    "sheet_name": "Sensitivity Analysis",
                    "start_cell": "I7",
                    "data": [["Scenario", "NPV Impact"]]
                    + [[f"=A{31 + i}", f"=B{31 + i}*1"] for i in range(len(scenarios))],
                },
            ],
        )
        # 1. Direct =A31..=A38 formula refs on an uncached workbook
        res = await excel.create_chart(
            wid,
            "Sensitivity Analysis",
            "bar_clustered",
            "I7:J15",
            chart_title="NPV Tornado",
            position="I17",
        )
        assert res["status"] == "success"
        insp = await excel.inspect_chart(wid, chart_id=res["chart_id"])
        assert len(insp["series"]) == 1
        assert "$J$8:$J$15" in (insp["series"][0]["values_ref"] or "")
        assert "$I$8:$I$15" in (insp["series"][0]["categories_ref"] or "")
        await excel.save_workbook(wid, str(uncached_out))

        # 2. Seed a clean workbook with non-simple formulas (=INDEX(...)) for cached data_only test
        await excel.batch_write_ranges(
            wid,
            [
                {
                    "sheet_name": "Sensitivity Analysis",
                    "start_cell": "L7",
                    "data": [["Scenario", "Delta"]]
                    + [[f"=INDEX($A$31:$A$38,{i + 1})", f"=B{31 + i}*2"] for i in range(len(scenarios))],
                },
            ],
        )
        await excel.save_workbook(wid, str(cached_seed))
    finally:
        await excel.close_workbook(wid)

    # Inject cached string values (<v>...) into L8:L15 inside cached_seed XML to simulate Excel recalc
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns_main)
    cached_recalc = tmp_path / "tornado_cached_recalc.xlsx"
    with zipfile.ZipFile(cached_seed, "r") as zin, zipfile.ZipFile(cached_recalc, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                root = ET.fromstring(raw)
                for i, (label, _) in enumerate(scenarios):
                    coord = f"L{8 + i}"
                    for c_el in root.findall(f".//{{{ns_main}}}c[@r='{coord}']"):
                        c_el.set("t", "str")
                        v_el = c_el.find(f"{{{ns_main}}}v")
                        if v_el is None:
                            v_el = ET.SubElement(c_el, f"{{{ns_main}}}v")
                        v_el.text = label
                raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, raw)

    open_res = await excel.open_workbook(str(cached_recalc))
    wid2 = open_res["workbook_id"]
    try:
        res_cached = await excel.create_chart(
            wid2,
            "Sensitivity Analysis",
            "bar_clustered",
            "L7:M15",
            chart_title="Cached Formula Categories",
            position="N17",
        )
        assert res_cached["status"] == "success"
        insp_cached = await excel.inspect_chart(wid2, chart_id=res_cached["chart_id"])
        assert len(insp_cached["series"]) == 1
        assert "$M$8:$M$15" in (insp_cached["series"][0]["values_ref"] or "")
        assert "$L$8:$L$15" in (insp_cached["series"][0]["categories_ref"] or "")
        await excel.save_workbook(wid2, str(cached_out))
    finally:
        await excel.close_workbook(wid2)

    from charts.design_system import audit_ooxml_package_charts

    assert audit_ooxml_package_charts(uncached_out)["status"] == "ok"
    assert audit_ooxml_package_charts(cached_out)["status"] == "ok"


@pytest.mark.asyncio
async def test_excel_chart_explicit_categories_range_non_adjacent_and_smooth_override(tmp_path):
    """Verify explicit categories_range on non-adjacent ranges (create, rebuild, in-place) and line_markers smooth default + override."""
    import xml.etree.ElementTree as ET
    import zipfile

    excel = ExcelController()
    wb_res = await excel.create_workbook(sheet_name="S-Curves")
    wid = wb_res["workbook_id"]
    out_path = tmp_path / "scurves_non_adjacent.xlsx"
    try:
        rows = [["Month", "IgnoreB", "IgnoreC", "Plant Cum %"]]
        for m in range(1, 18):
            rows.append([f"M{m}", m * 10, m * 100, round(m / 17.0, 4)])
        await excel.batch_write_ranges(
            wid,
            [{"sheet_name": "S-Curves", "start_cell": "A15", "data": rows}],
        )

        # 1. Create non-adjacent line_markers (smooth by default)
        c1 = await excel.create_chart(
            wid,
            "S-Curves",
            "line_markers",
            "D15:D32",
            categories_range="A16:A32",
            chart_title="Plant S-Curve",
            position="F2",
        )
        assert c1["status"] == "success"
        assert c1["categories_range"] == "A16:A32"
        insp1 = await excel.inspect_chart(wid, chart_id=c1["chart_id"])
        assert len(insp1["series"]) == 1
        assert "$D$16:$D$32" in (insp1["series"][0]["values_ref"] or "")
        assert "$A$16:$A$32" in (insp1["series"][0]["categories_ref"] or "")

        # 2. Create non-adjacent line_markers with smooth=False override
        c2 = await excel.create_chart(
            wid,
            "S-Curves",
            "line_markers",
            "D15:D32",
            categories_range="A16:A32",
            smooth=False,
            chart_title="Plant S-Curve Straight",
            position="F22",
        )
        assert c2["status"] == "success"

        # 3. Create plain line chart on D15:D32, then update categories_range in-place, then rebuild to line_markers
        c3 = await excel.create_chart(
            wid,
            "S-Curves",
            "line",
            "D15:D32",
            chart_title="Satellite S-Curve",
            position="O2",
        )
        upd_inplace = await excel.update_chart(
            wid,
            chart_id=c3["chart_id"],
            categories_range="A16:A32",
            smooth=True,
        )
        assert upd_inplace["status"] == "success"
        assert upd_inplace["categories_range"] == "A16:A32"
        insp3_ip = await excel.inspect_chart(wid, chart_id=c3["chart_id"])
        assert "$A$16:$A$32" in (insp3_ip["series"][0]["categories_ref"] or "")

        upd_rebuild = await excel.update_chart(
            wid,
            chart_id=c3["chart_id"],
            chart_type="line_markers",
            data_range="D15:D32",
            categories_range="A16:A32",
        )
        assert upd_rebuild["status"] == "success"
        assert upd_rebuild["categories_range"] == "A16:A32"
        insp3_rb = await excel.inspect_chart(wid, chart_id=c3["chart_id"])
        assert len(insp3_rb["series"]) == 1
        assert "$D$16:$D$32" in (insp3_rb["series"][0]["values_ref"] or "")
        assert "$A$16:$A$32" in (insp3_rb["series"][0]["categories_ref"] or "")

        # 4. Negative validation: 2D categories_range must fail cleanly
        with pytest.raises(ValueError, match="1D range"):
            await excel.create_chart(
                wid,
                "S-Curves",
                "line_markers",
                "D15:D32",
                categories_range="A16:B32",
            )

        await excel.save_workbook(wid, str(out_path))
    finally:
        await excel.close_workbook(wid)

    c_ns = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
    with zipfile.ZipFile(out_path, "r") as zf:
        ch1 = ET.fromstring(zf.read("xl/charts/chart1.xml"))
        ch2 = ET.fromstring(zf.read("xl/charts/chart2.xml"))
        ch3 = ET.fromstring(zf.read("xl/charts/chart3.xml"))

    # chart1 & chart3: line_markers default smooth=True + circle marker
    for ch_root in (ch1, ch3):
        smooth_el = ch_root.find(".//c:ser/c:smooth", c_ns)
        assert smooth_el is not None and smooth_el.attrib.get("val") in ("1", "true")
        marker_el = ch_root.find(".//c:ser/c:marker/c:symbol", c_ns)
        assert marker_el is not None and marker_el.attrib.get("val") == "circle"

    # chart2: line_markers with smooth=False + circle marker
    smooth2_el = ch2.find(".//c:ser/c:smooth", c_ns)
    assert smooth2_el is None or smooth2_el.attrib.get("val") in ("0", "false")
    marker2_el = ch2.find(".//c:ser/c:marker/c:symbol", c_ns)
    assert marker2_el is not None and marker2_el.attrib.get("val") == "circle"

    from charts.design_system import audit_ooxml_package_charts

    assert audit_ooxml_package_charts(out_path)["status"] == "ok"















