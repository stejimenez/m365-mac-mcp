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





