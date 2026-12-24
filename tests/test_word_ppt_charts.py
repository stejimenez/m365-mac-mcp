"""Comprehensive tests for independent Word and PowerPoint native chart suites, Excel linking, design system, and CHARTS role gating."""

from __future__ import annotations

import ast
import os
import subprocess
import sys
import zipfile
from pathlib import Path
from unittest.mock import AsyncMock

import openpyxl
import pytest

REPO_ROOT = Path(__file__).resolve().parents[1]
SRC_DIR = REPO_ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from controllers.powerpoint_controller import PowerPointController  # noqa: E402
from controllers.word_controller import WordController  # noqa: E402
from integrations.applescript.base import FocusCollisionError  # noqa: E402

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX_NS = "http://schemas.microsoft.com/office/drawing/2014/chartex"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _make_sample_excel(path: Path, rev_values=(120.0, 145.0, 178.0), with_uncached_formula: bool = False) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append(["Period", "Revenue ($M)", "EBITDA Margin"])
    for lbl, rev, mgn in zip(["FY23", "FY24", "FY25"], rev_values, [0.21, 0.23, 0.26]):
        ws.append([lbl, rev, mgn])
    for r in range(2, 5):
        ws.cell(r, 2).number_format = "$#,##0.0"
        ws.cell(r, 3).number_format = "0.0%"
    if with_uncached_formula:
        ws.cell(4, 2).value = "=SUM(B2:B3)"
    wb.save(str(path))
    wb.close()
    return path


def test_word_and_ppt_chart_modules_are_strictly_independent():
    """Word chart adapter must never import pptx/ppt_charts; PPT adapter must never import docx/word_charts."""
    word_ast = ast.parse((SRC_DIR / "charts" / "word_charts.py").read_text(encoding="utf-8"))
    ppt_ast = ast.parse((SRC_DIR / "charts" / "ppt_charts.py").read_text(encoding="utf-8"))

    word_imports = {
        node.module or ""
        for node in ast.walk(word_ast)
        if isinstance(node, ast.ImportFrom)
    } | {
        alias.name
        for node in ast.walk(word_ast)
        if isinstance(node, ast.Import)
        for alias in node.names
    }
    ppt_imports = {
        node.module or ""
        for node in ast.walk(ppt_ast)
        if isinstance(node, ast.ImportFrom)
    } | {
        alias.name
        for node in ast.walk(ppt_ast)
        if isinstance(node, ast.Import)
        for alias in node.names
    }

    assert not any("pptx" in m or "ppt_charts" in m for m in word_imports)
    assert not any("docx" in m or "word_charts" in m for m in ppt_imports)


@pytest.mark.parametrize(
    "profile,expect_word_charts,expect_ppt_charts",
    [
        ("COMPACT", False, False),
        ("WORD", False, False),
        ("POWERPOINT", False, False),
        ("WORD,POWERPOINT", False, False),
        ("WORD,CHARTS", True, False),
        ("POWERPOINT,CHARTS", False, True),
        ("WORD,POWERPOINT,CHARTS", True, True),
        ("FULL", True, True),
    ],
)
def test_charts_role_profile_gating_and_deprecation(profile, expect_word_charts, expect_ppt_charts):
    env = dict(os.environ)
    env["M365_MCP_PROFILE"] = profile
    env["M365_MCP_MODE"] = "standard"
    code = (
        f"import json, sys; sys.path.insert(0, {str(SRC_DIR)!r}); "
        "import m365_mac_mcp_server as s; print(json.dumps(s._REGISTERED_TOOL_NAMES))"
    )
    proc = subprocess.run([sys.executable, "-c", code], env=env, capture_output=True, text=True, check=True, timeout=30)
    import json

    tools = set(json.loads(proc.stdout.strip().splitlines()[-1]))
    assert "add_chart_to_slide" not in tools
    assert ("word_chart_create" in tools) == expect_word_charts
    assert ("word_chart_update" in tools) == expect_word_charts
    assert ("ppt_chart_create" in tools) == expect_ppt_charts
    assert ("ppt_chart_update" in tools) == expect_ppt_charts


@pytest.mark.asyncio
async def test_word_full_chart_taxonomy_and_lifecycle(tmp_path):
    wc = WordController()
    doc_id = (await wc.create_document(title="Executive Chart Showcase"))["document_id"]
    await wc.add_paragraph(document_id=doc_id, text="Intro paragraph")

    # 1. Classic column -> swap to horizontal bar -> switch row/column -> filter -> axes -> style -> cross-tier swap to waterfall
    c1 = await wc.create_chart(
        document_id=doc_id,
        chart_type="column_clustered",
        title="Revenue Accelerated 22% YoY",
        subtitle="USD Millions, FY23-FY25",
        source_footnote="Source: Audited 10-K",
        categories=["FY23", "FY24", "FY25"],
        series=[
            {"name": "North America", "values": [120, 145, 178]},
            {"name": "EMEA", "values": [65, 72, 86]},
        ],
        number_format="$#,##0",
        elements={"show_data_table": True, "trendline": {"type": "linear", "show_r_squared": True}},
        layout={"wrap_style": "square", "horizontal_align": "center", "keep_together": True},
        caption="Regional Revenue Trajectory",
    )
    assert c1["render_tier"] == "native_classic_ooxml"
    assert c1["theme"] == "executive_petrol"

    # Inspect data
    insp = await wc.chart_data(document_id=doc_id, action="inspect", chart_id=c1["chart_id"])
    assert insp["categories"] == ["FY23", "FY24", "FY25"]
    assert len(insp["series"]) == 2

    # Update: swap type + switch row/col + filter + axes + studio theme
    upd = await wc.update_chart(
        document_id=doc_id,
        chart_id=c1["chart_id"],
        chart_type="bar_clustered",
        switch_row_column=True,
        theme="mckinsey_blue",
        axes={"y": {"min": 0, "max": 220, "display_units": "millions", "title": "Revenue"}},
        filters={"hide_categories": ["EMEA"]},
        style={"highlight_series": ["FY25"]},
    )
    assert upd["chart_type"] == "bar_clustered"
    assert upd["switched_row_column"] is True

    # Cross-tier swap: classic bar -> native chartEx waterfall without losing data
    upd_cx = await wc.update_chart(document_id=doc_id, chart_id=c1["chart_id"], chart_type="waterfall")
    assert upd_cx["render_tier"] == "native_chartex_office"

    # 2. Additional Word chart families: Doughnut, Combo, Scatter+Bubble, Stock OHLC, Treemap, Sunburst, Funnel, Histogram, Box & Whisker, Pareto, KPI Card, Heatmap, and Static Fallbacks
    await wc.create_chart(
        document_id=doc_id,
        chart_type="doughnut",
        title="Revenue Mix",
        categories=["Cloud", "Licenses", "Services"],
        series=[{"name": "Share", "values": [58, 27, 15]}],
        number_format="0.0%",
        options={"hole_size": 65},
    )
    await wc.create_chart(
        document_id=doc_id,
        chart_type="stock_ohlc",
        title="Share Price Action",
        categories=["Mon", "Tue", "Wed"],
        series=[
            {"name": "Open", "values": [100, 104, 102]},
            {"name": "High", "values": [106, 108, 109]},
            {"name": "Low", "values": [98, 101, 100]},
            {"name": "Close", "values": [104, 102, 107]},
        ],
        number_format="$#,##0",
    )
    await wc.create_chart(
        document_id=doc_id,
        chart_type="treemap",
        title="Hierarchical Mix",
        categories=["US-SaaS", "US-HW", "EU-SaaS"],
        series=[{"name": "Rev", "values": [120, 45, 70]}],
        options={"hierarchy_levels": [["US", "US", "EU"], ["SaaS", "Hardware", "SaaS"]]},
    )
    await wc.create_chart(
        document_id=doc_id,
        chart_type="sunburst",
        title="Sunburst Segments",
        categories=["Core", "Growth", "Legacy"],
        series=[{"name": "Rev", "values": [80, 50, 20]}],
    )
    await wc.create_chart(
        document_id=doc_id,
        chart_type="funnel",
        title="Enterprise Pipeline",
        categories=["Leads", "Qualified", "Proposal", "Closed"],
        series=[{"name": "Deals", "values": [1000, 420, 180, 75]}],
    )
    await wc.create_chart(
        document_id=doc_id,
        chart_type="histogram",
        title="Deal Size Distribution",
        series=[{"name": "Deals", "values": [10, 15, 18, 22, 25, 29, 31, 45, 52, 60]}],
        options={"bin_count": 5},
    )
    await wc.create_chart(
        document_id=doc_id,
        chart_type="box_whisker",
        title="Margin Spread by Region",
        categories=["NA", "NA", "NA", "EU", "EU", "EU"],
        series=[{"name": "Margin", "values": [0.18, 0.22, 0.29, 0.14, 0.19, 0.24]}],
        number_format="0.0%",
    )
    await wc.create_chart(
        document_id=doc_id,
        chart_type="kpi_card",
        title="Q4 Executive KPIs",
        options={
            "cards": [
                {"label": "ARR", "value": "$412M", "delta": "+24.1% YoY", "delta_positive": True, "target": "vs. $390M Plan"},
                {"label": "EBITDA Margin", "value": "26.4%", "delta": "+180 bps", "delta_positive": True, "target": "Target 25.0%"},
            ]
        },
        source_footnote="Source: CFO Flash Report",
    )
    await wc.create_chart(
        document_id=doc_id,
        chart_type="heatmap",
        title="WACC vs Growth Sensitivity",
        categories=["2.0%", "2.5%", "3.0%"],
        series=[
            {"name": "8.0% WACC", "values": [142.5, 155.0, 170.2]},
            {"name": "9.0% WACC", "values": [121.0, 130.4, 141.1]},
        ],
    )
    c_sankey = await wc.create_chart(
        document_id=doc_id,
        chart_type="sankey",
        title="Revenue to Net Income Flow",
        subtitle="FY25 ($M)",
        source_footnote="Source: Management P&L",
        options={
            "flows": [
                {"source": "Revenue", "target": "Gross Profit", "value": 70},
                {"source": "Revenue", "target": "COGS", "value": 30},
                {"source": "Gross Profit", "target": "EBITDA", "value": 35},
                {"source": "Gross Profit", "target": "OpEx", "value": 35},
            ]
        },
    )
    assert c_sankey["render_tier"] == "static_fallback_only"

    # Fast-path static PNG export without needing Word AppleScript
    exp_png = tmp_path / "sankey_out.png"
    exp_res = await wc.export_chart_image(document_id=doc_id, chart_id=c_sankey["chart_id"], output_path=str(exp_png))
    assert exp_res["render_engine"] == "embedded_png"
    assert exp_png.exists() and exp_png.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"

    # List & Delete
    listed = await wc.list_charts(document_id=doc_id)
    assert listed["count"] == 11
    await wc.delete_chart(document_id=doc_id, chart_id=c_sankey["chart_id"])
    assert (await wc.list_charts(document_id=doc_id))["count"] == 10

    # Save .docx and verify OOXML package integrity
    out_docx = tmp_path / "word_charts.docx"
    await wc.save_document(document_id=doc_id, file_path=str(out_docx))
    with zipfile.ZipFile(out_docx, "r") as zf:
        names = set(zf.namelist())
        assert any(n.startswith("word/charts/chart") and not n.startswith("word/charts/chartEx") for n in names)
        assert any(n.startswith("word/charts/chartEx") for n in names)
        assert any(n.startswith("word/embeddings/Microsoft_Excel_Worksheet") for n in names)
        ct_xml = zf.read("[Content_Types].xml").decode("utf-8")
        assert "application/vnd.ms-office.chartex+xml" in ct_xml
        assert "application/vnd.openxmlformats-officedocument.drawingml.chart+xml" in ct_xml
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        assert "mc:AlternateContent" in doc_xml
        assert "SEQ Figure" in doc_xml


@pytest.mark.asyncio
async def test_ppt_full_chart_taxonomy_and_lifecycle(tmp_path):
    pc = PowerPointController()
    pres_id = (await pc.create_presentation(title="Board Deck"))["presentation_id"]
    s1 = (await pc.add_slide(presentation_id=pres_id, layout="Blank"))["slide_id"]

    # Classic lollipop + bullet + slope + step_line + scatter + bubble + pareto + revenue_bridge + violin + marimekko + network + bullet_gauge + sparkline_card
    c_main = await pc.create_chart(
        slide_id=s1,
        chart_type="column_clustered",
        title="EBITDA Grew 31% on Operating Leverage",
        subtitle="USD Millions",
        source_footnote="Source: Audited Financials",
        categories=["FY23", "FY24", "FY25"],
        series=[{"name": "EBITDA", "values": [42, 51, 67]}],
        number_format="$#,##0",
        layout={"preset": "full_body", "snap_to_grid": True, "lock_aspect_ratio": True},
    )
    assert c_main["render_tier"] == "native_classic_ooxml"

    # Edit data + swap type + change theme
    await pc.chart_data(
        presentation_id=pres_id,
        action="edit",
        chart_id=c_main["chart_id"],
        categories=["FY23", "FY24", "FY25"],
        series=[{"name": "EBITDA", "values": [44, 55, 72]}],
    )
    insp = await pc.chart_data(presentation_id=pres_id, action="inspect", chart_id=c_main["chart_id"])
    assert insp["series"][0]["values"] == [44, 55, 72]

    await pc.update_chart(
        presentation_id=pres_id,
        chart_id=c_main["chart_id"],
        chart_type="revenue_bridge",
        theme="bcg_teal",
        layout={"z_order": "front"},
    )

    for ctype, cats, ser, opts in [
        ("lollipop", ["A", "B", "C"], [{"name": "Score", "values": [82, 74, 65]}], {}),
        ("slope", ["2024", "2025"], [{"name": "Alpha", "values": [12, 19]}, {"name": "Beta", "values": [17, 14]}], {}),
        ("step_line", ["Q1", "Q2", "Q3"], [{"name": "Rate", "values": [4.5, 5.0, 4.75]}], {}),
        ("bubble", [], [{"name": "Portfolio", "x_values": [10, 20, 30], "y_values": [15, 25, 18], "sizes": [5, 12, 8]}], {}),
        ("pareto", ["Defect A", "Defect B", "Defect C"], [{"name": "Count", "values": [60, 25, 15]}], {}),
        ("violin", [], [{"name": "Plan A", "values": [10, 12, 14, 15, 18, 20]}, {"name": "Plan B", "values": [14, 16, 19, 21, 22, 26]}], {}),
        ("marimekko", ["NA", "EMEA"], [{"name": "Cloud", "values": [60, 30]}, {"name": "On-Prem", "values": [40, 20]}], {}),
        ("network", [], [], {"edges": [{"source": "HQ", "target": "NA", "weight": 3}, {"source": "HQ", "target": "EU", "weight": 2}]}),
        ("bullet_gauge", [], [], {"cards": [{"label": "Revenue Attainment", "value": "$118M", "delta": "94% of Plan", "actual_ratio": 0.94}]}),
        ("sparkline_card", ["Q1", "Q2", "Q3", "Q4"], [{"name": "FCF", "values": [12, 15, 14, 21]}], {"value_text": "$21M", "delta_text": "+50% QoQ"}),
    ]:
        sid = (await pc.add_slide(presentation_id=pres_id, layout="Blank"))["slide_id"]
        await pc.create_chart(slide_id=sid, chart_type=ctype, title=f"Test {ctype}", categories=cats, series=ser, options=opts)

    listed = await pc.list_charts(presentation_id=pres_id)
    assert listed["count"] == 11

    # Delete a chart and verify save succeeds cleanly
    del_id = listed["charts"][-1]["chart_id"]
    await pc.delete_chart(presentation_id=pres_id, chart_id=del_id)
    assert (await pc.list_charts(presentation_id=pres_id))["count"] == 10

    out_pptx = tmp_path / "ppt_charts.pptx"
    await pc.save_presentation(presentation_id=pres_id, file_path=str(out_pptx))
    with zipfile.ZipFile(out_pptx, "r") as zf:
        names = set(zf.namelist())
        assert any(n.startswith("ppt/charts/chart") and not n.startswith("ppt/charts/chartEx") for n in names)
        assert any(n.startswith("ppt/charts/chartEx") for n in names)
        assert any(n.startswith("ppt/charts/style") for n in names)
        assert any(n.startswith("ppt/charts/colors") for n in names)
        assert any(n.startswith("ppt/embeddings/Microsoft_Excel_Worksheet") for n in names)
        cx_name = sorted(n for n in names if n.startswith("ppt/charts/chartEx") and n.endswith(".xml"))[0]
        cx_xml = zf.read(cx_name).decode("utf-8")
        cx_rels = zf.read(cx_name.replace("charts/", "charts/_rels/") + ".rels").decode("utf-8")
        assert "<cx:extLst" not in cx_xml and "<cx:axisId" not in cx_xml
        assert "chartStyle" in cx_rels and "chartColorStyle" in cx_rels
        assert any('Requires="cx1"' in zf.read(n).decode("utf-8") for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml"))


@pytest.mark.asyncio
async def test_excel_first_linking_refresh_relink_break_and_afk_guard(tmp_path):
    xl_path = _make_sample_excel(tmp_path / "Model.xlsx", rev_values=(120.0, 145.0, 178.0))
    wc = WordController()
    doc_id = (await wc.create_document(title="Linked Memo"))["document_id"]

    # 1. Create linked_excel chart directly from Excel workbook
    c = await wc.create_chart(
        document_id=doc_id,
        chart_type="combo",
        data_mode="linked_excel",
        excel_link={"workbook_path": str(xl_path), "sheet_name": "Summary", "cell_range": "A1:C4", "native_office_link": True},
        title="Revenue & Margin from Model",
        source_footnote="Source: Model.xlsx",
    )
    assert c["data_mode"] == "linked_excel"
    assert c["link"]["workbook_path"] == str(xl_path.resolve())
    insp = await wc.chart_data(document_id=doc_id, action="inspect", chart_id=c["chart_id"])
    assert insp["series"][0]["values"] == [120.0, 145.0, 178.0]

    # 2. Update Excel workbook and refresh_links
    _make_sample_excel(xl_path, rev_values=(130.0, 160.0, 210.0))
    ref = await wc.chart_data(document_id=doc_id, action="refresh_links", chart_id=c["chart_id"])
    assert ref["refreshed_count"] == 1
    insp2 = await wc.chart_data(document_id=doc_id, action="inspect", chart_id=c["chart_id"])
    assert insp2["series"][0]["values"] == [130.0, 160.0, 210.0]

    # 3. Missing/moved source workbook gives actionable relink hint
    moved_path = tmp_path / "Model_Moved.xlsx"
    xl_path.rename(moved_path)
    with pytest.raises(FileNotFoundError, match="relink"):
        await wc.chart_data(document_id=doc_id, action="refresh_links", chart_id=c["chart_id"])

    # 4. Relink to moved path -> break_link
    rel = await wc.chart_data(
        document_id=doc_id,
        action="relink",
        chart_id=c["chart_id"],
        excel_link={"workbook_path": str(moved_path), "sheet_name": "Summary", "cell_range": "A1:C4"},
    )
    assert rel["link"]["workbook_path"] == str(moved_path.resolve())
    brk = await wc.chart_data(document_id=doc_id, action="break_link", chart_id=c["chart_id"])
    assert brk["data_mode"] == "embedded" and brk["link"] is None

    # 5. Uncached Excel formula triggers live Excel read (and propagates FocusCollisionError for AFK HARD STOP)
    uncached_xl = _make_sample_excel(tmp_path / "Uncached.xlsx", with_uncached_formula=True)
    wc.applescript.find_open_excel_workbook_by_path = AsyncMock(return_value=None)
    wc.applescript.open_excel_file = AsyncMock(
        side_effect=FocusCollisionError(
            "Excel active on another workbook",
            app_name="Microsoft Excel",
            active_document="Other.xlsx",
            target_document="Uncached.xlsx",
        )
    )
    with pytest.raises(FocusCollisionError):
        await wc.create_chart(
            document_id=doc_id,
            chart_type="column_clustered",
            data_mode="linked_excel",
            excel_link={"workbook_path": str(uncached_xl), "sheet_name": "Summary", "cell_range": "A1:B4"},
        )


@pytest.mark.asyncio
async def test_design_guardrails_and_formula_rejection():
    pc = PowerPointController()
    pres_id = (await pc.create_presentation(title="Guardrails"))["presentation_id"]
    sid = (await pc.add_slide(presentation_id=pres_id, layout="Blank"))["slide_id"]

    # Hard-reject raw Excel formula strings in numeric arrays
    with pytest.raises(ValueError, match="Formula string"):
        await pc.create_chart(
            slide_id=sid,
            chart_type="column_clustered",
            categories=["FY24", "FY25"],
            series=[{"name": "Rev", "values": [100, "=B2*1.2"]}],
        )

    # Hard-reject Pie >7 slices and negative Pie values
    with pytest.raises(ValueError, match="hard max is 7"):
        await pc.create_chart(
            slide_id=sid,
            chart_type="pie",
            categories=[f"S{i}" for i in range(8)],
            series=[{"name": "Mix", "values": [10] * 8}],
        )
    with pytest.raises(ValueError, match="negative values"):
        await pc.create_chart(
            slide_id=sid,
            chart_type="doughnut",
            categories=["A", "B"],
            series=[{"name": "Mix", "values": [50, -10]}],
        )

    # Soft design warnings (Pie with 6 slices + missing units/source) + strict_design escalation
    res_warn = await pc.create_chart(
        slide_id=sid,
        chart_type="pie",
        categories=["A", "B", "C", "D", "E", "F"],
        series=[{"name": "Mix", "values": [30, 25, 15, 12, 10, 8]}],
    )
    assert len(res_warn["design_warnings"]) >= 2

    with pytest.raises(ValueError, match="strict_design=True"):
        await pc.create_chart(
            slide_id=sid,
            chart_type="column_clustered",
            categories=["Very Long Category Label Name Here", "Another Extremely Long Label Name"],
            series=[{"name": "Val", "values": [10, 20]}],
            strict_design=True,
        )

    # Optional colorblind_safe preset works when explicitly requested
    res_cb = await pc.create_chart(
        slide_id=sid,
        chart_type="bar_clustered",
        categories=["Product A", "Product B"],
        series=[{"name": "Rev", "values": [100, 80]}],
        theme="colorblind_safe",
        number_format="$#,##0",
        source_footnote="Source: Internal",
    )
    assert res_cb["theme"] == "colorblind_safe"
    assert res_cb["design_warnings"] == []


@pytest.mark.asyncio
async def test_audit_regressions_chartex_update_kpi_order_rels_cleanup_nan_errors_and_export(tmp_path):
    """Regression coverage for all P0/P1/P2 audit findings."""
    import math
    from lxml import etree

    # 1. Word chartEx update must NOT nest mc:AlternateContent inside mc:Choice + CT_LayoutPr visibility before subtotals
    wc = WordController()
    did = (await wc.create_document(title="ChartEx Update"))["document_id"]
    c_wf = await wc.create_chart(
        document_id=did,
        chart_type="waterfall",
        title="EBITDA Bridge",
        categories=["FY24", "Growth", "FY25"],
        series=[{"name": "EBITDA", "values": [100, 25, 125]}],
        source_footnote="Source: CFO",
    )
    await wc.update_chart(
        document_id=did,
        chart_id=c_wf["chart_id"],
        chart_type="funnel",
        theme="bcg_teal",
        title="Funnel Updated",
    )
    # Regression: Word chartEx post-update metadata must persist in docPr/@descr (chart_type/theme/title preserved)
    listed_after = await wc.list_charts(document_id=did)
    assert listed_after["charts"][0]["chart_type"] == "funnel"
    assert listed_after["charts"][0]["theme"] == "bcg_teal"
    assert listed_after["charts"][0]["title"] == "Funnel Updated"
    await wc.update_chart(
        document_id=did,
        chart_id=c_wf["chart_id"],
        chart_type="waterfall",
        theme="bcg_teal",
        title="EBITDA Bridge Updated",
        options={"connector_lines": False},
    )
    p_wf = tmp_path / "wf_upd.docx"
    await wc.save_document(document_id=did, file_path=str(p_wf))
    with zipfile.ZipFile(p_wf, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        assert doc_xml.count("mc:AlternateContent") == 2  # 1 open + 1 close (zero nesting)
        cx_names = [n for n in zf.namelist() if n.startswith("word/charts/chartEx") and n.endswith(".xml")]
        assert len(cx_names) == 1
        cx_root = etree.fromstring(zf.read(cx_names[0]))
        lpr = cx_root.find(f".//{{{CX_NS}}}layoutPr")
        tags = [el.tag.rsplit("}", 1)[-1] for el in lpr]
        assert tags.index("visibility") < tags.index("subtotals")

    # 2. Word KPI card with source_footnote + trailing paragraph stays in place with zero duplicate footnotes
    wc2 = WordController()
    did2 = (await wc2.create_document(title="KPI Placement"))["document_id"]
    c_kpi = await wc2.create_chart(
        document_id=did2,
        chart_type="kpi_card",
        title="ARR",
        options={"value_text": "$100M", "delta_text": "+15%"},
        source_footnote="Source: Flash",
    )
    await wc2.add_paragraph(document_id=did2, text="Trailing narrative paragraph")
    await wc2.update_chart(document_id=did2, chart_id=c_kpi["chart_id"], title="ARR Updated", options={"value_text": "$110M", "delta_text": "+20%"})
    doc2 = wc2.active_documents[did2]["docx_object"]
    body_tags = [el.tag.rsplit("}", 1)[-1] for el in doc2.element.body if el.tag.rsplit("}", 1)[-1] in ("tbl", "p")]
    # Table must precede the trailing paragraph, and footnote appears exactly once
    texts = ["".join(el.itertext()) for el in doc2.element.body if el.tag.rsplit("}", 1)[-1] == "p"]
    assert sum(1 for t in texts if "Source: Flash" in t) == 1
    assert body_tags.index("tbl") < len(body_tags) - 1

    # 3. Reopen + delete_chart + save leaves ZERO orphaned word/charts/_rels/chart*.xml.rels
    wc3 = WordController()
    opened = await wc3.open_document(str(p_wf))
    oid = opened["document_id"]
    await wc3.delete_chart(document_id=oid)  # auto-resolves single chart_id
    p_del = tmp_path / "wf_deleted.docx"
    await wc3.save_document(document_id=oid, file_path=str(p_del))
    with zipfile.ZipFile(p_del, "r") as zf:
        leftover = [n for n in zf.namelist() if "word/charts/" in n or "word/embeddings/" in n]
        assert leftover == []

    # 4. NaN / Inf and Excel #DIV/0! formula error rejection + accounting parentheses negative parsing
    pc = PowerPointController()
    pid = (await pc.create_presentation(title="Safety"))["presentation_id"]
    sid = (await pc.add_slide(presentation_id=pid, layout="Blank"))["slide_id"]
    with pytest.raises(ValueError, match="Non-finite"):
        await pc.create_chart(slide_id=sid, chart_type="column_clustered", categories=["A"], series=[{"name": "S", "values": [math.nan]}])
    with pytest.raises(ValueError, match="Non-finite"):
        await pc.create_chart(slide_id=sid, chart_type="column_clustered", categories=["A"], series=[{"name": "S", "values": [math.inf]}])

    err_xl = tmp_path / "Err.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Period", "Val"])
    ws.append(["FY24", "#DIV/0!"])
    wb.save(str(err_xl))
    wb.close()
    with pytest.raises(ValueError, match="formula error"):
        await pc.create_chart(
            slide_id=sid,
            chart_type="column_clustered",
            data_mode="linked_excel",
            excel_link={"workbook_path": str(err_xl), "cell_range": "A1:B2"},
        )

    # 5. PPT preset cleared when explicit position/size supplied on update_chart
    c_box = await pc.create_chart(
        slide_id=sid,
        chart_type="column_clustered",
        categories=["Q1", "Q2"],
        series=[{"name": "Rev", "values": [10, 20]}],
        layout={"preset": "left_half"},
    )
    await pc.update_chart(
        presentation_id=pid,
        chart_id=c_box["chart_id"],
        position={"x": 3.0, "y": 2.0},
        size={"width": 6.0, "height": 3.5},
        layout={"z_order": "front"},
    )
    scanned = pc.charts._find_chart(pid, c_box["chart_id"])
    assert scanned["metadata"]["position"]["x"] == pytest.approx(3.0)
    assert "preset" not in scanned["metadata"]["layout"]

    # 6. Export tools carry destructive_hint=True and enforce MCP project write boundary
    import m365_mac_mcp_server as srv

    assert "word_chart_export_image" in srv._DESTRUCTIVE_TOOLS
    assert "ppt_chart_export_image" in srv._DESTRUCTIVE_TOOLS
    with pytest.raises(PermissionError, match="MCP server project folder"):
        await pc.export_chart_image(
            presentation_id=pid,
            chart_id=c_box["chart_id"],
            output_path=str(REPO_ROOT / "accidental_export.png"),
        )


@pytest.mark.asyncio
async def test_word_ooxml_strict_schema_order_and_compat15(tmp_path):
    """Regression: w:pPr must precede w:bookmarkStart, w:tcPr children must follow CT_TcPr order, and compatibilityMode=15."""
    wc = WordController()
    doc_id = (await wc.create_document(title="OOXML Schema Strictness"))["document_id"]
    await wc.create_chart(
        document_id=doc_id,
        chart_type="waterfall",
        categories=["FY24", "Growth", "FY25"],
        series=[{"name": "EBITDA", "values": [50, 15, 65]}],
        title="EBITDA Bridge",
        caption="FY25 Bridge",
        source_footnote="Source: Audited",
    )
    await wc.create_chart(
        document_id=doc_id,
        chart_type="kpi_card",
        options={"cards": [{"label": "ARR", "value": "$42M", "delta": "+18% YoY"}]},
        source_footnote="Source: CRM",
    )
    out = tmp_path / "strict_word.docx"
    await wc.save_document(document_id=doc_id, file_path=str(out))

    from lxml import etree

    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(out, "r") as zf:
        names = set(zf.namelist())
        doc_xml = etree.fromstring(zf.read("word/document.xml"))
        settings_xml = zf.read("word/settings.xml").decode()
        cx_xml = zf.read("word/charts/chartEx1.xml").decode()
        cx_rels = zf.read("word/charts/_rels/chartEx1.xml.rels").decode()

    assert any(n.startswith("word/charts/style") for n in names)
    assert any(n.startswith("word/charts/colors") for n in names)
    assert "chartStyle" in cx_rels and "chartColorStyle" in cx_rels
    assert "<cx:extLst" not in cx_xml and "<cx:axisId" not in cx_xml
    assert 'w:name="compatibilityMode"' in settings_xml and 'w:val="15"' in settings_xml

    # Regression: Treemap/Sunburst must emit numDim type="size" (not "val") so Office renders tiles/rings,
    # Treemap defaults to overlapping parent labels with no redundant legend, Waterfall defaults legend to bottom
    # (and auto-centers title when legend_position="top"), and style*.xml stamps theme font + white inner labels.
    from charts.ooxml_chartex import build_chart_colors_xml, build_chart_style_xml, build_chartex_xml
    from charts.design_system import get_theme
    from charts.excel_source import build_embedded_xlsx

    petrol = get_theme("executive_petrol")
    assert len(petrol.series) == 12 and len(set(petrol.series)) == 12
    petrol_colors_root = etree.fromstring(build_chart_colors_xml(petrol, chart_type="treemap"))
    assert len(petrol_colors_root.findall(f"{{{A_NS}}}srgbClr")) == 12
    wf_colors = [el.get("val") for el in etree.fromstring(build_chart_colors_xml(petrol, chart_type="waterfall")).findall(f"{{{A_NS}}}srgbClr")]
    assert len(wf_colors) == 12 and len(set(wf_colors)) == 12
    assert wf_colors[:3] == [petrol.positive, petrol.negative, petrol.total]

    _, tm_map = build_embedded_xlsx(["NA", "EMEA"], [{"name": "Rev", "values": [100, 60]}])
    tm_xml = build_chartex_xml(
        chart_type="treemap",
        categories=["NA", "EMEA"],
        series=[{"name": "Rev", "values": [100, 60]}],
        coord_map=tm_map,
        theme=get_theme("executive_petrol"),
        title="Revenue Mix",
    ).decode("utf-8")
    assert 'numDim type="size"' in tm_xml
    assert 'parentLabelLayout val="overlapping"' in tm_xml
    assert "<cx:legend" not in tm_xml
    assert '<cx:title pos="t" align="min" overlay="0">' in tm_xml

    wf_default_xml = build_chartex_xml(
        chart_type="waterfall",
        categories=["Start", "Delta", "End"],
        series=[{"name": "Bridge", "values": [100, 20, 120]}],
        coord_map=tm_map,
        theme=get_theme("executive_petrol"),
        title="EBITDA Bridge",
    ).decode("utf-8")
    assert '<cx:title pos="t" align="min" overlay="0">' in wf_default_xml
    assert '<cx:legend pos="b" align="ctr" overlay="0"/>' in wf_default_xml

    wf_top_xml = build_chartex_xml(
        chart_type="waterfall",
        categories=["Start", "Delta", "End"],
        series=[{"name": "Bridge", "values": [100, 20, 120]}],
        coord_map=tm_map,
        theme=get_theme("executive_petrol"),
        title="EBITDA Bridge",
        elements={"legend_position": "top"},
    ).decode("utf-8")
    assert '<cx:title pos="t" align="ctr" overlay="0">' in wf_top_xml
    assert '<cx:legend pos="t" align="ctr" overlay="0"/>' in wf_top_xml

    cs_ns = "{http://schemas.microsoft.com/office/drawing/2012/chartStyle}"
    a_ns_chk = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    tm_style = etree.fromstring(build_chart_style_xml(get_theme("executive_petrol"), host="word", chart_type="treemap"))
    tm_dl = tm_style.find(f"{cs_ns}dataLabel")
    assert tm_dl.find(f"{cs_ns}fontRef/{a_ns_chk}srgbClr").get("val") == "FFFFFF"
    assert tm_dl.find(f"{cs_ns}defRPr").get("b") == "1"
    assert tm_dl.find(f"{cs_ns}defRPr/{a_ns_chk}latin").get("typeface") == "Calibri"
    assert tm_style.find(f"{cs_ns}legend/{cs_ns}defRPr/{a_ns_chk}latin").get("typeface") == "Calibri"

    wf_style = etree.fromstring(build_chart_style_xml(get_theme("executive_petrol"), host="word", chart_type="waterfall"))
    assert wf_style.find(f"{cs_ns}dataLabel/{cs_ns}fontRef/{a_ns_chk}srgbClr").get("val") == "0D222B"

    # Regression: None/whitespace/banner options and hide_categories on hierarchical Treemap
    banner_style = etree.fromstring(
        build_chart_style_xml(get_theme("executive_petrol"), host="word", chart_type="treemap", parent_label_layout="banner")
    )
    assert banner_style.find(f"{cs_ns}dataLabel/{cs_ns}fontRef/{a_ns_chk}srgbClr").get("val") == "0D222B"
    assert 'b="1"' in tm_xml and 'srgbClr val="FFFFFF"' in tm_xml

    none_opt_tm = build_chartex_xml(
        chart_type="treemap",
        categories=["NA", "EMEA"],
        series=[{"name": "Rev", "values": [100, 60]}],
        coord_map=tm_map,
        theme=get_theme("executive_petrol"),
        options={"parent_label_layout": None},
    ).decode("utf-8")
    assert 'parentLabelLayout val="overlapping"' in none_opt_tm
    with pytest.raises(ValueError, match="parent_label_layout"):
        build_chartex_xml(
            chart_type="treemap",
            categories=["NA", "EMEA"],
            series=[{"name": "Rev", "values": [100, 60]}],
            coord_map=tm_map,
            theme=get_theme("executive_petrol"),
            options={"parent_label_layout": "diagonal"},
        )

    none_opt_bw = build_chartex_xml(
        chart_type="box_whisker",
        categories=["A", "A", "A"],
        series=[{"name": "S", "values": [1, 2, 3]}],
        coord_map=tm_map,
        theme=get_theme("executive_petrol"),
        options={"quartile_method": None},
    ).decode("utf-8")
    assert 'quartileMethod="exclusive"' in none_opt_bw

    ws_top_wf = build_chartex_xml(
        chart_type="waterfall",
        categories=["Start", "End"],
        series=[{"name": "B", "values": [10, 20]}],
        coord_map=tm_map,
        theme=get_theme("executive_petrol"),
        title="Bridge",
        elements={"legend_position": " top "},
    ).decode("utf-8")
    assert '<cx:title pos="t" align="ctr" overlay="0">' in ws_top_wf

    hidden_leg_wf = build_chartex_xml(
        chart_type="waterfall",
        categories=["Start", "End"],
        series=[{"name": "B", "values": [10, 20]}],
        coord_map=tm_map,
        theme=get_theme("executive_petrol"),
        title="Bridge",
        elements={"show_legend": False, "legend_position": "top"},
    ).decode("utf-8")
    assert '<cx:title pos="t" align="min" overlay="0">' in hidden_leg_wf

    from charts.common import compile_chart_artifact

    filt_compiled = await compile_chart_artifact(
        host="word",
        chart_type="treemap",
        categories=["US-SaaS", "US-HW", "EU-SaaS"],
        series=[{"name": "Rev", "values": [120, 45, 70]}],
        options={"hierarchy_levels": [["US", "US", "EU"], ["SaaS", "Hardware", "SaaS"]]},
        filters={"hide_categories": ["US-SaaS"]},
    )
    filt_xml = filt_compiled["chart_xml"].decode("utf-8")
    assert "Hardware" in filt_xml and "EU" in filt_xml
    assert '<cx:pt idx="0">Hardware</cx:pt>' in filt_xml
    assert '<cx:pt idx="1">EU</cx:pt>' in filt_xml
    assert '<cx:pt idx="0">45.0</cx:pt>' in filt_xml and '<cx:pt idx="1">70.0</cx:pt>' in filt_xml

    # Regression: Office 365 requires val="..." attributes (not text) on cx:binCount, cx:binSize, and cx:axisId, plus ownerIdx="0" on paretoLine
    _, h_map = build_embedded_xlsx([str(i) for i in range(6)], [{"name": "Days", "values": [10, 15, 20, 25, 30, 35]}])
    hist_xml = build_chartex_xml(
        chart_type="histogram",
        categories=[str(i) for i in range(6)],
        series=[{"name": "Days", "values": [10, 15, 20, 25, 30, 35]}],
        coord_map=h_map,
        theme=get_theme("executive_navy"),
        options={"bin_count": 4},
    ).decode("utf-8")
    assert '<cx:binCount val="4"/>' in hist_xml
    assert "<cx:binCount>4</cx:binCount>" not in hist_xml
    hist_sz_xml = build_chartex_xml(
        chart_type="histogram",
        categories=[str(i) for i in range(6)],
        series=[{"name": "Days", "values": [10, 15, 20, 25, 30, 35]}],
        coord_map=h_map,
        theme=get_theme("executive_navy"),
        options={"bin_size": 7.5},
    ).decode("utf-8")
    assert '<cx:binSize val="7.5"/>' in hist_sz_xml
    with pytest.raises(ValueError, match="bin_size"):
        build_chartex_xml(
            chart_type="histogram",
            categories=[str(i) for i in range(6)],
            series=[{"name": "Days", "values": [10, 15, 20, 25, 30, 35]}],
            coord_map=h_map,
            theme=get_theme("executive_navy"),
            options={"bin_size": 0},
        )

    _, p_map = build_embedded_xlsx(["A", "B", "C"], [{"name": "Defects", "values": [60, 25, 15]}])
    pareto_xml = build_chartex_xml(
        chart_type="pareto",
        categories=["A", "B", "C"],
        series=[{"name": "Defects", "values": [60, 25, 15]}],
        coord_map=p_map,
        theme=get_theme("executive_navy"),
    ).decode("utf-8")
    assert 'layoutId="paretoLine" ownerIdx="0"' in pareto_xml
    assert '<cx:axisId val="1"/>' in pareto_xml and '<cx:axisId val="2"/>' in pareto_xml
    assert '<cx:units unit="percentage"/>' in pareto_xml

    # Regression: Combo bars place contrast labels inside top of bars (inEnd) while secondary line uses focal_accent without colliding with highlight_series or 2-bar themes
    from charts.ooxml_classic import build_classic_chart_xml

    c_ns = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    a_ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    _, combo_map = build_embedded_xlsx(
        ["FY24", "FY25"],
        [
            {"name": "Revenue", "values": [264.0, 322.0]},
            {"name": "Margin", "values": [0.238, 0.264], "axis": "secondary", "chart_type": "line"},
        ],
    )
    combo_root = etree.fromstring(
        build_classic_chart_xml(
            chart_type="combo",
            categories=["FY24", "FY25"],
            series=[
                {"name": "Revenue", "values": [264.0, 322.0]},
                {"name": "Margin", "values": [0.238, 0.264], "axis": "secondary", "chart_type": "line"},
            ],
            coord_map=combo_map,
            theme=get_theme("executive_petrol"),
        )
    )
    bar_ser = combo_root.find(f".//{c_ns}barChart/{c_ns}ser")
    line_ser = combo_root.find(f".//{c_ns}lineChart/{c_ns}ser")
    assert bar_ser.find(f"{c_ns}spPr/{a_ns}solidFill/{a_ns}srgbClr").get("val") == "005F74"
    assert bar_ser.find(f"{c_ns}dLbls/{c_ns}dLblPos").get("val") == "inEnd"
    assert bar_ser.find(f".//{c_ns}dLbls//{a_ns}srgbClr").get("val") == "FFFFFF"
    assert line_ser.find(f".//{c_ns}dLbls//{a_ns}srgbClr").get("val") == "C67B30"

    light_root = etree.fromstring(
        build_classic_chart_xml(
            chart_type="combo",
            categories=["FY24", "FY25"],
            series=[
                {"name": "Revenue", "values": [264.0, 322.0], "color": "E6DEC8"},
                {"name": "Margin", "values": [0.238, 0.264], "axis": "secondary", "chart_type": "line"},
            ],
            coord_map=combo_map,
            theme=get_theme("executive_petrol"),
        )
    )
    assert light_root.find(f".//{c_ns}barChart/{c_ns}ser//{c_ns}dLbls//{a_ns}srgbClr").get("val") == "1E242B"

    hl_root = etree.fromstring(
        build_classic_chart_xml(
            chart_type="combo",
            categories=["FY24", "FY25"],
            series=[
                {"name": "Revenue", "values": [264.0, 322.0]},
                {"name": "Margin", "values": [0.238, 0.264], "axis": "secondary", "chart_type": "line"},
            ],
            coord_map=combo_map,
            theme=get_theme("executive_petrol"),
            style={"highlight_series": ["Revenue"]},
        )
    )
    assert hl_root.find(f".//{c_ns}barChart/{c_ns}ser/{c_ns}spPr/{a_ns}solidFill/{a_ns}srgbClr").get("val") == "C67B30"
    assert hl_root.find(f".//{c_ns}lineChart/{c_ns}ser/{c_ns}spPr/{a_ns}ln/{a_ns}solidFill/{a_ns}srgbClr").get("val") == "D2C7B4"

    _, two_bar_map = build_embedded_xlsx(
        ["FY24", "FY25"],
        [
            {"name": "Rev", "values": [100.0, 120.0]},
            {"name": "GP", "values": [60.0, 75.0]},
            {"name": "Margin", "values": [0.20, 0.24], "axis": "secondary", "chart_type": "line"},
        ],
    )
    bain_root = etree.fromstring(
        build_classic_chart_xml(
            chart_type="combo",
            categories=["FY24", "FY25"],
            series=[
                {"name": "Rev", "values": [100.0, 120.0]},
                {"name": "GP", "values": [60.0, 75.0]},
                {"name": "Margin", "values": [0.20, 0.24], "axis": "secondary", "chart_type": "line"},
            ],
            coord_map=two_bar_map,
            theme=get_theme("bain_crimson"),
        )
    )
    bain_bars = [s.find(f"{c_ns}spPr/{a_ns}solidFill/{a_ns}srgbClr").get("val") for s in bain_root.findall(f".//{c_ns}barChart/{c_ns}ser")]
    bain_line = bain_root.find(f".//{c_ns}lineChart/{c_ns}ser/{c_ns}spPr/{a_ns}ln/{a_ns}solidFill/{a_ns}srgbClr").get("val")
    assert bain_line not in bain_bars
    ppr_rank = {f"{w_ns}pStyle": 0, f"{w_ns}keepNext": 1, f"{w_ns}keepLines": 2, f"{w_ns}spacing": 3, f"{w_ns}jc": 4}
    for p_el in doc_xml.iter(f"{w_ns}p"):
        kids = [c.tag for c in p_el]
        if f"{w_ns}pPr" in kids:
            assert kids[0] == f"{w_ns}pPr", f"w:pPr must be child 0 of w:p, got {kids}"
            ppr = p_el[0]
            pranks = [ppr_rank[c.tag] for c in ppr if c.tag in ppr_rank]
            assert pranks == sorted(pranks), f"Out-of-order w:pPr children: {[c.tag for c in ppr]}"

    mc_ns = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
    alts = list(doc_xml.iter(f"{mc_ns}AlternateContent"))
    assert len(alts) == 1
    assert alts[0].find(f"{mc_ns}Fallback") is not None

    tc_rank = {f"{w_ns}tcW": 0, f"{w_ns}tcBorders": 1, f"{w_ns}shd": 2, f"{w_ns}tcMar": 3}
    side_rank = {f"{w_ns}top": 0, f"{w_ns}left": 1, f"{w_ns}bottom": 2, f"{w_ns}right": 3}
    for tc_pr in doc_xml.iter(f"{w_ns}tcPr"):
        ranks = [tc_rank[c.tag] for c in tc_pr if c.tag in tc_rank]
        assert ranks == sorted(ranks), f"Out-of-order w:tcPr children: {[c.tag for c in tc_pr]}"
        for container_tag in (f"{w_ns}tcBorders", f"{w_ns}tcMar"):
            sub = tc_pr.find(container_tag)
            if sub is not None:
                sr = [side_rank[c.tag] for c in sub if c.tag in side_rank]
                assert sr == sorted(sr), f"Out-of-order {container_tag} sides: {[c.tag for c in sub]}"


@pytest.mark.asyncio
async def test_v360_prerelease_audit_regressions(tmp_path, monkeypatch):
    """Regression locks for pre-release v3.6.0 audit findings 1 to 7."""
    from charts.common import compile_chart_artifact
    from charts.design_system import get_theme
    from charts.fallback_renderer import render_static_fallback_png
    from controllers.powerpoint_controller import PowerPointController
    from controllers.word_controller import WordController
    from integrations.applescript_bridge import AppleScriptBridge

    # 1. Tornado formula & NaN/Inf rejection + empty scatter rejection
    with pytest.raises(ValueError, match="Formula"):
        await compile_chart_artifact(
            host="word",
            chart_type="tornado",
            series=[{"label": "WACC", "low": "=SUM(A1:A2)", "high": 120.0}],
        )
    with pytest.raises(ValueError, match="Non-finite"):
        await compile_chart_artifact(
            host="word",
            chart_type="tornado",
            series=[{"label": "WACC", "low": float("nan"), "high": 120.0}],
        )
    with pytest.raises(ValueError, match="non-empty"):
        await compile_chart_artifact(
            host="word",
            chart_type="scatter",
            series=[{"name": "Empty", "x_values": [], "y_values": []}],
        )

    # 2. Marimekko handles short series arrays without IndexError
    png_bytes = render_static_fallback_png(
        chart_type="marimekko",
        categories=["NA", "EMEA", "APAC"],
        series=[{"name": "A", "values": [50, 30]}, {"name": "B", "values": [20]}],
        theme=get_theme("executive_petrol"),
        title="Uneven Marimekko",
    )
    assert png_bytes[:8] == b"\x89PNG\r\n\x1a\n"

    # 3. Word chart_update updates visible source_footnote and cleans fallback image rels on tier swap
    wc = WordController()
    did = (await wc.create_document(title="Footnote & Swap"))["document_id"]
    try:
        c = await wc.create_chart(
            document_id=did,
            chart_type="column_clustered",
            categories=["Q1", "Q2"],
            series=[{"name": "Rev", "values": [10, 20]}],
            source_footnote="Source: Old Model",
        )
        await wc.update_chart(document_id=did, chart_id=c["chart_id"], source_footnote="Source: New Model")
        out_docx = tmp_path / "footnote_updated.docx"
        await wc.save_document(document_id=did, file_path=str(out_docx))
        with zipfile.ZipFile(out_docx, "r") as zf:
            doc_txt = zf.read("word/document.xml").decode("utf-8")
        assert "Source: New Model" in doc_txt and "Source: Old Model" not in doc_txt
    finally:
        await wc.close_document(document_id=did)

    # 4. PPT chart_update preserves saved y/height on partial position/size dicts + save_presentation finds chartEx
    pc = PowerPointController()
    pid = (await pc.create_presentation(title="Partial Box"))["presentation_id"]
    sid = (await pc.add_slide(presentation_id=pid, layout="Blank"))["slide_id"]
    c_ppt = await pc.create_chart(
        slide_id=sid,
        chart_type="waterfall",
        categories=["Start", "Delta", "End"],
        series=[{"name": "Bridge", "values": [100, 25, 125]}],
        position={"x": 1.0, "y": 2.25},
        size={"width": 9.0, "height": 4.2},
    )
    await pc.update_chart(
        presentation_id=pid,
        chart_id=c_ppt["chart_id"],
        position={"x": 1.5},
        size={"width": 8.0},
    )
    scanned = pc.charts._scan_charts(pid)
    assert len(scanned) == 1
    meta_box = scanned[0]["metadata"]
    assert abs(meta_box["position"]["x"] - 1.5) < 0.01 and abs(meta_box["position"]["y"] - 2.25) < 0.01
    assert abs(meta_box["size"]["width"] - 8.0) < 0.01 and abs(meta_box["size"]["height"] - 4.2) < 0.01

    captured_exp = {}

    async def _fake_export(**kwargs):
        captured_exp.update(kwargs)
        Path(kwargs["output_path"]).write_bytes(b"\x89PNG\r\n\x1a\n")
        return {"status": "success", "file_path": kwargs["output_path"]}

    monkeypatch.setattr(pc.applescript, "export_powerpoint_media", _fake_export)
    await pc.save_presentation(
        presentation_id=pid,
        file_path=str(tmp_path / "wf.png"),
        format="png",
        slide_index=1,
        chart_only=True,
    )
    assert captured_exp["shape_index"] == 0

    # 5. export_powerpoint_media does NOT LaunchServices-open or close-saving-no an already-open presentation
    src_pptx = tmp_path / "OpenDeck.pptx"
    await pc.save_presentation(presentation_id=pid, file_path=str(src_pptx))
    out_pdf = tmp_path / "OpenDeck.pdf"
    bridge = AppleScriptBridge()
    scripts_called = []
    ls_called = []

    async def _fake_preflight():
        return ("Microsoft PowerPoint", "opendeck.pptx")  # case-insensitive match on APFS

    async def _fake_as(script, args=None, timeout=None):
        scripts_called.append(script)
        if 'repeat with p in presentations' in script:
            return "1"
        out_pdf.write_bytes(b"%PDF-1.4")
        return "pdf"

    async def _fake_ls(*args, **kwargs):
        ls_called.append(args)

    monkeypatch.setattr(bridge, "_preflight_ppt_frontmost_state", _fake_preflight)
    monkeypatch.setattr(bridge, "execute_applescript", _fake_as)
    monkeypatch.setattr(bridge, "_open_via_launchservices", _fake_ls)
    monkeypatch.setattr("integrations.applescript.ppt_bridge.is_within_trusted_project_dir", lambda _p: True)

    res_exp = await bridge.export_powerpoint_media(str(src_pptx), str(out_pdf), file_format="pdf")
    assert res_exp["status"] == "success"
    assert ls_called == []
    assert not any("saving no" in s and "close presentation (item 1 of argv)" in s for s in scripts_called)


@pytest.mark.asyncio
async def test_word_and_ppt_custom_colors_across_classic_and_chartex(tmp_path):
    """Verify top-level colors=['#004E89', '#D9EAF7'] flows through Word/PPT classic XML, chartEx colors*.xml, and updates."""
    import xml.etree.ElementTree as ET
    import zipfile

    wc = WordController()
    doc_res = await wc.create_document()
    did = doc_res["document_id"]
    word_out = tmp_path / "word_custom_colors.docx"
    try:
        # 1. Word classic chart with custom brand colors
        w_classic = await wc.create_chart(
            document_id=did,
            chart_type="column_clustered",
            categories=["Q1", "Q2"],
            series=[
                {"name": "Revenue", "values": [100, 125]},
                {"name": "EBITDA", "values": [30, 42]},
            ],
            title="Classic Custom Palette",
            colors=["#004E89", "#D9EAF7"],
            number_format="$#,##0",
            source_footnote="Source: Internal",
        )
        assert w_classic["status"] == "success"

        # 2. Word chartEx waterfall with custom brand colors (must not be shadowed by preset positive/negative)
        w_wf = await wc.create_chart(
            document_id=did,
            chart_type="waterfall",
            categories=["Start", "Growth", "End"],
            series=[{"name": "Bridge", "values": [100, 25, 125], "is_total": [False, False, True]}],
            title="Waterfall Custom Palette",
            colors=["#004E89", "#D9EAF7", "#C62828"],
            number_format="$#,##0",
            source_footnote="Source: Internal",
        )
        assert w_wf["status"] == "success"

        # 3. Update classic chart colors in-place
        w_upd = await wc.update_chart(
            document_id=did,
            chart_id=w_classic["chart_id"],
            colors=["#1B7F5C", "#D96B27"],
        )
        assert w_upd["status"] == "success"

        await wc.save_document(document_id=did, file_path=str(word_out))
    finally:
        await wc.close_document(did)

    with zipfile.ZipFile(word_out, "r") as zf:
        names = zf.namelist()
        classic_xmls = [zf.read(n).decode("utf-8") for n in names if n.startswith("word/charts/chart") and not n.startswith("word/charts/chartEx") and n.endswith(".xml")]
        colors_xmls = [zf.read(n).decode("utf-8") for n in names if n.startswith("word/charts/colors") and n.endswith(".xml")]
        assert any('val="1B7F5C"' in x and 'val="D96B27"' in x for x in classic_xmls)
        assert len(colors_xmls) >= 1
        cs_root = ET.fromstring(colors_xmls[0])
        a_ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        srgb_vals = [el.attrib["val"] for el in cs_root.findall("a:srgbClr", a_ns)]
        assert srgb_vals[:3] == ["004E89", "D9EAF7", "C62828"]

    # 4. PowerPoint classic + chartEx custom colors
    pc = PowerPointController()
    pres = await pc.create_presentation(title="Brand Deck")
    pid = pres["presentation_id"]
    sid = (await pc.add_slide(presentation_id=pid, layout="blank"))["slide_id"]
    ppt_out = tmp_path / "ppt_custom_colors.pptx"
    try:
        p_classic = await pc.create_chart(
            slide_id=sid,
            chart_type="column_clustered",
            categories=["A", "B"],
            series=[{"name": "S1", "values": [10, 20]}, {"name": "S2", "values": [15, 25]}],
            title="PPT Brand Chart",
            colors=["#004E89", "#D9EAF7"],
            number_format="$#,##0",
            source_footnote="Source: Internal",
        )
        assert p_classic["status"] == "success"

        p_wf = await pc.create_chart(
            slide_id=sid,
            chart_type="treemap",
            categories=["North", "South"],
            series=[{"name": "Share", "values": [60, 40]}],
            title="PPT Treemap Brand",
            colors=["#004E89", "#D9EAF7"],
            number_format="$#,##0",
            source_footnote="Source: Internal",
        )
        assert p_wf["status"] == "success"

        with pytest.raises(ValueError, match="Invalid hex color"):
            await pc.create_chart(
                slide_id=sid,
                chart_type="column_clustered",
                categories=["A", "B"],
                series=[{"name": "S1", "values": [10, 20]}],
                colors=["#ZZZZZZ"],
            )

        await pc.save_presentation(presentation_id=pid, file_path=str(ppt_out))
    finally:
        pc.active_presentations.pop(pid, None)

    with zipfile.ZipFile(ppt_out, "r") as zf:
        names = zf.namelist()
        p_classic_xmls = [zf.read(n).decode("utf-8") for n in names if n.startswith("ppt/charts/chart") and not n.startswith("ppt/charts/chartEx") and n.endswith(".xml")]
        p_colors_xmls = [zf.read(n).decode("utf-8") for n in names if n.startswith("ppt/charts/colors") and n.endswith(".xml")]
        assert any('val="004E89"' in x and 'val="D9EAF7"' in x for x in p_classic_xmls)
        assert any('val="004E89"' in x and 'val="D9EAF7"' in x for x in p_colors_xmls)

    from charts.design_system import audit_ooxml_package_charts

    assert audit_ooxml_package_charts(word_out)["status"] == "ok"
    assert audit_ooxml_package_charts(ppt_out)["status"] == "ok"


@pytest.mark.asyncio
async def test_chart_data_labels_global_per_series_language_and_schemas(tmp_path):
    """Verify elements.data_labels=False, per-series data_labels override, chart language, and enriched Gemini-safe schemas."""
    import m365_mac_mcp_server as srv
    from controllers.word_controller import WordController

    # 1. Verify enriched schemas on Word/PPT chart tools and Word table tools
    tools = srv.mcp._tool_manager._tools
    for chart_tool in ("word_chart_create", "word_chart_update", "ppt_chart_create", "ppt_chart_update"):
        props = tools[chart_tool].parameters["properties"]
        assert "data_labels" in props["elements"]["properties"]
        assert "secondary_y" in props["axes"]["properties"]
        assert "total_indices" in props["options"]["properties"]
        if "series" in props:
            assert "data_labels" in props["series"]["items"]["properties"]
    for tbl_tool in ("add_table", "format_table"):
        cp_prop = tools[tbl_tool].parameters["properties"]["cell_padding"]
        assert "points" in cp_prop["description"].lower()
        assert {"top", "bottom", "left", "right"}.issubset(set(cp_prop["properties"].keys()))

    wc = WordController()
    doc_res = await wc.create_document(title="Chart Labels & Lang", language="es-DO")
    did = doc_res["document_id"]
    out_docx = tmp_path / "chart_labels.docx"
    try:
        # Chart 1: global elements={"data_labels": False} suppresses all <c:dLbls>
        c1 = await wc.create_chart(
            document_id=did,
            chart_type="column_clustered",
            categories=["Q1", "Q2", "Q3", "Q4"],
            series=[{"name": "Ingresos", "values": [10, 20, 30, 40]}],
            title="Global Off",
            elements={"data_labels": False},
            number_format="$#,##0",
            source_footnote="Fuente: Modelo",
        )
        assert c1["status"] == "success"

        # Chart 2: Combo chart — bars keep labels, 17-point S-Curve secondary line hides labels
        cats_17 = [f"M{i}" for i in range(1, 18)]
        c2 = await wc.create_chart(
            document_id=did,
            chart_type="combo",
            categories=cats_17,
            series=[
                {"name": "Mensual", "values": [i * 10 for i in range(1, 18)], "axis": "primary", "data_labels": True},
                {"name": "Curva S", "values": [round(i / 17.0, 2) for i in range(1, 18)], "axis": "secondary", "chart_type": "line", "data_labels": False},
            ],
            title="Combo Per-Series",
            number_format="$#,##0",
            secondary_number_format="0%",
            source_footnote="Fuente: Modelo",
        )
        assert c2["status"] == "success"

        # Chart 3: chartEx waterfall with elements={"data_labels": False}
        c3 = await wc.create_chart(
            document_id=did,
            chart_type="waterfall",
            categories=["Inicio", "Subida", "Total"],
            series=[{"name": "Puente", "values": [100, 25, 125]}],
            title="Waterfall Off",
            elements={"data_labels": False},
            number_format="$#,##0",
            source_footnote="Fuente: Modelo",
        )
        assert c3["status"] == "success"

        await wc.save_document(document_id=did, file_path=str(out_docx))
    finally:
        await wc.close_document(did)

    with zipfile.ZipFile(out_docx, "r") as zf:
        names = sorted(zf.namelist())
        classic_charts = [n for n in names if n.startswith("word/charts/chart") and not n.startswith("word/charts/chartEx") and n.endswith(".xml")]
        chartex_charts = [n for n in names if n.startswith("word/charts/chartEx") and n.endswith(".xml")]
        assert len(classic_charts) == 2
        assert len(chartex_charts) == 1

        xml_c1 = zf.read(classic_charts[0]).decode("utf-8")
        assert "<c:dLbls>" not in xml_c1 and "showVal" not in xml_c1
        assert 'val="es-DO"' in xml_c1 and 'lang="es-DO"' in xml_c1

        xml_c2 = zf.read(classic_charts[1]).decode("utf-8")
        # Bar series has <c:dLbls>, secondary line series does NOT
        bar_section = xml_c2.split("<c:lineChart>")[0]
        line_section = xml_c2.split("<c:lineChart>")[1]
        assert "<c:dLbls>" in bar_section
        assert "<c:dLbls>" not in line_section

        xml_c3 = zf.read(chartex_charts[0]).decode("utf-8")
        assert "<cx:dataLabels" not in xml_c3
        assert 'lang="es-DO"' in xml_c3


@pytest.mark.asyncio
async def test_combo_chart_primary_axis_line_omits_secondary_axis(tmp_path):
    """Verify combo chart with axis='primary' line series plots on primary Y-axis with zero secondary Y-axis."""
    from controllers.word_controller import WordController

    wc = WordController()
    doc_res = await wc.create_document(title="Combo Primary Axis Test")
    did = doc_res["document_id"]
    out_docx = tmp_path / "combo_primary.docx"
    try:
        # Chart 1: bars + primary target line -> NO secondary valAx (100003)
        c1 = await wc.create_chart(
            document_id=did,
            chart_type="combo",
            categories=["Q1", "Q2", "Q3", "Q4"],
            series=[
                {"name": "Actual", "values": [80, 95, 110, 125], "axis": "primary"},
                {"name": "Target", "values": [100, 100, 100, 100], "axis": "primary", "chart_type": "line", "data_labels": False},
            ],
            title="Primary-Axis Combo",
            number_format="$#,##0",
            source_footnote="Source: Model",
        )
        assert c1["status"] == "success"

        # Chart 2: bars + line with omitted axis -> keeps backwards-compatible secondary valAx (100003)
        c2 = await wc.create_chart(
            document_id=did,
            chart_type="combo",
            categories=["Q1", "Q2", "Q3", "Q4"],
            series=[
                {"name": "Revenue", "values": [80, 95, 110, 125]},
                {"name": "Margin %", "values": [0.22, 0.24, 0.26, 0.28], "chart_type": "line"},
            ],
            title="Dual-Axis Combo Default",
            number_format="$#,##0",
            secondary_number_format="0.0%",
            source_footnote="Source: Model",
        )
        assert c2["status"] == "success"

        await wc.save_document(document_id=did, file_path=str(out_docx))
    finally:
        await wc.close_document(did)

    with zipfile.ZipFile(out_docx, "r") as zf:
        charts = sorted(
            n for n in zf.namelist()
            if n.startswith("word/charts/chart") and not n.startswith("word/charts/chartEx") and n.endswith(".xml")
        )
        assert len(charts) == 2

        xml1 = zf.read(charts[0]).decode("utf-8")
        assert "<c:barChart>" in xml1 and "<c:lineChart>" in xml1
        # Zero secondary Y-axis (100003); both barChart and lineChart reference primary valAx (100002)
        assert 'val="100003"' not in xml1
        line_sec1 = xml1.split("<c:lineChart>")[1].split("</c:lineChart>")[0]
        assert '<c:axId val="100002"/>' in line_sec1
        assert "<c:dLbls>" not in line_sec1

        xml2 = zf.read(charts[1]).decode("utf-8")
        assert 'val="100003"' in xml2
        line_sec2 = xml2.split("<c:lineChart>")[1].split("</c:lineChart>")[0]
        assert '<c:axId val="100003"/>' in line_sec2





