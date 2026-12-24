"""Regression tests for the 7 Word & PowerPoint capabilities and lossless OOXML preservation."""

from __future__ import annotations

import importlib.util
import os
import struct
import subprocess
import sys
import zipfile
import zlib
from pathlib import Path
from unittest.mock import AsyncMock, patch

import pytest
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from lxml import etree
from pptx import Presentation

REPO_ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = REPO_ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from controllers.powerpoint_controller import PowerPointController  # noqa: E402
from controllers.word_controller import WordController  # noqa: E402
from integrations.applescript.base import FocusCollisionError  # noqa: E402
from integrations.applescript_bridge import AppleScriptBridge  # noqa: E402
import m365_mac_mcp_server as srv  # noqa: E402


def _make_png_bytes(width: int = 2, height: int = 2, rgb: tuple[int, int, int] = (31, 78, 121)) -> bytes:
    """Create a minimal valid RGB PNG in pure stdlib (no Pillow dependency)."""
    def _chunk(ctype: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(ctype + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + ctype + data + struct.pack(">I", crc)

    raw_rows = b"".join(b"\x00" + bytes(rgb) * width for _ in range(height))
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"IDAT", zlib.compress(raw_rows))
        + _chunk(b"IEND", b"")
    )


def _write_png(path: Path) -> Path:
    path.write_bytes(_make_png_bytes())
    return path


# ----------------------------------------------------------------------
# Capability 1: Image & Logo Insertion in Word
# ----------------------------------------------------------------------

@pytest.mark.asyncio
async def test_word_add_image_body_header_and_caption(tmp_path):
    wc = WordController()
    img = _write_png(tmp_path / "logo.png")
    created = await wc.create_document(title="Board Pack")
    doc_id = created["document_id"]

    res_body = await wc.add_image(
        document_id=doc_id,
        image_path=str(img),
        width=4.5,
        alignment="center",
        location="body",
        caption="Revenue Bridge FY25-FY28",
        caption_label="Figure",
        caption_position="below",
    )
    assert res_body["status"] == "success"
    assert res_body["has_caption"] is True

    res_hdr = await wc.add_image(
        document_id=doc_id,
        image_path=str(img),
        width=1.0,
        alignment="left",
        location="header",
    )
    assert res_hdr["location"] == "header"

    res_fp = await wc.add_image(
        document_id=doc_id,
        image_path=str(img),
        width=2.0,
        alignment="center",
        location="first_page_header",
    )
    assert res_fp["location"] == "first_page_header"

    out_path = tmp_path / "images_out.docx"
    with patch.object(wc.applescript, "is_app_running", new=AsyncMock(return_value=False)):
        await wc.save_document(document_id=doc_id, file_path=str(out_path))

    reopened = Document(str(out_path))
    assert len(reopened.inline_shapes) == 1
    assert reopened.sections[0].different_first_page_header_footer is True
    # Caption paragraph has SEQ Figure field and preceding image paragraph has keep_with_next
    body_xml = reopened.element.body.xml
    assert "SEQ Figure" in body_xml
    assert "Revenue Bridge FY25-FY28" in body_xml
    img_paras = [p for p in reopened.paragraphs if p._p.findall(f".//{qn('a:blip')}")]
    assert img_paras and img_paras[0].paragraph_format.keep_with_next is True
    assert reopened.settings.element.find(qn("w:updateFields")) is not None
    # Header and first-page header both contain embedded blip images
    assert reopened.sections[0].header._element.findall(f".//{qn('a:blip')}")
    assert reopened.sections[0].first_page_header._element.findall(f".//{qn('a:blip')}")


# ----------------------------------------------------------------------
# Capability 3 & 5: Layout, Headers/Footers, Page X of Y, Sections, Breaks
# ----------------------------------------------------------------------

@pytest.mark.asyncio
async def test_word_configure_layout_headers_footers_sections_and_breaks(tmp_path):
    wc = WordController()
    logo = _write_png(tmp_path / "hdr_logo.png")
    doc_id = (await wc.create_document(title="Q4 Memo"))["document_id"]

    await wc.add_heading(document_id=doc_id, text="Executive Summary", level=1)
    # Default keep_with_next=True on headings
    doc = wc.active_documents[doc_id]["docx_object"]
    assert doc.paragraphs[-1].paragraph_format.keep_with_next is True

    # Opt-out keep_with_next=False respected
    await wc.add_heading(document_id=doc_id, text="Standalone", level=2, formatting={"keep_with_next": False})
    assert doc.paragraphs[-1].paragraph_format.keep_with_next is False

    res1 = await wc.configure_layout(
        document_id=doc_id,
        orientation="portrait",
        margins={"top": 0.75, "bottom": 0.75, "left": 0.8, "right": 0.8},
        different_first_page_header_footer=True,
        header={
            "logo_path": str(logo),
            "logo_width": 0.8,
            "left": "CONFIDENTIAL",
            "right": "FY26 Financial Review",
            "border": True,
        },
        footer={
            "left": "Board Distribution",
            "page_numbers": True,
            "border": True,
        },
        add_page_break=True,
    )
    assert res1["different_first_page_header_footer"] is True
    assert res1["page_break_added"] is True

    # Switch to landscape section for wide 8-column table
    res2 = await wc.configure_layout(
        document_id=doc_id,
        add_section_break="new_page",
        orientation="landscape",
        margins={"left": 0.5, "right": 0.5},
    )
    assert res2["orientation"] == "landscape"
    assert res2["section_count"] == 2

    # Switch back to portrait
    res3 = await wc.configure_layout(
        document_id=doc_id,
        add_section_break="new_page",
        orientation="portrait",
    )
    assert res3["orientation"] == "portrait"
    assert res3["section_count"] == 3

    out_path = tmp_path / "layout.docx"
    with patch.object(wc.applescript, "is_app_running", new=AsyncMock(return_value=False)):
        await wc.save_document(document_id=doc_id, file_path=str(out_path))

    reopened = Document(str(out_path))
    assert len(reopened.sections) == 3
    assert reopened.sections[0].orientation == WD_ORIENT.PORTRAIT
    assert reopened.sections[1].orientation == WD_ORIENT.LANDSCAPE
    assert reopened.sections[1].page_width > reopened.sections[1].page_height
    assert reopened.sections[2].orientation == WD_ORIENT.PORTRAIT
    assert reopened.sections[0].different_first_page_header_footer is True

    ftr_xml = reopened.sections[0].footer._element.xml
    assert "PAGE" in ftr_xml and "NUMPAGES" in ftr_xml
    assert "<w:top " in ftr_xml  # footer divider border sits above footer
    hdr_xml = reopened.sections[0].header._element.xml
    assert "CONFIDENTIAL" in hdr_xml and "<w:bottom " in hdr_xml
    assert 'w:type="page"' in reopened.element.body.xml


# ----------------------------------------------------------------------
# Capability 4: TOC, Table of Figures/Tables, Captions & Live Field Refresh
# ----------------------------------------------------------------------

@pytest.mark.asyncio
async def test_word_references_and_live_field_refresh(tmp_path):
    wc = WordController()
    doc_id = (await wc.create_document(title="IC Memo"))["document_id"]

    await wc.add_reference(document_id=doc_id, kind="toc", max_level=3)
    await wc.add_reference(document_id=doc_id, kind="table_of_figures")
    await wc.add_reference(document_id=doc_id, kind="table_of_tables")
    await wc.add_reference(
        document_id=doc_id,
        kind="caption",
        label="Table",
        caption_text="5-Year Consolidated P&L",
        keep_with_next=True,
    )

    out_docx = tmp_path / "refs.docx"
    mock_update = AsyncMock(
        return_value={
            "status": "success",
            "document_name": "refs.docx",
            "toc_updated": 1,
            "tof_updated": 2,
            "fields_updated": 5,
            "saved": True,
        }
    )
    with patch.object(wc.applescript, "is_app_running", new=AsyncMock(return_value=False)), \
         patch.object(wc.applescript, "update_word_fields", new=mock_update):
        # Default docx save stays offline (no live Word refresh)
        res_offline = await wc.save_document(document_id=doc_id, file_path=str(out_docx))
        assert res_offline["status"] == "success"
        assert "fields_refreshed" not in res_offline
        assert mock_update.await_count == 0

        # Explicit refresh_fields=True invokes live Word refresh
        res_refreshed = await wc.save_document(
            document_id=doc_id, file_path=str(out_docx), refresh_fields=True
        )
        assert res_refreshed["fields_refreshed"] is True
        assert res_refreshed["toc_updated"] == 1
        assert mock_update.await_count == 1

    reopened = Document(str(out_docx))
    xml = reopened.element.body.xml
    assert 'TOC \\o "1-3" \\h \\z \\u' in xml
    assert 'TOC \\h \\z \\c "Figure"' in xml
    assert 'TOC \\h \\z \\c "Table"' in xml
    assert "SEQ Table \\* ARABIC" in xml
    uf = reopened.settings.element.find(qn("w:updateFields"))
    assert uf is not None and uf.get(qn("w:val")) == "true"

    # PDF export auto-refreshes fields inside the same live Word session
    out_pdf = tmp_path / "refs.pdf"
    mock_update.reset_mock()
    with patch.object(
        wc.applescript,
        "open_word_file",
        new=AsyncMock(return_value={"document_name": "refs.docx", "already_open": False, "saved": True}),
    ), patch.object(wc.applescript, "update_word_fields", new=mock_update), \
       patch.object(wc.applescript, "save_word_document", new=AsyncMock(return_value={"status": "success"})), \
       patch.object(wc.applescript, "close_word_document", new=AsyncMock(return_value={"status": "success"})):
        pdf_res = await wc.save_document(document_id=doc_id, file_path=str(out_pdf), format="pdf")
        assert pdf_res["fields_refreshed"] is True
        assert mock_update.await_count == 1


@pytest.mark.asyncio
async def test_word_live_update_fields_dirty_edit_guard(tmp_path):
    # Ensure dirty in-memory edits are protected before live save
    doc_path = tmp_path / "dirty_guard.docx"
    Document().save(str(doc_path))
    opened = await srv.open_document(str(doc_path))
    doc_id = opened["document_id"]
    try:
        await srv.add_paragraph(document_id=doc_id, text="Unsaved in-memory edit")
        res = await srv.word_live_update_fields(file_path=str(doc_path), save_after=True)
        assert res["status"] == "error"
        assert res["error_type"] == "UnsavedInMemoryEditsError"
    finally:
        await srv.close_document(document_id=doc_id, save_before_close=False)


# ----------------------------------------------------------------------
# Capability 6: Executive Callout Boxes & Mixed Inline Formatting
# ----------------------------------------------------------------------

@pytest.mark.asyncio
async def test_word_inline_runs_markdown_and_callout_box(tmp_path):
    wc = WordController()
    doc_id = (await wc.create_document(title="KPI Brief"))["document_id"]

    # Inline markdown preserves math asterisks cleanly
    await wc.add_paragraph(
        document_id=doc_id,
        text="**EBITDA Margin:** Expanded *+140 bps* on 2 * 3 + 4 * 5 units.",
        formatting={"font_size": 10.5},
    )
    # Explicit structured runs preserve per-run colors
    await wc.add_paragraph(
        document_id=doc_id,
        runs=[
            {"text": "Net Present Value: ", "bold": True},
            {"text": "$4.2M", "bold": True, "color": "#2E7D32"},
        ],
        formatting={"font_size": 11},
    )
    # Bullet list with bold lead-ins
    await wc.add_list(
        document_id=doc_id,
        items=["**CapEx Discipline:** Reduced by 12% YoY.", "**Cash Conversion:** 88% FCF/EBITDA."],
    )
    # Shaded KPI callout box
    callout_res = await wc.add_paragraph(
        document_id=doc_id,
        text="**Recommendation:** Approve Phase 2 expansion.",
        callout={
            "title": "EXECUTIVE TAKEAWAY",
            "bg_color": "#EEF4FA",
            "accent_color": "#1F4E79",
            "border_size": 24,
            "items": ["**IRR:** 24.5% vs 12.0% hurdle", "**Payback:** 3.1 years"],
        },
    )
    assert callout_res["type"] == "callout"

    doc = wc.active_documents[doc_id]["docx_object"]
    p0_runs = [(r.text, r.font.bold, r.font.italic) for r in doc.paragraphs[0].runs]
    assert ("EBITDA Margin:", True, None) in p0_runs
    assert ("+140 bps", None, True) in p0_runs
    assert any("2 * 3 + 4 * 5" in t for t, _, _ in p0_runs)

    p1_runs = doc.paragraphs[1].runs
    assert p1_runs[0].font.bold is True
    assert str(p1_runs[1].font.color.rgb) == "2E7D32"
    assert p1_runs[1].font.size.pt == pytest.approx(11.0)

    # List item bold lead-in
    assert doc.paragraphs[2].runs[0].text == "CapEx Discipline:"
    assert doc.paragraphs[2].runs[0].font.bold is True

    # Callout box rendered as 1x1 shaded table with thick left accent border + cantSplit
    tbl = doc.tables[0]
    assert len(tbl.rows) == 1 and len(tbl.columns) == 1
    assert tbl.rows[0]._tr.trPr.find(qn("w:cantSplit")) is not None
    tc_xml = tbl.cell(0, 0)._tc.xml
    assert 'w:fill="EEF4FA"' in tc_xml
    assert 'w:color="1F4E79"' in tc_xml
    assert 'w:sz="24"' in tc_xml
    assert "EXECUTIVE TAKEAWAY" in tbl.cell(0, 0).text
    assert "24.5%" in tbl.cell(0, 0).text


# ----------------------------------------------------------------------
# Capability 7: Accounting Subtotal & Total Rows + cantSplit
# ----------------------------------------------------------------------

@pytest.mark.asyncio
async def test_word_accounting_subtotal_total_rows_and_cant_split(tmp_path):
    wc = WordController()
    doc_id = (await wc.create_document(title="P&L"))["document_id"]
    data = [
        ["Line Item", "FY24", "FY25"],
        ["Revenue", "$100", "$120"],
        ["Gross Profit", "$60", "$74"],
        ["OpEx", "($35)", "($40)"],
        ["Net Income", "$25", "$34"],
    ]
    await wc.add_table(
        document_id=doc_id,
        data=data,
        header_formatting={"bold": True, "bg_color": "#1F4E79", "color": "#FFFFFF"},
        subtotal_rows=[2],
        total_rows=[-1],
        repeat_header=True,
    )
    doc = wc.active_documents[doc_id]["docx_object"]
    tbl = doc.tables[0]
    # All rows default cant_split_rows=True
    assert all(r._tr.trPr.find(qn("w:cantSplit")) is not None for r in tbl.rows)

    # Subtotal row (index 2): bold, #F2F4F8 shading, single top & bottom borders
    sub_cell = tbl.cell(2, 1)
    assert sub_cell.paragraphs[0].runs[0].font.bold is True
    assert 'w:fill="F2F4F8"' in sub_cell._tc.xml
    assert 'w:val="single"' in sub_cell._tc.xml

    # Total row (index -1 -> 4): bold, #E8EEF5 shading, bottom double accounting border
    tot_cell = tbl.cell(4, 1)
    assert tot_cell.paragraphs[0].runs[0].font.bold is True
    assert 'w:fill="E8EEF5"' in tot_cell._tc.xml
    assert 'w:val="double"' in tot_cell._tc.xml

    # Opt-out cant_split_rows=False
    await wc.add_table(document_id=doc_id, data=[["A", "B"], ["1", "2"]], cant_split_rows=False)
    tbl2 = doc.tables[1]
    assert all(r._tr.trPr is None or r._tr.trPr.find(qn("w:cantSplit")) is None for r in tbl2.rows)


# ----------------------------------------------------------------------
# Capability 2: PowerPoint Native Financial Charts & Media Export
# ----------------------------------------------------------------------

@pytest.mark.asyncio
async def test_powerpoint_native_financial_charts_xml(tmp_path):
    pc = PowerPointController()
    pres = await pc.create_presentation(title="Financial Charts")
    pres_id = pres["presentation_id"]

    # 1. Combo chart (column primary + line secondary axis)
    s_combo = await pc.add_slide(presentation_id=pres_id, layout="Blank")
    await pc.create_chart(
        slide_id=s_combo["slide_id"],
        chart_type="combo",
        title="Revenue vs EBITDA Margin",
        categories=["FY23", "FY24", "FY25"],
        series=[
            {"name": "Revenue ($M)", "values": [100, 125, 155], "axis": "primary"},
            {"name": "EBITDA %", "values": [0.18, 0.21, 0.24], "axis": "secondary", "type": "line"},
        ],
        number_format="$#,##0",
        secondary_number_format="0.0%",
    )

    # 2. Native Office chartEx Waterfall bridge chart
    s_wf = await pc.add_slide(presentation_id=pres_id, layout="Blank")
    await pc.create_chart(
        slide_id=s_wf["slide_id"],
        chart_type="waterfall",
        title="EBITDA Bridge",
        categories=["FY24", "Volume", "Price", "Inflation", "FY25"],
        series=[{"name": "Bridge", "values": [100, 30, 15, -10, 135]}],
    )

    # 3. Horizontal Tornado / Sensitivity chart
    s_tor = await pc.add_slide(presentation_id=pres_id, layout="Blank")
    await pc.create_chart(
        slide_id=s_tor["slide_id"],
        chart_type="tornado",
        title="DCF Valuation Sensitivity ($M)",
        options={"baseline": 100.0},
        series=[
            {"label": "Terminal Growth", "low": 92, "high": 109},
            {"label": "WACC (+/- 100 bps)", "low": 78, "high": 128},
            {"label": "EBITDA Margin", "low": 88, "high": 114},
        ],
    )

    out_pptx = tmp_path / "charts.pptx"
    await pc.save_presentation(presentation_id=pres_id, file_path=str(out_pptx))

    c_ns = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    cx_ns = "http://schemas.microsoft.com/office/drawing/2014/chartex"
    with zipfile.ZipFile(out_pptx, "r") as zf:
        classic_parts = sorted(n for n in zf.namelist() if n.startswith("ppt/charts/chart") and not n.startswith("ppt/charts/chartEx") and n.endswith(".xml"))
        chartex_parts = sorted(n for n in zf.namelist() if n.startswith("ppt/charts/chartEx") and n.endswith(".xml"))
        assert len(classic_parts) == 2
        assert len(chartex_parts) == 1

        # Chart 1: Combo has barChart + lineChart + 2 valAx (primary left + secondary right with 0.0%)
        c1 = etree.fromstring(zf.read(classic_parts[0]))
        pa1 = c1.find(f".//{{{c_ns}}}plotArea")
        assert pa1.find(f"{{{c_ns}}}barChart") is not None
        assert pa1.find(f"{{{c_ns}}}lineChart") is not None
        val_axes = pa1.findall(f"{{{c_ns}}}valAx")
        assert len(val_axes) == 2
        assert any(ax.find(f"{{{c_ns}}}axPos").get("val") == "r" for ax in val_axes)
        assert b"0.0%" in zf.read(classic_parts[0])

        # Chart 2: Native chartEx Waterfall has layoutId='waterfall' and subtotals
        c2 = etree.fromstring(zf.read(chartex_parts[0]))
        wf_ser = c2.find(f".//{{{cx_ns}}}series")
        assert wf_ser is not None and wf_ser.get("layoutId") == "waterfall"
        subtotals = [el.get("val") for el in c2.findall(f".//{{{cx_ns}}}subtotals/{{{cx_ns}}}idx")]
        assert subtotals == ["0", "4"]

        # Chart 3: Tornado has 3 stacked horizontal bar series sorted with widest spread (WACC) on top (last)
        c3 = etree.fromstring(zf.read(classic_parts[1]))
        bar3 = c3.find(f".//{{{c_ns}}}barChart")
        assert bar3.find(f"{{{c_ns}}}barDir").get("val") == "bar"
        cat_pts = [el.text for el in c3.findall(f".//{{{c_ns}}}ser[1]/{{{c_ns}}}cat//{{{c_ns}}}v")]
        assert cat_pts[-1] == "WACC (+/- 100 bps)"


@pytest.mark.asyncio
async def test_powerpoint_export_png_fallback_and_focus_guard(tmp_path):
    pc = PowerPointController()
    pres = await pc.create_presentation(title="Export Deck")
    pres_id = pres["presentation_id"]
    out_png = tmp_path / "chart.png"

    # Mock AppleScript export on controller
    mock_exp = AsyncMock(
        return_value={
            "status": "success",
            "file_path": str(out_png),
            "format": "png",
            "slide_index": 0,
            "export_scope": "chart_shape",
            "method": "applescript_export",
        }
    )
    with patch.object(pc.applescript, "export_powerpoint_media", new=mock_exp):
        res = await pc.save_presentation(
            presentation_id=pres_id,
            file_path=str(out_png),
            format="png",
            slide_index=0,
            chart_only=True,
        )
        assert res["export_scope"] == "chart_shape"
        assert res["presentation_id"] == pres_id
        # Staged pptx must be cleaned up
        assert not list(pc.temp_dir.glob(".m365_ppt_stage_*.pptx"))

    # Write-boundary guard rejects exporting into MCP project folder
    with pytest.raises(PermissionError):
        await pc.save_presentation(
            presentation_id=pres_id,
            file_path=str(REPO_ROOT / "illegal_export.png"),
            format="png",
            slide_index=0,
        )

    # Bridge FocusCollisionError when PowerPoint is frontmost on another deck
    bridge = AppleScriptBridge()
    dummy_pptx = tmp_path / "src.pptx"
    Presentation().save(str(dummy_pptx))
    with patch.object(
        bridge,
        "_preflight_ppt_frontmost_state",
        new=AsyncMock(return_value=("Microsoft PowerPoint", "OtherUserDeck.pptx")),
    ):
        with pytest.raises(FocusCollisionError):
            await bridge.export_powerpoint_media(
                source_pptx=str(dummy_pptx),
                output_path=str(tmp_path / "blocked.png"),
                file_format="png",
                slide_index=0,
            )

    # Bridge slide_fallback moves Slide1.PNG into output_path cleanly
    async def _fake_osascript(_script, args=None, timeout=None):
        stage_dir = Path(args[1])
        _write_png(stage_dir / "Slide1.PNG")
        return "slide_fallback"

    fb_out = tmp_path / "fallback_chart.png"
    with patch.object(bridge, "_preflight_ppt_frontmost_state", new=AsyncMock(return_value=("Finder", ""))), \
         patch.object(bridge, "execute_applescript", new=AsyncMock(side_effect=_fake_osascript)):
        fb_res = await bridge.export_powerpoint_media(
            source_pptx=str(dummy_pptx),
            output_path=str(fb_out),
            file_format="png",
            slide_index=0,
            chart_only=True,
        )
        assert fb_res["export_scope"] == "slide_fallback"
        assert fb_out.is_file() and fb_out.read_bytes().startswith(b"\x89PNG")


# ----------------------------------------------------------------------
# Lossless OOXML Extension Preservation (Word & PowerPoint)
# ----------------------------------------------------------------------

@pytest.mark.asyncio
async def test_lossless_ooxml_preservation_word_and_powerpoint(tmp_path):
    # 1. Word .docx with modern comments extension part + customXml
    base_docx = tmp_path / "hand_authored.docx"
    d = Document()
    d.add_paragraph("Original hand-authored paragraph")
    d.save(str(base_docx))

    ext_docx = tmp_path / "hand_authored_ext.docx"
    ext_ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"
    ext_rel = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"
    with zipfile.ZipFile(base_docx, "r") as zin, zipfile.ZipFile(ext_docx, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(
                    b"</Types>",
                    (
                        f'<Override PartName="/word/commentsExtended.xml" ContentType="{ext_ct}"/>'
                        '<Override PartName="/customXml/item99.xml" ContentType="application/xml"/>'
                        "</Types>"
                    ).encode(),
                )
            elif item.filename == "word/_rels/document.xml.rels":
                data = data.replace(
                    b"</Relationships>",
                    f'<Relationship Id="rId901" Type="{ext_rel}" Target="commentsExtended.xml"/></Relationships>'.encode(),
                )
            zout.writestr(item, data)
        zout.writestr("word/commentsExtended.xml", b'<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/>')
        zout.writestr("customXml/item99.xml", b"<userCustomData>keep-me</userCustomData>")

    wc = WordController()
    opened = await wc.open_document(str(ext_docx))
    await wc.add_paragraph(document_id=opened["document_id"], text="**Added** by MCP")
    saved_docx = tmp_path / "hand_authored_saved.docx"
    with patch.object(wc.applescript, "is_app_running", new=AsyncMock(return_value=False)):
        await wc.save_document(document_id=opened["document_id"], file_path=str(saved_docx))

    with zipfile.ZipFile(saved_docx, "r") as zc:
        names = set(zc.namelist())
        assert "word/commentsExtended.xml" in names
        assert "customXml/item99.xml" in names
        assert b"keep-me" in zc.read("customXml/item99.xml")
        ct_text = zc.read("[Content_Types].xml").decode()
        assert ext_ct in ct_text
        assert 'PartName="/word/commentsExtended.xml"' in ct_text
        rels_text = zc.read("word/_rels/document.xml.rels").decode()
        assert "commentsExtended.xml" in rels_text

    # 2. PowerPoint .pptx template with commentAuthors + unreferenced customXml
    base_pptx = tmp_path / "hand_deck.pptx"
    Presentation().save(str(base_pptx))
    ext_pptx = tmp_path / "hand_deck_ext.pptx"
    ppt_ct = "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"
    ppt_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors"
    with zipfile.ZipFile(base_pptx, "r") as zin, zipfile.ZipFile(ext_pptx, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(
                    b"</Types>",
                    (
                        f'<Override PartName="/ppt/commentAuthors.xml" ContentType="{ppt_ct}"/>'
                        '<Override PartName="/customXml/item99.xml" ContentType="application/xml"/>'
                        "</Types>"
                    ).encode(),
                )
            elif item.filename == "ppt/_rels/presentation.xml.rels":
                data = data.replace(
                    b"</Relationships>",
                    f'<Relationship Id="rId902" Type="{ppt_rel}" Target="commentAuthors.xml"/></Relationships>'.encode(),
                )
            zout.writestr(item, data)
        zout.writestr("ppt/commentAuthors.xml", b'<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>')
        zout.writestr("customXml/item99.xml", b"<pptCustom>preserve-me</pptCustom>")

    pc = PowerPointController()
    p_meta = await pc.create_presentation(title="Updated Deck", template_path=str(ext_pptx))
    saved_pptx = tmp_path / "hand_deck_saved.pptx"
    await pc.save_presentation(presentation_id=p_meta["presentation_id"], file_path=str(saved_pptx))

    with zipfile.ZipFile(saved_pptx, "r") as zc:
        names = set(zc.namelist())
        assert "ppt/commentAuthors.xml" in names
        assert "customXml/item99.xml" in names
        assert b"preserve-me" in zc.read("customXml/item99.xml")
        ct_text = zc.read("[Content_Types].xml").decode()
        assert ppt_ct in ct_text
        assert 'PartName="/ppt/commentAuthors.xml"' in ct_text


# ----------------------------------------------------------------------
# Plugin Tool-Count Map Parity
# ----------------------------------------------------------------------

def _load_settings_core(plugin_slug: str):
    path = REPO_ROOT / "antigravity" / "plugins" / plugin_slug / "app" / "settings_core.py"
    spec = importlib.util.spec_from_file_location(f"settings_core_{plugin_slug}", path)
    mod = importlib.util.module_from_spec(spec)
    assert spec and spec.loader
    spec.loader.exec_module(mod)
    return mod


@pytest.mark.parametrize(
    ("profile", "mode", "enable_as"),
    [
        ("WORD,POWERPOINT", "frontier", "true"),
        ("WORD,POWERPOINT", "frontier", "false"),
        ("WORD", "frontier", "true"),
        ("POWERPOINT", "frontier", "true"),
        ("COMPACT", "frontier", "true"),
        ("WORD,POWERPOINT,CHARTS", "frontier", "true"),
        ("WORD,CHARTS", "standard", "true"),
        ("POWERPOINT,CHARTS", "standard", "true"),
        ("FULL", "frontier", "true"),
    ],
)
def test_plugin_tool_count_map_matches_server_registration(profile, mode, enable_as):
    wp_core = _load_settings_core("word-ppt-365-mcp-sjr")
    env = dict(os.environ)
    env["M365_MCP_PROFILE"] = profile
    env["M365_MCP_MODE"] = mode
    env["M365_MCP_ENABLE_APPLESCRIPT"] = enable_as
    code = (
        f"import sys; sys.path.insert(0, {str(SRC_DIR)!r}); "
        "import m365_mac_mcp_server as s; print(len(s._REGISTERED_TOOL_NAMES))"
    )
    proc = subprocess.run(
        [sys.executable, "-c", code],
        env=env,
        capture_output=True,
        text=True,
        check=True,
        timeout=30,
    )
    actual = int(proc.stdout.strip().splitlines()[-1])
    assert wp_core.TOOL_COUNT_MAP[(profile, mode, enable_as)] == actual


# ----------------------------------------------------------------------
# Code-Review P0/P1 Regression Guards (ECMA-376 XSD, Live Safety, Tornado Math, OOXML Caps)
# ----------------------------------------------------------------------

@pytest.mark.asyncio
async def test_p0_p1_ooxml_xsd_order_chart_labels_tornado_and_live_safety(tmp_path):
    c_ns = "http://schemas.openxmlformats.org/drawingml/2006/chart"

    # 1. PowerPoint chart XSD order, showVal=1, hidden Base/Offset legend entries, and combo validation
    pc = PowerPointController()
    pres_id = (await pc.create_presentation(title="XSD Check"))["presentation_id"]

    # Combo all-secondary must raise ValueError
    s0 = await pc.add_slide(presentation_id=pres_id, layout="Blank")
    with pytest.raises(ValueError, match="at least 1 primary series"):
        await pc.create_chart(
            slide_id=s0["slide_id"],
            chart_type="combo",
            categories=["FY24", "FY25"],
            series=[{"name": "Only Line", "values": [10, 20], "axis": "secondary"}],
        )

    # Valid combo + diverging baseline=0 tornado + off-baseline tornado
    s1 = await pc.add_slide(presentation_id=pres_id, layout="Blank")
    await pc.create_chart(
        slide_id=s1["slide_id"],
        chart_type="combo",
        categories=["FY24", "FY25"],
        series=[
            {"name": "Rev", "values": [100, 125], "axis": "primary"},
            {"name": "Margin", "values": [0.2, 0.24], "axis": "secondary", "type": "line"},
        ],
        secondary_number_format="0.0%",
    )
    s2 = await pc.add_slide(presentation_id=pres_id, layout="Blank")
    await pc.create_chart(
        slide_id=s2["slide_id"],
        chart_type="tornado",
        options={"baseline": 0.0},
        series=[{"label": "FX Delta", "low": -15, "high": 20}],
    )
    s3 = await pc.add_slide(presentation_id=pres_id, layout="Blank")
    await pc.create_chart(
        slide_id=s3["slide_id"],
        chart_type="tornado",
        options={"baseline": 100.0},
        series=[
            {"label": "Above Base", "low": 110, "high": 130},
            {"label": "Below Base", "low": 70, "high": 90},
        ],
    )
    out_pptx = tmp_path / "xsd_charts.pptx"
    await pc.save_presentation(presentation_id=pres_id, file_path=str(out_pptx))

    with zipfile.ZipFile(out_pptx, "r") as zf:
        charts = sorted(n for n in zf.namelist() if n.startswith("ppt/charts/chart") and not n.startswith("ppt/charts/chartEx") and n.endswith(".xml"))
        # Combo chart: CT_LineSer spPr/marker precede cat/val, no invertIfNegative, positive axId, crossBetween, showVal=1
        c_combo = etree.fromstring(zf.read(charts[0]))
        line_ser = c_combo.find(f".//{{{c_ns}}}lineChart/{{{c_ns}}}ser")
        line_tags = [el.tag.rsplit("}", 1)[-1] for el in line_ser]
        assert "invertIfNegative" not in line_tags
        assert line_tags.index("spPr") < line_tags.index("cat") < line_tags.index("val")
        assert line_tags.index("marker") < line_tags.index("cat")
        val_axes = c_combo.findall(f".//{{{c_ns}}}plotArea/{{{c_ns}}}valAx")
        val2 = [ax for ax in val_axes if ax.find(f"{{{c_ns}}}axPos").get("val") == "r"][0]
        assert int(val2.find(f"{{{c_ns}}}axId").get("val")) > 0
        assert val2.find(f"{{{c_ns}}}crosses").get("val") in ("autoZero", "max")
        assert val2.find(f"{{{c_ns}}}crossBetween").get("val") == "between"
        assert c_combo.find(f".//{{{c_ns}}}barChart//{{{c_ns}}}showVal").get("val") == "1"

        # Tornado baseline=0 diverging: Downside = -15, Upside = +20, Offset hidden in legend
        c_div = etree.fromstring(zf.read(charts[1]))
        div_sers = c_div.findall(f".//{{{c_ns}}}barChart/{{{c_ns}}}ser")
        assert [el.tag.rsplit("}", 1)[-1] for el in div_sers[0]].index("spPr") < [el.tag.rsplit("}", 1)[-1] for el in div_sers[0]].index("cat")
        down_v = float(div_sers[1].find(f".//{{{c_ns}}}val//{{{c_ns}}}v").text)
        up_v = float(div_sers[2].find(f".//{{{c_ns}}}val//{{{c_ns}}}v").text)
        assert down_v == pytest.approx(-15.0)
        assert up_v == pytest.approx(20.0)
        leg_entries = c_div.findall(f".//{{{c_ns}}}legend/{{{c_ns}}}legendEntry")
        assert leg_entries and leg_entries[0].find(f"{{{c_ns}}}delete").get("val") == "1"

        # Off-baseline tornado: Below Base (70..90 vs 100) has offset=70, down=20, up=0; Above Base (110..130) has offset=110, down=0, up=20
        c_off = etree.fromstring(zf.read(charts[2]))
        off_sers = c_off.findall(f".//{{{c_ns}}}barChart/{{{c_ns}}}ser")
        offsets = [float(el.text) for el in off_sers[0].findall(f".//{{{c_ns}}}val//{{{c_ns}}}v")]
        downs = [float(el.text) for el in off_sers[1].findall(f".//{{{c_ns}}}val//{{{c_ns}}}v")]
        ups = [float(el.text) for el in off_sers[2].findall(f".//{{{c_ns}}}val//{{{c_ns}}}v")]
        assert sorted(offsets) == [70.0, 110.0]
        assert sorted(downs) == [0.0, 20.0]
        assert sorted(ups) == [0.0, 20.0]

    # 2. Word w:tcPr & w:pPr XSD element order + Landscape right tab stop
    wc = WordController()
    did = (await wc.create_document(title="XSD Word"))["document_id"]
    await wc.add_paragraph(
        document_id=did,
        text="Shaded and bordered",
        formatting={"alignment": "center", "space_after": 6, "bg_color": "#F2F4F8", "border_bottom": True},
    )
    await wc.add_table(
        document_id=did,
        data=[["Item", "Val"], ["Total", "$100"]],
        cell_padding={"top": 4, "bottom": 4},
        body_formatting={"vertical_alignment": "center"},
        total_rows=[-1],
    )
    await wc.configure_layout(
        document_id=did,
        orientation="landscape",
        margins={"left": 0.5, "right": 0.5},
        footer={"left": "Left", "page_numbers": True},
    )
    doc = wc.active_documents[did]["docx_object"]
    p_tags = [el.tag.rsplit("}", 1)[-1] for el in doc.paragraphs[0]._p.pPr]
    assert p_tags.index("pBdr") < p_tags.index("shd") < p_tags.index("spacing") < p_tags.index("jc")
    tc_tags = [el.tag.rsplit("}", 1)[-1] for el in doc.tables[0].cell(1, 0)._tc.tcPr]
    assert tc_tags.index("tcBorders") < tc_tags.index("shd") < tc_tags.index("tcMar") < tc_tags.index("vAlign")
    # Landscape 11" - 0.5" - 0.5" = 10.0" right tab stop on footer
    ftr_stops = list(doc.sections[0].footer.paragraphs[0].paragraph_format.tab_stops)
    assert len(ftr_stops) == 2
    assert ftr_stops[1].position.inches == pytest.approx(10.0, abs=0.05)

    # 3. save_document(refresh_fields=True) closes clean stale Word window before reloading from disk
    saved_w = tmp_path / "clean_open.docx"
    close_mock = AsyncMock(return_value={"status": "success"})
    upd_mock = AsyncMock(return_value={"status": "success", "toc_updated": 1, "tof_updated": 0, "fields_updated": 2})
    with patch.object(wc.applescript, "is_app_running", new=AsyncMock(return_value=True)), \
         patch.object(
             wc.applescript,
             "list_open_word_documents",
             new=AsyncMock(
                 return_value=[{"name": "clean_open.docx", "full_name": str(saved_w.resolve()), "saved": True}]
             ),
         ), \
         patch.object(wc.applescript, "close_word_document", new=close_mock), \
         patch.object(wc.applescript, "update_word_fields", new=upd_mock):
        await wc.save_document(document_id=did, file_path=str(saved_w), refresh_fields=True)
        close_mock.assert_awaited_once_with(document_name="clean_open.docx", save_changes="no")
        upd_mock.assert_awaited_once()

    # 4. word_live_update_fields is marked destructive and rejects internal /tmp paths
    assert "word_live_update_fields" in srv._DESTRUCTIVE_TOOLS
    tmp_internal = wc.temp_dir / "internal_only.docx"
    Document().save(str(tmp_internal))
    try:
        res_tmp = await srv.word_live_update_fields(file_path=str(tmp_internal))
        assert res_tmp["status"] == "error"
        assert "internal temporary file" in res_tmp["error"].lower()
    finally:
        if tmp_internal.exists():
            tmp_internal.unlink()

    # 5. ooxml_preserve enforces bounded reads and survives corrupt [Content_Types].xml
    from utils.ooxml_preserve import reconcile_ooxml_package, snapshot_ooxml_package

    big_zip = tmp_path / "bounded.docx"
    with zipfile.ZipFile(big_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", b"<bad-xml")
        zf.writestr("customXml/huge.xml", b"A" * 2048)
    snap = snapshot_ooxml_package(big_zip, max_bytes=512)
    assert "customXml/huge.xml" not in snap["parts"]
    # Corrupt [Content_Types].xml on reconcile logs warning and does not raise
    reconcile_ooxml_package(big_zip, {"parts": {"customXml/x.xml": b"<x/>"}, "ct_overrides": {"/customXml/x.xml": "application/xml"}})


@pytest.mark.asyncio
async def test_word_native_footnotes_and_roundtrip(tmp_path):
    """Verify native word/footnotes.xml creation, superscript references, match_text splitting, table cell footnotes, and round-trip preservation."""
    from lxml import etree

    wc = WordController()
    c = await wc.create_document(title="Footnotes Test", language="es-DO")
    did = c["document_id"]
    try:
        await wc.add_paragraph(document_id=did, text="EBITDA reached $42.5M in FY2025 before adjustments.")
        await wc.add_table(document_id=did, data=[["Metric", "Value"], ["IRR", "18.4%"]])

        fn1 = await wc.add_footnote(
            document_id=did,
            text="Excludes **one-time** restructuring charges.",
            paragraph_index=-1,
            match_text="$42.5M",
            formatting={"font_size": 8.5, "color": "#595959"},
        )
        assert fn1["status"] == "success"
        assert fn1["footnote_id"] == 1
        assert fn1["location"] == "body"

        fn2 = await wc.add_footnote(
            document_id=did,
            text="Calculated on unlevered cash flows.",
            table_index=0,
            row=1,
            column=0,
        )
        assert fn2["status"] == "success"
        assert fn2["footnote_id"] == 2
        assert fn2["location"] == "table"

        with pytest.raises(ValueError, match="not found"):
            await wc.add_footnote(document_id=did, text="Missing anchor", paragraph_index=-1, match_text="NONEXISTENT")

        out_path = tmp_path / "footnotes.docx"
        await wc.save_document(document_id=did, file_path=str(out_path))
    finally:
        await wc.close_document(did)

    with zipfile.ZipFile(out_path, "r") as zf:
        names = set(zf.namelist())
        assert "word/footnotes.xml" in names
        ct_xml = zf.read("[Content_Types].xml").decode("utf-8")
        assert "wordprocessingml.footnotes+xml" in ct_xml
        rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8")
        assert "relationships/footnotes" in rels_xml
        settings_xml = zf.read("word/settings.xml").decode("utf-8")
        assert "footnotePr" in settings_xml
        styles_xml = zf.read("word/styles.xml").decode("utf-8")
        assert 'styleId="FootnoteReference"' in styles_xml
        assert 'val="superscript"' in styles_xml
        assert 'styleId="FootnoteText"' in styles_xml

        fn_root = etree.fromstring(zf.read("word/footnotes.xml"))
        w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        fn_ids = [el.get(f"{w_ns}id") for el in fn_root.findall(f"{w_ns}footnote")]
        assert "-1" in fn_ids and "0" in fn_ids and "1" in fn_ids and "2" in fn_ids
        fn_xml_str = zf.read("word/footnotes.xml").decode("utf-8")
        assert "one-time" in fn_xml_str and "unlevered cash flows" in fn_xml_str
        # ECMA-376 CT_RPr order: <w:color> must precede <w:sz> / <w:szCs>
        assert fn_xml_str.index("w:color") < fn_xml_str.index("w:sz")

        doc_xml_str = zf.read("word/document.xml").decode("utf-8")
        assert 'footnoteReference w:id="1"' in doc_xml_str
        assert 'footnoteReference w:id="2"' in doc_xml_str

    # Round-trip: reopen saved docx and append a 3rd footnote without losing #1 or #2
    opened = await wc.open_document(str(out_path))
    did2 = opened["document_id"]
    try:
        fn3 = await wc.add_footnote(document_id=did2, text="Third methodology note.", paragraph_index=-1)
        assert fn3["footnote_id"] == 3
        out2 = tmp_path / "footnotes_rt.docx"
        await wc.save_document(document_id=did2, file_path=str(out2))
    finally:
        await wc.close_document(did2)

    with zipfile.ZipFile(out2, "r") as zf:
        fn_root2 = etree.fromstring(zf.read("word/footnotes.xml"))
        w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        fn_ids2 = [el.get(f"{w_ns}id") for el in fn_root2.findall(f"{w_ns}footnote")]
        assert {"-1", "0", "1", "2", "3"}.issubset(set(fn_ids2))


@pytest.mark.asyncio
async def test_table_of_tables_custom_spanish_label_and_cell_padding_inheritance(tmp_path):
    """Verify table_of_tables respects custom label='Tabla', defaults to 'Table', and cell_padding pt/inheritance."""
    wc = WordController()
    c = await wc.create_document(title="Spanish Refs & Table Padding")
    did = c["document_id"]
    try:
        r_es = await wc.add_reference(document_id=did, kind="table_of_tables", label="Tabla", title="Índice de Tablas")
        assert r_es["label"] == "Tabla"
        r_en = await wc.add_reference(document_id=did, kind="table_of_tables")
        assert r_en["label"] == "Table"

        # Table 0: omit cell_padding -> zero <w:tcMar> (inherits <w:tblCellMar> from table style)
        await wc.add_table(document_id=did, data=[["A", "B"], ["1", "2"]], style="Table Grid")
        # Table 1: explicit cell_padding in points -> 4pt=80dxa, 6pt=120dxa
        await wc.add_table(
            document_id=did,
            data=[["C", "D"], ["3", "4"]],
            cell_padding={"top": 4, "bottom": 4, "left": 6, "right": 6},
        )
        # Table 2: explicit padding then cleared via cell_padding={}
        await wc.add_table(
            document_id=did,
            data=[["E", "F"], ["5", "6"]],
            cell_padding={"top": 5, "bottom": 5, "left": 8, "right": 8},
        )
        await wc.format_table(document_id=did, table_index=2, cell_padding={})

        out_path = tmp_path / "refs_padding.docx"
        await wc.save_document(document_id=did, file_path=str(out_path))
    finally:
        await wc.close_document(did)

    with zipfile.ZipFile(out_path, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        assert 'TOC \\h \\z \\c "Tabla"' in doc_xml
        assert 'TOC \\h \\z \\c "Table"' in doc_xml

    doc = Document(str(out_path))
    qn_tcmar = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tcMar"
    qn_top = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}top"
    qn_left = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}left"
    qn_w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w"
    # Table 0 has zero <w:tcMar>
    assert doc.tables[0].cell(0, 0)._tc.find(f".//{qn_tcmar}") is None
    # Table 1 has exact pt -> dxa (4pt=80, 6pt=120)
    t1_mar = doc.tables[1].cell(0, 0)._tc.find(f".//{qn_tcmar}")
    assert t1_mar is not None
    assert t1_mar.find(qn_top).get(qn_w) == "80"
    assert t1_mar.find(qn_left).get(qn_w) == "120"
    # Table 2 had <w:tcMar> cleared by format_table(cell_padding={})
    assert doc.tables[2].cell(0, 0)._tc.find(f".//{qn_tcmar}") is None


@pytest.mark.asyncio
async def test_landscape_portrait_section_breaks_auto_resize_header_footer(tmp_path):
    """Verify Portrait -> Landscape -> Portrait section breaks auto-clone, preserve logo rels, and resize header/footer widths."""
    from lxml import etree

    # Create a tiny valid 1x1 PNG logo
    logo_path = tmp_path / "logo.png"
    logo_path.write_bytes(
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
        b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0"
        b"\x00\x00\x03\x01\x01\x00\x18\xdd\x8d\xb0\x00\x00\x00\x00IEND\xaeB`\x82"
    )

    wc = WordController()
    c = await wc.create_document(title="Orientation Auto-Width")
    did = c["document_id"]
    try:
        # Section 0: Portrait 8.5" x 11", margins 0.85" -> printable width 6.8" (9792 dxa)
        r0 = await wc.configure_layout(
            document_id=did,
            orientation="portrait",
            margins={"top": 0.85, "bottom": 0.85, "left": 0.85, "right": 0.85},
            header={"left": "Executive Report", "center": "Confidential", "right": "FY2025", "logo_path": str(logo_path), "logo_width": 0.5},
            footer={"left": "Client Memo", "page_numbers": True},
        )
        assert r0["printable_width_inches"] == 6.8

        # Section 1: Landscape 11" x 8.5", margins 0.75" -> printable width 9.5" (13680 dxa), NO replacement header/footer
        r1 = await wc.configure_layout(
            document_id=did,
            add_section_break="new_page",
            orientation="landscape",
            margins={"top": 0.75, "bottom": 0.75, "left": 0.75, "right": 0.75},
        )
        assert r1["orientation"] == "landscape"
        assert r1["printable_width_inches"] == 9.5

        # Section 2: Return to Portrait 8.5" x 11", margins 0.85" -> printable width 6.8" (9792 dxa)
        r2 = await wc.configure_layout(
            document_id=did,
            add_section_break="new_page",
            orientation="portrait",
            margins={"top": 0.85, "bottom": 0.85, "left": 0.85, "right": 0.85},
        )
        assert r2["orientation"] == "portrait"
        assert r2["printable_width_inches"] == 6.8

        out_path = tmp_path / "orientations.docx"
        await wc.save_document(document_id=did, file_path=str(out_path))
    finally:
        await wc.close_document(did)

    doc = Document(str(out_path))
    assert len(doc.sections) == 3
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

    def _right_tab_pos(hf) -> int:
        tabs = [t for t in hf._element.findall(f".//{w_ns}tab") if t.get(f"{w_ns}val") == "right"]
        assert tabs, "Expected right-aligned tab stop"
        return int(tabs[0].get(f"{w_ns}pos"))

    # Section 0 stays Portrait 6.8" (9792 dxa)
    assert abs(_right_tab_pos(doc.sections[0].header) - 9792) <= 20
    # Section 1 auto-unlinked & widened to Landscape 9.5" (13680 dxa), preserving logo rel
    assert not doc.sections[1].header.is_linked_to_previous
    assert abs(_right_tab_pos(doc.sections[1].header) - 13680) <= 20
    assert abs(_right_tab_pos(doc.sections[1].footer) - 13680) <= 20
    assert any("image" in rel.reltype for rel in doc.sections[1].header.part.rels.values())
    # Section 2 auto-narrowed back to Portrait 6.8" (9792 dxa)
    assert not doc.sections[2].header.is_linked_to_previous
    assert abs(_right_tab_pos(doc.sections[2].header) - 9792) <= 20


@pytest.mark.asyncio
async def test_document_proofing_language_word_ppt_excel(tmp_path):
    """Verify BCP-47 language propagates across Word, PowerPoint, and Excel core/proofing XML."""
    from controllers.excel_controller import ExcelController
    from controllers.powerpoint_controller import PowerPointController

    # 1. Word
    wc = WordController()
    wd = await wc.create_document(title="Informe Financiero", language="es-DO")
    wd_id = wd["document_id"]
    try:
        assert wd["language"] == "es-DO"
        await wc.add_paragraph(document_id=wd_id, text="Resumen Ejecutivo")
        w_out = tmp_path / "es_do.docx"
        await wc.save_document(document_id=wd_id, file_path=str(w_out))
        upd = await wc.set_document_properties(document_id=wd_id, language="fr-FR")
        assert upd["properties"]["language"] == "fr-FR"
    finally:
        await wc.close_document(wd_id)

    with zipfile.ZipFile(w_out, "r") as zf:
        assert "es-DO" in zf.read("docProps/core.xml").decode("utf-8")
        assert 'w:val="es-DO"' in zf.read("word/styles.xml").decode("utf-8")

    # 2. PowerPoint
    pc = PowerPointController()
    pd = await pc.create_presentation(title="Presentación Ejecutiva", language="es-DO")
    pd_id = pd["presentation_id"]
    try:
        assert pd["language"] == "es-DO"
        await pc.add_text(slide_id=pd["first_slide_id"], text="Resultados Q4")
        p_out = tmp_path / "es_do.pptx"
        await pc.save_presentation(presentation_id=pd_id, file_path=str(p_out))
    finally:
        pc.active_presentations.pop(pd_id, None)

    with zipfile.ZipFile(p_out, "r") as zf:
        assert "es-DO" in zf.read("docProps/core.xml").decode("utf-8")
        assert 'lang="es-DO"' in zf.read("ppt/slides/slide1.xml").decode("utf-8")

    # 3. Excel
    ec = ExcelController()
    ed = await ec.create_workbook(title="Modelo Financiero", language="es-DO")
    ed_id = ed["workbook_id"]
    try:
        assert ed["language"] == "es-DO"
        e_out = tmp_path / "es_do.xlsx"
        await ec.save_workbook(workbook_id=ed_id, file_path=str(e_out))
    finally:
        await ec.close_workbook(ed_id)

    with zipfile.ZipFile(e_out, "r") as zf:
        assert "es-DO" in zf.read("docProps/core.xml").decode("utf-8")


@pytest.mark.asyncio
async def test_word_live_update_fields_dropbox_hfs_save_fallback(tmp_path):
    """Verify update_word_fields skips redundant HFS probe when file_path is verified, passes POSIX fallback path, and normalizes Users: HFS paths."""
    from integrations.applescript_bridge import AppleScriptBridge

    bridge = AppleScriptBridge()
    # 1. HFS path missing volume prefix (e.g., Dropbox/CloudStorage FileProvider quirk) preserves leading /Users
    assert (
        bridge._normalize_office_full_name("Users:alice:Library:CloudStorage:Dropbox:Report.docx")
        == "/Users/alice/Library/CloudStorage/Dropbox/Report.docx"
    )

    # 2. update_word_fields(file_path=..., save_after=True) does not re-probe HFS via _assert_live_word_inplace_write_allowed
    #    and passes verified POSIX path as item 4 of argv with `save as` fallback inside AppleScript
    target = tmp_path / "dropbox_report.docx"
    Document().save(str(target))
    exec_mock = AsyncMock(return_value="dropbox_report.docx\x1f1\x1f1\x1f2")
    probe_mock = AsyncMock(side_effect=AssertionError("Should not run redundant HFS probe when file_path is already verified"))
    with patch.object(bridge, "open_word_file", new=AsyncMock(return_value={"document_name": "dropbox_report.docx", "already_open": False, "saved": True})), \
         patch.object(bridge, "_assert_live_word_inplace_write_allowed", new=probe_mock), \
         patch.object(bridge, "execute_applescript", new=exec_mock), \
         patch.object(bridge, "close_word_document", new=AsyncMock()):
        res = await bridge.update_word_fields(file_path=str(target), save_after=True, close_if_opened=True)

    assert res["status"] == "success"
    assert res["saved"] is True
    probe_mock.assert_not_awaited()
    script_arg = exec_mock.await_args.args[0]
    argv_arg = exec_mock.await_args.kwargs["args"]
    assert "save as targetDoc file name hfsPath file format format document" in script_arg
    assert argv_arg[3] == str(target.resolve())



