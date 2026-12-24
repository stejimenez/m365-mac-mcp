"""Focused regression tests for Word references suite, cross-references, native OOXML bibliography,
two-pass live refresh, word_batch_edit, compact receipts, word_audit_layout, document defaults,
outline mode, Excel Frontier sparse cols/non_zero_only, single-axis combo charts,
compound save+refresh+close, landscape full-bleed header auto-fit, and report_builder profile.
"""

from __future__ import annotations

import os
import subprocess
import sys
import zipfile
from pathlib import Path
from unittest.mock import AsyncMock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Inches
from lxml import etree

from controllers.excel_controller import ExcelController
from controllers.word_controller import WordController
from frontier.analyzer import FrontierExcelAnalyzer
from integrations.applescript_bridge import AppleScriptBridge
from utils.word_ooxml import BIB_NS, DS_NS, W_NS


# ------------------------------------------------------------------
# 1. Native <w:sdt> Automatic TOC, TOF/TOT/TOE, Mid-Document Insert
# ------------------------------------------------------------------


@pytest.mark.asyncio
async def test_word_automatic_toc_sdt_and_mid_document_insert(tmp_path):
    wc = WordController()
    doc_info = await wc.create_document(title="Annual Report")
    doc_id = doc_info["document_id"]

    await wc.add_paragraph(doc_id, text="Cover Page Title")
    h1 = await wc.add_heading(doc_id, text="Executive Summary", level=1)
    assert h1["bookmark_name"].startswith("_Ref_h1_")
    assert "text" not in h1  # Quiet/compact write receipt
    assert h1["char_count"] == len("Executive Summary")

    # Insert Automatic Table 1 TOC before paragraph 1 (between cover page and Executive Summary)
    toc_res = await wc.add_reference(
        doc_id,
        kind="toc",
        toc_style="automatic_1",
        min_level=1,
        max_level=2,
        include_hyperlinks=True,
        show_page_numbers=False,
        paragraph_index=1,
    )
    assert toc_res["status"] == "success"
    assert toc_res["sdt_wrapped"] is True
    assert toc_res["title"] == "Contents"
    assert toc_res["levels"] == "1-2"

    tof_res = await wc.add_reference(doc_id, kind="table_of_figures", paragraph_index=1)
    tot_res = await wc.add_reference(doc_id, kind="table_of_tables")
    toe_res = await wc.add_reference(doc_id, kind="table_of_equations")
    assert tof_res["label"] == "Figure"
    assert tot_res["label"] == "Table"
    assert toe_res["label"] == "Equation"

    out_path = tmp_path / "toc_sdt.docx"
    await wc.save_document(doc_id, str(out_path))

    # Zip round-trip verification & ISO/IEC 29500-1 <w:sdt> structure check
    reopened = Document(str(out_path))
    assert len(reopened.paragraphs) >= 2
    with zipfile.ZipFile(out_path, "r") as zf:
        doc_xml = etree.fromstring(zf.read("word/document.xml"))
        settings_xml = etree.fromstring(zf.read("word/settings.xml"))

    sdts = doc_xml.findall(f".//{{{W_NS}}}sdt")
    assert len(sdts) == 4
    galleries = [
        el.get(f"{{{W_NS}}}val")
        for el in doc_xml.findall(f".//{{{W_NS}}}docPartGallery")
    ]
    assert galleries == ["Table of Contents"] * 4

    instrs = [el.text for el in doc_xml.findall(f".//{{{W_NS}}}instrText") if el.text]
    assert any('TOC \\o "1-2" \\h \\z \\u \\n' in i for i in instrs)
    assert any('TOC \\h \\z \\c "Figure"' in i for i in instrs)
    assert any('TOC \\h \\z \\c "Table"' in i for i in instrs)
    assert any('TOC \\h \\z \\c "Equation"' in i for i in instrs)

    uf = settings_xml.find(f"{{{W_NS}}}updateFields")
    assert uf is not None and uf.get(f"{{{W_NS}}}val") == "true"


# ------------------------------------------------------------------
# 2. Auto-Bookmarks on Tables/Headings/Captions & Cross-References
# ------------------------------------------------------------------


@pytest.mark.asyncio
async def test_word_auto_bookmarks_and_cross_references(tmp_path):
    wc = WordController()
    doc_id = (await wc.create_document(title="XRef Test"))["document_id"]

    h1 = await wc.add_heading(doc_id, text="Market Analysis", level=1, bookmark_name="sec_market")
    assert h1["bookmark_name"] == "sec_market"

    tbl = await wc.add_table(
        doc_id,
        data=[["Metric", "FY26"], ["Revenue", "$100M"]],
        caption="Key Financial Metrics",
        caption_label="Table",
        caption_position="above",
        bookmark_name="tbl_metrics",
    )
    assert tbl["bookmark_name"] == "tbl_metrics"

    cap = await wc.add_reference(
        doc_id,
        kind="caption",
        label="Figure",
        caption_text="Revenue Bridge FY25-FY26",
    )
    assert cap["bookmark_name"].startswith("_Ref_figure_")

    # Anchor inline cross-references into a body paragraph via match_text
    p_res = await wc.add_paragraph(
        doc_id,
        text="As shown in {{TBL}} on page {{PG}} and discussed in {{SEC}}.",
    )
    assert "text" not in p_res  # Quiet receipt
    assert p_res["char_count"] > 0

    xr_tbl = await wc.add_reference(
        doc_id,
        kind="cross_reference",
        target_bookmark="tbl_metrics",
        ref_format="label_and_number",
        paragraph_index=p_res["paragraph_index"],
        match_text="{{TBL}}",
        replace_match=True,
    )
    assert xr_tbl["target_bookmark"] == "tbl_metrics_lbl"

    xr_pg = await wc.add_reference(
        doc_id,
        kind="cross_reference",
        target_bookmark="tbl_metrics",
        ref_format="page_number",
        paragraph_index=p_res["paragraph_index"],
        match_text="{{PG}}",
        replace_match=True,
    )
    assert xr_pg["ref_format"] == "page_number"

    # Target by target_text (case-insensitive substring) on heading
    xr_sec = await wc.add_reference(
        doc_id,
        kind="cross_reference",
        target_text="market analysis",
        ref_format="text",
        paragraph_index=p_res["paragraph_index"],
        match_text="{{SEC}}",
        replace_match=True,
    )
    assert xr_sec["target_bookmark"] == "sec_market"

    # Invalid bookmark raises ValueError cleanly
    with pytest.raises(ValueError, match="not found"):
        await wc.add_reference(doc_id, kind="cross_reference", target_bookmark="nonexistent_bm")

    out_path = tmp_path / "xrefs.docx"
    await wc.save_document(doc_id, str(out_path))

    with zipfile.ZipFile(out_path, "r") as zf:
        doc_xml = etree.fromstring(zf.read("word/document.xml"))
    instrs = [el.text for el in doc_xml.findall(f".//{{{W_NS}}}instrText") if el.text]
    assert any("REF tbl_metrics_lbl \\h" in i for i in instrs)
    assert any("PAGEREF tbl_metrics \\h" in i for i in instrs)
    assert any("REF sec_market \\h" in i for i in instrs)
    # Verify placeholder tokens were cleanly replaced
    full_txt = "".join(el.text or "" for el in doc_xml.findall(f".//{{{W_NS}}}t"))
    assert "{{TBL}}" not in full_txt
    assert "{{PG}}" not in full_txt
    assert "{{SEC}}" not in full_txt


# ------------------------------------------------------------------
# 3. Native OOXML Bibliography (customXml b:Sources) & Citations
# ------------------------------------------------------------------


@pytest.mark.asyncio
async def test_word_native_ooxml_bibliography_and_citations(tmp_path):
    wc = WordController()
    doc_id = (await wc.create_document(title="Research Paper"))["document_id"]

    p_res = await wc.add_paragraph(doc_id, text="Discounted cash flow valuation is standard practice.")
    cite_res = await wc.add_reference(
        doc_id,
        kind="citation",
        source={
            "tag": "Damodaran2024",
            "source_type": "Book",
            "authors": ["Damodaran, Aswath"],
            "title": "Investment Valuation",
            "year": 2024,
            "publisher": "Wiley",
            "city": "Hoboken",
        },
        citation_pages="142-145",
        paragraph_index=p_res["paragraph_index"],
        match_text="practice",
        bibliography_style="APA",
    )
    assert cite_res["citation_tag"] == "Damodaran2024"
    assert "Damodaran" in cite_res["placeholder"]
    assert "p. 142-145" in cite_res["placeholder"]

    bib_res = await wc.add_reference(
        doc_id,
        kind="bibliography",
        title="References",
        bibliography_style="Chicago",
        sources=[
            # Duplicate tag updates cleanly without duplicating XML entry
            {
                "tag": "Damodaran2024",
                "source_type": "Book",
                "authors": ["Damodaran, Aswath"],
                "title": "Investment Valuation (4th ed.)",
                "year": 2024,
                "publisher": "Wiley",
            },
            {
                "tag": "SEC2025",
                "source_type": "report",
                "corporate_author": "U.S. Securities and Exchange Commission",
                "title": "Form 10-K Annual Filing",
                "year": 2025,
                "url": "https://www.sec.gov/edgar",
                "accessed": "2025-11-15",
            },
        ],
    )
    assert bib_res["title"] == "References"
    assert set(bib_res["sources_registered"]) == {"Damodaran2024", "SEC2025"}

    out_path = tmp_path / "bibliography.docx"
    await wc.save_document(doc_id, str(out_path))

    # Verify zip round-trip & OOXML customXml parts
    reopened = Document(str(out_path))
    assert len(reopened.paragraphs) >= 1

    with zipfile.ZipFile(out_path, "r") as zf:
        names = set(zf.namelist())
        item_files = [n for n in names if n.startswith("customXml/item") and not "Props" in n]
        props_files = [n for n in names if n.startswith("customXml/itemProps")]
        assert len(item_files) == 1
        assert len(props_files) == 1

        bib_xml = etree.fromstring(zf.read(item_files[0]))
        assert bib_xml.tag == f"{{{BIB_NS}}}Sources"
        assert bib_xml.get("StyleName") == "Chicago"
        sources_els = bib_xml.findall(f"{{{BIB_NS}}}Source")
        assert len(sources_els) == 2  # Deduplicated by tag!

        props_xml = etree.fromstring(zf.read(props_files[0]))
        schema_ref = props_xml.find(f".//{{{DS_NS}}}schemaRef")
        assert schema_ref is not None
        assert schema_ref.get(f"{{{DS_NS}}}uri") == BIB_NS

        doc_xml = etree.fromstring(zf.read("word/document.xml"))
        instrs = [el.text for el in doc_xml.findall(f".//{{{W_NS}}}instrText") if el.text]
        assert any('CITATION Damodaran2024 \\l 1033 \\p "142-145"' in i for i in instrs)
        assert any("BIBLIOGRAPHY" in i for i in instrs)
        galleries = [el.get(f"{{{W_NS}}}val") for el in doc_xml.findall(f".//{{{W_NS}}}docPartGallery")]
        assert "Bibliographies" in galleries


# ------------------------------------------------------------------
# 4. Two-Pass word_live_update_fields & targets Validation
# ------------------------------------------------------------------


@pytest.mark.asyncio
async def test_word_live_update_fields_two_pass_and_targets(tmp_path):
    bridge = AppleScriptBridge()
    doc_path = tmp_path / "live_fields.docx"
    Document().save(str(doc_path))

    captured = {}

    async def fake_exec(script, args=None, timeout=None):
        captured["script"] = script
        captured["args"] = args
        return "live_fields.docx\x1f1\x1f2\x1f14\x1f3\x1f4"

    with patch.object(bridge, "open_word_file", new=AsyncMock(return_value={"document_name": "live_fields.docx", "already_open": False, "saved": True})), \
         patch.object(bridge, "close_word_document", new=AsyncMock(return_value={"status": "success"})), \
         patch.object(bridge, "execute_applescript", side_effect=fake_exec):
        res = await bridge.update_word_fields(
            file_path=str(doc_path),
            save_after=True,
            close_if_opened=True,
            targets=["fields", "toc", "tof"],
        )

    assert res["status"] == "success"
    assert res["toc_updated"] == 1
    assert res["tof_updated"] == 2
    assert res["fields_updated"] == 14
    assert res["footnote_fields_updated"] == 3
    assert res["cross_ref_repass_updated"] == 4
    assert res["targets"] == ["fields", "toc", "tof"]
    # Verify two-pass ordering in AppleScript: Pass 1 fields before Pass 2 TOC/TOF before Pass 3 REF/PAGEREF
    sc = captured["script"]
    assert sc.index("Pass 1: Body fields") < sc.index("Pass 2: Tables of Contents") < sc.index("Pass 3: Fast cross-reference re-pass")
    assert captured["args"][4:] == ["true", "false", "false", "true", "true"]

    with pytest.raises(ValueError, match="Invalid targets"):
        await bridge.update_word_fields(file_path=str(doc_path), targets=["bogus_target"])


# ------------------------------------------------------------------
# 5. Atomic word_batch_edit, Compact Receipts, Defaults & Outline Mode
# ------------------------------------------------------------------


@pytest.mark.asyncio
async def test_word_batch_edit_atomic_rollback_defaults_and_outline(tmp_path):
    wc = WordController()
    doc_id = (
        await wc.create_document(
            title="Batch Report",
            defaults={
                "body_alignment": "justify",
                "footnote_alignment": "justify",
                "font_name": "Calibri",
                "font_size": 10.5,
                "table_preset": {
                    "alternating_row_color": "#F2F6FA",
                    "repeat_header": True,
                    "cant_split_rows": True,
                },
            },
        )
    )["document_id"]

    batch_res = await wc.batch_edit(
        document_id=doc_id,
        operations=[
            {"op": "add_heading", "text": "1. Overview", "level": 1, "bookmark_name": "h_overview"},
            {"op": "add_paragraph", "text": "Executive narrative paragraph with **bold** highlight."},
            {"op": "add_footnote", "text": "Source: Internal management estimates.", "match_text": "narrative"},
            {
                "op": "add_table",
                "data": [["Line Item", "FY26"], ["EBITDA", "$42.5M"]],
                "caption": "Summary Financials",
                "bookmark_name": "tbl_summary",
            },
            {"op": "configure_layout", "add_page_break": True},
            {"op": "add_heading", "text": "2. Appendix", "level": 1},
        ],
    )
    assert batch_res["status"] == "success"
    assert batch_res["operations_completed"] == 6
    assert "h_overview" in batch_res["bookmarks_created"]
    assert "tbl_summary" in batch_res["bookmarks_created"]

    # Verify footnote_alignment="justify" was emitted in word/footnotes.xml
    out_path = tmp_path / "batch_ok.docx"
    await wc.save_document(doc_id, str(out_path))
    with zipfile.ZipFile(out_path, "r") as zf:
        fn_xml = etree.fromstring(zf.read("word/footnotes.xml"))
    fn_jcs = [
        el.get(f"{{{W_NS}}}val")
        for el in fn_xml.findall(f".//{{{W_NS}}}footnote[@{{{W_NS}}}id='1']//{{{W_NS}}}jc")
    ]
    assert "both" in fn_jcs

    # Verify outline_only=True returns compact skeleton without full body paragraphs
    outline = await wc.read_document(doc_id, outline_only=True)
    assert outline["outline_only"] is True
    assert len(outline["headings"]) == 2
    assert outline["headings"][0]["bookmark_name"] == "h_overview"
    assert len(outline["captions"]) == 1
    assert len(outline["tables"]) == 1
    assert len(outline["empty_page_breaks"]) == 1
    assert "paragraphs" not in outline

    # Test atomic rollback: op #1 succeeds in memory, op #2 fails -> zero partial edits survive
    pre_paras = outline["paragraph_count"]
    fail_res = await wc.batch_edit(
        document_id=doc_id,
        operations=[
            {"op": "add_paragraph", "text": "This paragraph must be rolled back."},
            {"op": "delete_paragraph", "index": 9999},
        ],
    )
    assert fail_res["status"] == "error"
    assert fail_res["rolled_back"] is True
    assert fail_res["failed_index"] == 1
    assert fail_res["failed_op"] == "delete_paragraph"
    after_read = await wc.read_document(doc_id)
    assert after_read["paragraph_count"] == pre_paras
    assert all("must be rolled back" not in p["text"] for p in after_read["paragraphs"])


# ------------------------------------------------------------------
# 6. Hybrid word_audit_layout (Static OOXML + Mocked Live Pagination)
# ------------------------------------------------------------------


@pytest.mark.asyncio
async def test_word_audit_layout_static_and_hybrid(tmp_path):
    wc = WordController()
    doc_id = (await wc.create_document(title="Audit Doc"))["document_id"]
    await wc.add_heading(doc_id, text="Section 1", level=1)
    # Create consecutive empty page breaks to trigger static structural warning
    await wc.configure_layout(doc_id, add_page_break=True)
    await wc.configure_layout(doc_id, add_page_break=True)

    # Add a single-axis combo chart AND verify only 1 valAx is created
    await wc.charts.create_chart(
        document_id=doc_id,
        chart_type="combo",
        title="Revenue vs Target",
        categories=["FY24", "FY25", "FY26"],
        series=[
            {"name": "Revenue", "values": [100, 120, 145], "chart_type": "column", "axis": "primary"},
            {"name": "Target", "values": [105, 118, 140], "chart_type": "line", "axis": "primary"},
        ],
        number_format="$#,##0",
        source_footnote="Source: FP&A",
        caption="Revenue vs Target Combo",
    )

    out_path = tmp_path / "audit_test.docx"
    # Test compound save_document(..., close_after=True)
    save_res = await wc.save_document(doc_id, str(out_path), close_after=True)
    assert save_res["closed"] is True
    assert doc_id not in wc.active_documents

    # Static-only audit
    st_res = await wc.audit_layout(file_path=str(out_path), static_only=True)
    assert st_res["status"] == "success"
    assert st_res["mode"] == "static_only"
    assert st_res["chart_count"] == 1
    assert st_res["chart_axes"][0]["val_axis_count"] == 1
    assert st_res["chart_axes"][0]["has_secondary_axis"] is False
    assert any(w["type"] == "consecutive_page_break" for w in st_res["structural_warnings"])

    # Hybrid audit with mocked live AppleScript pagination
    with patch.object(
        wc.applescript,
        "audit_word_layout_live",
        new=AsyncMock(
            return_value={
                "page_count": 4,
                "blank_pages": [2],
                "table_pages": [{"table_index": 0, "start_page": 3, "end_page": 4, "total_rows": 6, "last_page_rows": 1}],
                "orphan_tables": [{"table_index": 0, "start_page": 3, "end_page": 4, "total_rows": 6, "last_page_rows": 1}],
                "method": "applescript",
            }
        ),
    ):
        hyb = await wc.audit_layout(file_path=str(out_path), static_only=False)
    assert hyb["page_count"] == 4
    assert hyb["blank_pages"] == [2]
    assert len(hyb["orphan_tables"]) == 1
    assert hyb["orphan_tables"][0]["last_page_rows"] == 1


# ------------------------------------------------------------------
# 7. Landscape Full-Bleed Header Accent Shape Auto-Fit
# ------------------------------------------------------------------


@pytest.mark.asyncio
async def test_word_landscape_full_bleed_header_shape_autofit(tmp_path):
    wc = WordController()
    doc_id = (await wc.create_document(title="Landscape Header Test"))["document_id"]
    doc = wc.active_documents[doc_id]["docx_object"]

    # Inject a simulated 8.50" x 0.25" full-bleed top letterhead accent shape into Section 0 header
    sec0 = doc.sections[0]
    sec0.page_width = Inches(8.5)
    sec0.page_height = Inches(11.0)
    hdr_p = sec0.header.paragraphs[0]
    r = hdr_p.add_run()
    drawing = OxmlElement("w:drawing")
    wp_ns = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    inline = etree.SubElement(drawing, f"{{{wp_ns}}}inline")
    # 8.50" = 7772400 EMU; 0.25" = 228600 EMU
    etree.SubElement(inline, f"{{{wp_ns}}}extent", cx="7772400", cy="228600")
    etree.SubElement(inline, f"{{{a_ns}}}ext", cx="7772400", cy="228600")
    r._r.append(drawing)

    # Add a Landscape section break -> cloned header shape should rescale from 8.50" to 11.00" (10058400 EMU)
    await wc.configure_layout(doc_id, add_section_break="new_page", orientation="landscape")

    sec1 = doc.sections[1]
    assert sec1.header.is_linked_to_previous is False
    extents = sec1.header._element.findall(f".//{{{wp_ns}}}extent")
    assert len(extents) == 1
    assert abs(int(extents[0].get("cx")) - 10058400) <= 10000  # 11.00 inches in EMU


# ------------------------------------------------------------------
# 8. Excel Frontier Preserves All Numeric Zeros & Omits Only Blanks
# ------------------------------------------------------------------


@pytest.mark.asyncio
async def test_excel_frontier_preserves_zeros_and_omits_empty_cells(tmp_path):
    ec = ExcelController()
    wb_id = (await ec.create_workbook(title="Audit Full Grid", sheet_name="Model"))["workbook_id"]
    await ec.batch_write_ranges(
        workbook_id=wb_id,
        operations=[
            {
                "sheet_name": "Model",
                "start_cell": "A1",
                "data": [
                    ["Line Item", "Q1", "Q2", "FY26"],
                    ["Revenue", 25, 30, 120],
                    ["Debt Balance", 0, 0.0, 0],
                    ["Spacer Row", None, "", None],
                ],
            }
        ],
    )
    wb_path = tmp_path / "audit_grid.xlsx"
    await ec.save_workbook(wb_id, str(wb_path))

    analyzer = FrontierExcelAnalyzer(ec, AppleScriptBridge())
    res = await analyzer.read_sheets(sheet_names=["Model"], file_path=str(wb_path))
    assert res["status"] == "success"
    sh = res["sheets"][0]
    # All columns in contiguous window preserved, including intermediate Q1/Q2
    assert set(sh["rows"]["1"].keys()) == {"A", "B", "C", "D"}
    # Explicit numeric 0 / 0.0 cells MUST be preserved for financial auditing
    assert sh["rows"]["3"] == {"A": "Debt Balance", "B": 0, "C": 0.0, "D": 0}
    # Empty/blank cells (None / "") omitted
    assert sh["rows"]["4"] == {"A": "Spacer Row"}


# ------------------------------------------------------------------
# 9. Review Regression Locks (Temp Guard, Annotations, OOXML Order, Bookmarks, Citation Spaces)
# ------------------------------------------------------------------


@pytest.mark.asyncio
async def test_review_p1_regression_locks(tmp_path):
    import m365_mac_mcp_server as srv

    # 1. word_batch_edit is marked destructive in ToolAnnotations
    assert "word_batch_edit" in srv._DESTRUCTIVE_TOOLS

    # 2. word_audit_layout never opens unsaved/temporary docs in live Word
    wc = WordController()
    doc_id = (await wc.create_document(title="Unsaved Temp"))["document_id"]
    audit_temp = await wc.audit_layout(document_id=doc_id, static_only=False)
    assert audit_temp["mode"] == "static_only"
    assert "live_audit_skipped" in audit_temp

    # Server wrapper also rejects internal temp file_path when static_only=False
    temp_file = wc.active_documents[doc_id]["working_path"]
    srv_temp = await srv.word_audit_layout(file_path=str(temp_file), static_only=False)
    assert srv_temp["status"] == "error"
    assert "internal temporary file" in srv_temp["error"].lower()

    # 3. Long captions sharing a 36-char prefix get distinct non-colliding _lbl bookmarks
    c1 = await wc.add_reference(
        doc_id, kind="caption", label="Figure", caption_text="Consolidated Quarterly Cash Flow Bridge Part A"
    )
    c2 = await wc.add_reference(
        doc_id, kind="caption", label="Figure", caption_text="Consolidated Quarterly Cash Flow Bridge Part B"
    )
    assert c1["bookmark_name"] != c2["bookmark_name"]
    assert len(c2["bookmark_name"]) <= 36
    await wc.add_paragraph(doc_id, text="See second chart: ")
    xr2 = await wc.add_reference(
        doc_id,
        kind="cross_reference",
        target_bookmark=c2["bookmark_name"],
        ref_format="label_and_number",
    )
    assert xr2["target_bookmark"] == f"{c2['bookmark_name']}_lbl"

    # 4. citation_tag with spaces normalizes cleanly to match b:Sources tag
    await wc.add_paragraph(doc_id, text="Market benchmark citation.")
    cite_sp = await wc.add_reference(
        doc_id,
        kind="citation",
        citation_tag="Smith 2025",
        source={"tag": "Smith 2025", "authors": ["Smith, Alex"], "title": "Benchmarks", "year": 2025},
        match_text="citation",
    )
    assert cite_sp["citation_tag"] == "Smith_2025"
    assert "Smith" in cite_sp["placeholder"]

    # 5. FootnoteText <w:pPr> precedes <w:rPr> (ISO/IEC 29500-1 CT_Style order)
    await wc.configure_layout(doc_id, defaults={"footnote_alignment": "justify"})
    styles_el = wc.active_documents[doc_id]["docx_object"].styles.element
    fn_style = next(
        st for st in styles_el.findall(f"{{{W_NS}}}style") if st.get(f"{{{W_NS}}}styleId") == "FootnoteText"
    )
    tags = [c.tag for c in fn_style]
    if f"{{{W_NS}}}pPr" in tags and f"{{{W_NS}}}rPr" in tags:
        assert tags.index(f"{{{W_NS}}}pPr") < tags.index(f"{{{W_NS}}}rPr")


# ------------------------------------------------------------------
# 10. report_builder 19-Tool Curated MCP Profile
# ------------------------------------------------------------------


def test_report_builder_profile_exact_tool_set():
    repo_root = Path(__file__).resolve().parents[1]
    env = {
        **os.environ,
        "M365_MCP_PROFILE": "report_builder",
        "M365_MCP_MODE": "standard",
        "M365_MCP_ENABLE_APPLESCRIPT": "true",
        "PYTHONPATH": str(repo_root / "src"),
    }
    out = subprocess.check_output(
        [sys.executable, "-c", "import json, m365_mac_mcp_server as s; print(json.dumps(sorted(s._REGISTERED_TOOL_NAMES)))"],
        env=env,
        text=True,
        timeout=30,
    )
    import json

    tools = json.loads(out)
    assert len(tools) == 19
    assert "word_batch_edit" in tools
    assert "word_audit_layout" in tools
    assert "excel_frontier_read_sheets" in tools
    assert "word_live_update_fields" in tools
    assert "add_paragraph" not in tools  # Lean profile excludes redundant per-paragraph writes
