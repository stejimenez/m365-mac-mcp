"""Independent native Word (.docx) chart suite manager (zero PowerPoint dependencies)."""

from __future__ import annotations

import asyncio
import copy
import io
import re
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from lxml import etree

from charts.common import compile_chart_artifact
from charts.design_system import ChartTheme, interpolate_hex, normalize_hex, pick_contrast_text, typography_scale
from charts.excel_source import (
    decode_chart_metadata,
    encode_chart_metadata,
    extract_excel_range_data,
    read_embedded_xlsx,
    transpose_categories_and_series,
)
from charts.ooxml_classic import read_meta_from_xml
from utils.config import DEFAULT_CONFIG
from utils.logger import setup_logger
from utils.validators import assert_safe_write_path, resolve_file_path

logger = setup_logger(__name__)

# OOXML relationship & content types
CT_CLASSIC_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
CT_CHARTEX = "application/vnd.ms-office.chartex+xml"
CT_CHART_COLORS = "application/vnd.ms-office.chartcolorstyle+xml"
CT_CHART_STYLE = "application/vnd.ms-office.chartstyle+xml"
CT_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

RT_CLASSIC_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
RT_CHARTEX = "http://schemas.microsoft.com/office/2014/relationships/chartEx"
RT_CHART_COLORS = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
RT_CHART_STYLE = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
RT_PACKAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
RT_EXTERNAL_LINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX_NS = "http://schemas.microsoft.com/office/drawing/2014/chartex"
CX1_NS = "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

EMU_PER_INCH = 914400
_COMPANION_BM_PREFIX = "_m365c_"


def _upgrade_word_compatibility_mode(doc) -> None:
    """Upgrade python-docx's legacy Word 2010 compatibilityMode (14) to Office 365 (15) so Word renders chartEx."""
    try:
        settings_el = doc.settings.element
    except Exception as exc:
        logger.debug(f"Could not access Word settings.xml to upgrade compatibilityMode: {exc}")
        return
    compat = settings_el.find(qn("w:compat"))
    if compat is None:
        compat = OxmlElement("w:compat")
        # Insert w:compat before later CT_Settings children (w:rsids, m:mathPr, w:themeFontLang, etc.)
        inserted = False
        for tag in (qn("w:rsids"), "{http://schemas.openxmlformats.org/officeDocument/2006/math}mathPr", qn("w:themeFontLang")):
            anchor = settings_el.find(tag)
            if anchor is not None:
                anchor.addprevious(compat)
                inserted = True
                break
        if not inserted:
            settings_el.append(compat)
    for cs in compat.findall(qn("w:compatSetting")):
        if cs.get(qn("w:name")) == "compatibilityMode":
            raw = cs.get(qn("w:val")) or "0"
            if not (raw.isdigit() and int(raw) >= 15):
                cs.set(qn("w:val"), "15")
            return
    cs = OxmlElement("w:compatSetting")
    cs.set(qn("w:name"), "compatibilityMode")
    cs.set(qn("w:uri"), "http://schemas.microsoft.com/office/word")
    cs.set(qn("w:val"), "15")
    compat.append(cs)


def _next_part_index(package, prefix: str, suffix: str) -> int:
    used: set[int] = set()
    pat = re.compile(re.escape(prefix) + r"(\d+)" + re.escape(suffix) + r"$", re.IGNORECASE)
    for part in package.iter_parts():
        m = pat.match(str(part.partname))
        if m:
            used.add(int(m.group(1)))
    idx = 1
    while idx in used:
        idx += 1
    return idx


def _next_docpr_id(doc) -> int:
    max_id = 100
    for el in doc.element.xpath(".//*[local-name()='docPr']"):
        raw = el.get("id")
        if raw and raw.isdigit():
            max_id = max(max_id, int(raw))
    return max_id + 1


def _next_bookmark_id(doc) -> int:
    max_id = 5000
    for bm in doc.element.body.findall(f".//{qn('w:bookmarkStart')}"):
        raw = bm.get(qn("w:id"))
        if raw and raw.isdigit():
            max_id = max(max_id, int(raw))
    return max_id + 1


def _tag_companion_paragraph(doc, p_el: etree._Element, chart_id: str, suffix: str) -> None:
    """Attach a hidden Word bookmark (_m365c_<chart_id>_<suffix>) after w:pPr so OOXML CT_P order stays valid."""
    safe_id = re.sub(r"[^A-Za-z0-9_]", "_", str(chart_id))[:24]
    bm_id = str(_next_bookmark_id(doc))
    bms = OxmlElement("w:bookmarkStart")
    bms.set(qn("w:id"), bm_id)
    bms.set(qn("w:name"), f"{_COMPANION_BM_PREFIX}{safe_id}_{suffix}")
    bme = OxmlElement("w:bookmarkEnd")
    bme.set(qn("w:id"), bm_id)
    p_pr = p_el.find(qn("w:pPr"))
    if p_pr is not None:
        p_pr.addnext(bms)
    else:
        p_el.insert(0, bms)
    p_el.append(bme)


def _remove_companion_paragraphs(doc, chart_id: str) -> None:
    safe_id = re.sub(r"[^A-Za-z0-9_]", "_", str(chart_id))[:24]
    prefix = f"{_COMPANION_BM_PREFIX}{safe_id}_"
    body = doc.element.body
    for p_el in list(body.findall(qn("w:p"))):
        for bm in p_el.findall(qn("w:bookmarkStart")):
            if (bm.get(qn("w:name")) or "").startswith(prefix):
                body.remove(p_el)
                break


def _build_word_drawing_xml(
    *,
    rel_id: str,
    docpr_id: int,
    chart_id: str,
    is_chartex: bool,
    width_in: float,
    height_in: float,
    layout: Optional[Dict[str, Any]] = None,
    descr_json: str = "",
) -> etree._Element:
    """Build inline (<wp:inline>) or floating (<wp:anchor>) Word drawing XML for classic or chartEx charts."""
    lay = dict(layout or {})
    wrap_style = str(lay.get("wrap_style") or "inline").strip().lower().replace("-", "_").replace(" ", "_")
    cx = int(round(max(1.5, float(width_in)) * EMU_PER_INCH))
    cy = int(round(max(1.2, float(height_in)) * EMU_PER_INCH))

    dist_t = int(round(float(lay.get("margin_top", 0.08)) * EMU_PER_INCH))
    dist_b = int(round(float(lay.get("margin_bottom", 0.08)) * EMU_PER_INCH))
    dist_l = int(round(float(lay.get("margin_left", 0.12)) * EMU_PER_INCH))
    dist_r = int(round(float(lay.get("margin_right", 0.12)) * EMU_PER_INCH))

    if is_chartex:
        graphic_xml = (
            f'<a:graphic xmlns:a="{A_NS}">'
            f'<a:graphicData uri="{CX_NS}">'
            f'<cx:chart xmlns:cx="{CX_NS}" xmlns:r="{R_NS}" r:id="{xml_escape(rel_id)}"/>'
            f"</a:graphicData></a:graphic>"
        )
    else:
        graphic_xml = (
            f'<a:graphic xmlns:a="{A_NS}">'
            f'<a:graphicData uri="{C_NS}">'
            f'<c:chart xmlns:c="{C_NS}" xmlns:r="{R_NS}" r:id="{xml_escape(rel_id)}"/>'
            f"</a:graphicData></a:graphic>"
        )

    docpr_xml = f'<wp:docPr id="{docpr_id}" name="" descr=""/>'

    if wrap_style == "inline":
        inner = (
            f'<wp:inline xmlns:wp="{WP_NS}" distT="0" distB="0" distL="0" distR="0">'
            f'<wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f"{docpr_xml}"
            f"<wp:cNvGraphicFramePr/>"
            f"{graphic_xml}"
            f"</wp:inline>"
        )
    else:
        behind = "1" if wrap_style == "behind_text" else "0"
        locked = "1" if lay.get("lock_anchor") else "0"
        h_align = str(lay.get("horizontal_align") or "center").strip().lower()
        if h_align not in ("left", "center", "right"):
            h_align = "center"
        v_offset = int(round(float(lay.get("vertical_offset", 0.0)) * EMU_PER_INCH))
        if wrap_style == "square":
            wrap_xml = '<wp:wrapSquare wrapText="bothSides"/>'
        elif wrap_style == "tight":
            wrap_xml = (
                '<wp:wrapTight wrapText="bothSides">'
                '<wp:wrapPolygon edited="0"><wp:start x="0" y="0"/>'
                '<wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/>'
                '<wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon>'
                "</wp:wrapTight>"
            )
        elif wrap_style == "top_and_bottom":
            wrap_xml = "<wp:wrapTopAndBottom/>"
        else:
            wrap_xml = "<wp:wrapNone/>"

        inner = (
            f'<wp:anchor xmlns:wp="{WP_NS}" distT="{dist_t}" distB="{dist_b}" distL="{dist_l}" distR="{dist_r}" '
            f'simplePos="0" relativeHeight="251658240" behindDoc="{behind}" locked="{locked}" layoutInCell="1" allowOverlap="1">'
            f'<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="margin"><wp:align>{h_align}</wp:align></wp:positionH>'
            f'<wp:positionV relativeFrom="paragraph"><wp:posOffset>{v_offset}</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f"{wrap_xml}"
            f"{docpr_xml}"
            f"<wp:cNvGraphicFramePr/>"
            f"{graphic_xml}"
            f"</wp:anchor>"
        )

    drawing = parse_xml(f'<w:drawing xmlns:w="{W_NS}">{inner}</w:drawing>')
    docpr = drawing.find(f".//{{{WP_NS}}}docPr")
    if docpr is not None:
        docpr.set("name", str(chart_id))
        docpr.set("descr", str(descr_json or chart_id))

    if not is_chartex:
        return drawing

    alt = parse_xml(
        f'<mc:AlternateContent xmlns:mc="{MC_NS}" xmlns:w="{W_NS}">'
        f'<mc:Choice xmlns:cx1="{CX1_NS}" Requires="cx1"/>'
        f"<mc:Fallback/>"
        f"</mc:AlternateContent>"
    )
    alt.find(f"{{{MC_NS}}}Choice").append(drawing)
    return alt


_TCPR_ORDER = {
    qn("w:cnfStyle"): 0,
    qn("w:tcW"): 1,
    qn("w:gridSpan"): 2,
    qn("w:hMerge"): 3,
    qn("w:vMerge"): 4,
    qn("w:tcBorders"): 5,
    qn("w:shd"): 6,
    qn("w:noWrap"): 7,
    qn("w:tcMar"): 8,
    qn("w:textDirection"): 9,
    qn("w:tcFitText"): 10,
    qn("w:vAlign"): 11,
    qn("w:hideMark"): 12,
}


def _insert_tcpr_child(tc_pr: etree._Element, child: etree._Element) -> None:
    """Insert a child into w:tcPr preserving strict ECMA-376 CT_TcPr sequence order."""
    rank = _TCPR_ORDER.get(child.tag, 99)
    for idx, existing in enumerate(list(tc_pr)):
        if _TCPR_ORDER.get(existing.tag, 99) > rank:
            tc_pr.insert(idx, child)
            return
    tc_pr.append(child)


def _set_cell_shading(cell, hex_color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for ex in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(ex)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), normalize_hex(hex_color))
    _insert_tcpr_child(tc_pr, shd)


_SIDE_ORDER = ("top", "left", "bottom", "right")


def _set_cell_border(cell, **sides: Tuple[str, int, str]) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for ex in tc_pr.findall(qn("w:tcBorders")):
        tc_pr.remove(ex)
    borders = OxmlElement("w:tcBorders")
    for side in _SIDE_ORDER:
        if side not in sides:
            continue
        val, sz, color = sides[side]
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        if val != "none":
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), normalize_hex(color))
        borders.append(el)
    _insert_tcpr_child(tc_pr, borders)


def _set_cell_padding(cell, top_dxa: int = 120, bottom_dxa: int = 120, left_dxa: int = 160, right_dxa: int = 160) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for ex in tc_pr.findall(qn("w:tcMar")):
        tc_pr.remove(ex)
    mar = OxmlElement("w:tcMar")
    for side, dxa in (("top", top_dxa), ("left", left_dxa), ("bottom", bottom_dxa), ("right", right_dxa)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(dxa))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    _insert_tcpr_child(tc_pr, mar)


def _rgb(hex_c: str) -> RGBColor:
    h = normalize_hex(hex_c)
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _tag_tbl_metadata(table, chart_id: str, meta_dict: Dict[str, Any]) -> None:
    tbl_pr = table._tbl.tblPr
    for tag in ("w:tblCaption", "w:tblDescription"):
        for ex in tbl_pr.findall(qn(tag)):
            tbl_pr.remove(ex)
    cap = OxmlElement("w:tblCaption")
    cap.set(qn("w:val"), f"m365_chart:{chart_id}")
    desc = OxmlElement("w:tblDescription")
    desc.set(qn("w:val"), encode_chart_metadata(meta_dict))
    tbl_pr.append(cap)
    tbl_pr.append(desc)


def _insert_element_at_target(doc, elem: etree._Element, placement: Optional[Dict[str, Any]] = None) -> None:
    """Insert a paragraph or table XML element at bookmark, paragraph_index, or document end."""
    pl = dict(placement or {})
    body = doc.element.body
    sect_pr = body.find(qn("w:sectPr"))

    if pl.get("bookmark"):
        bm_name = str(pl["bookmark"]).strip()
        for bm in body.findall(f".//{qn('w:bookmarkStart')}"):
            if bm.get(qn("w:name")) != bm_name:
                continue
            parent_p = bm.getparent()
            while parent_p is not None and parent_p.getparent() is not body:
                parent_p = parent_p.getparent()
            if parent_p is not None and parent_p.getparent() is body:
                parent_p.addnext(elem)
                return
        raise ValueError(f"Bookmark '{bm_name}' not found in Word document.")

    if pl.get("paragraph_index") is not None:
        p_idx = int(pl["paragraph_index"])
        paras = doc.paragraphs
        if p_idx < 0 or p_idx >= len(paras):
            raise ValueError(f"paragraph_index {p_idx} out of range (0..{max(0, len(paras) - 1)}).")
        target_p = paras[p_idx]._p
        position = str(pl.get("position") or "after").strip().lower()
        if position == "before":
            target_p.addprevious(elem)
        else:
            target_p.addnext(elem)
        return

    if sect_pr is not None:
        sect_pr.addprevious(elem)
    else:
        body.append(elem)


def _append_native_word_kpi_or_heatmap(
    doc,
    compiled: Dict[str, Any],
    placement: Optional[Dict[str, Any]],
) -> List[etree._Element]:
    """Build native editable Word executive KPI card / bullet gauge / heatmap table; return inserted body elements."""
    ctype = compiled["chart_type"]
    theme: ChartTheme = compiled["theme"]
    meta: Dict[str, Any] = compiled["metadata"]
    opt = dict(meta.get("options") or {})
    typo = typography_scale("word")
    title = meta.get("title")
    subtitle = meta.get("subtitle")
    source = meta.get("source_footnote")

    if ctype == "heatmap":
        cats = compiled["categories"]
        ser = compiled["series"]
        n_rows = len(ser) + 1
        n_cols = len(cats) + 1
        tbl = doc.add_table(rows=n_rows, cols=n_cols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        vals = [float(v) for s in ser for v in (s.get("values") or []) if v is not None]
        vmin, vmax = (min(vals), max(vals)) if vals else (0.0, 1.0)
        span = (vmax - vmin) or 1.0

        hdr_cells = tbl.rows[0].cells
        hdr_cells[0].text = str(title or "")
        _set_cell_shading(hdr_cells[0], theme.total)
        _set_cell_padding(hdr_cells[0], 90, 90, 110, 110)
        if hdr_cells[0].paragraphs[0].runs:
            r0 = hdr_cells[0].paragraphs[0].runs[0]
            r0.font.bold = True
            r0.font.size = Pt(typo["axis"])
            r0.font.color.rgb = _rgb("FFFFFF")
            r0.font.name = theme.font_family
        for c_i, cat_lbl in enumerate(cats):
            cell = hdr_cells[c_i + 1]
            cell.text = str(cat_lbl)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            _set_cell_shading(cell, theme.total)
            _set_cell_padding(cell, 90, 90, 90, 90)
            for run in cell.paragraphs[0].runs:
                run.font.bold = True
                run.font.size = Pt(typo["axis"])
                run.font.color.rgb = _rgb("FFFFFF")
                run.font.name = theme.font_family

        for r_i, s in enumerate(ser):
            row_cells = tbl.rows[r_i + 1].cells
            row_cells[0].text = str(s.get("name") or f"Row {r_i + 1}")
            _set_cell_shading(row_cells[0], theme.card_bg)
            _set_cell_padding(row_cells[0], 80, 80, 110, 110)
            for run in row_cells[0].paragraphs[0].runs:
                run.font.bold = True
                run.font.size = Pt(typo["axis"])
                run.font.color.rgb = _rgb(theme.ink)
                run.font.name = theme.font_family
            s_vals = s.get("values") or []
            for c_i in range(len(cats)):
                v = s_vals[c_i] if c_i < len(s_vals) else None
                cell = row_cells[c_i + 1]
                _set_cell_padding(cell, 80, 80, 80, 80)
                _set_cell_border(cell, top=("single", 4, "FFFFFF"), bottom=("single", 4, "FFFFFF"), left=("single", 4, "FFFFFF"), right=("single", 4, "FFFFFF"))
                if v is not None:
                    t_norm = (float(v) - vmin) / span
                    bg = interpolate_hex("EDF2F7", theme.series[0], t_norm)
                    _set_cell_shading(cell, bg)
                    cell.text = f"{float(v):,.1f}" if abs(float(v)) < 1000 else f"{float(v):,.0f}"
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    for run in cell.paragraphs[0].runs:
                        run.font.size = Pt(typo["label"])
                        run.font.bold = t_norm > 0.65
                        run.font.color.rgb = _rgb(pick_contrast_text(bg))
                        run.font.name = theme.font_family
                else:
                    _set_cell_shading(cell, "F8FAFC")
    else:
        cards = opt.get("cards") or [
            {
                "label": title or (compiled["series"][0].get("name") if compiled["series"] else "Metric"),
                "value": opt.get("value_text") or (
                    f"{compiled['series'][0]['values'][-1]:,.2f}"
                    if compiled["series"] and compiled["series"][0].get("values")
                    else "N/A"
                ),
                "delta": opt.get("delta_text") or "",
                "delta_positive": opt.get("delta_positive", True),
                "target": opt.get("target_text") or subtitle or "",
                "actual_ratio": opt.get("actual_ratio"),
            }
        ]
        tbl = doc.add_table(rows=1, cols=len(cards))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, card in enumerate(cards):
            cell = tbl.rows[0].cells[i]
            _set_cell_shading(cell, theme.card_bg)
            _set_cell_padding(cell, 140, 140, 180, 180)
            accent = theme.series[i % len(theme.series)]
            _set_cell_border(
                cell,
                top=("single", 18, accent),
                bottom=("single", 6, theme.card_border),
                left=("single", 6, theme.card_border),
                right=("single", 6, theme.card_border),
            )
            p0 = cell.paragraphs[0]
            p0.paragraph_format.space_after = Pt(3)
            r_lbl = p0.add_run(str(card.get("label") or "").upper())
            r_lbl.font.size = Pt(8.0)
            r_lbl.font.bold = True
            r_lbl.font.color.rgb = _rgb(theme.muted_ink)
            r_lbl.font.name = theme.font_family

            p1 = cell.add_paragraph()
            p1.paragraph_format.space_after = Pt(2)
            r_val = p1.add_run(str(card.get("value") or ""))
            r_val.font.size = Pt(20.0)
            r_val.font.bold = True
            r_val.font.color.rgb = _rgb(theme.ink)
            r_val.font.name = theme.font_family

            delta_txt = str(card.get("delta") or "")
            if delta_txt:
                r_sp = p1.add_run("   " + delta_txt)
                r_sp.font.size = Pt(9.5)
                r_sp.font.bold = True
                is_pos = card.get("delta_positive", not delta_txt.strip().startswith("-"))
                r_sp.font.color.rgb = _rgb(theme.positive if is_pos else theme.negative)
                r_sp.font.name = theme.font_family

            if ctype == "bullet_gauge" and card.get("actual_ratio") is not None:
                ratio = max(0.0, min(1.0, float(card["actual_ratio"])))
                filled = int(round(ratio * 16))
                p_bar = cell.add_paragraph()
                p_bar.paragraph_format.space_after = Pt(2)
                rb1 = p_bar.add_run("█" * filled)
                rb1.font.size = Pt(8.5)
                rb1.font.color.rgb = _rgb(accent)
                rb2 = p_bar.add_run("░" * (16 - filled))
                rb2.font.size = Pt(8.5)
                rb2.font.color.rgb = _rgb(theme.card_border)
            elif ctype == "sparkline_card" and compiled["series"]:
                vals = [float(v) for v in (compiled["series"][min(i, len(compiled["series"]) - 1)].get("values") or []) if v is not None]
                if vals:
                    bars = "▁▂▃▄▅▆▇█"
                    lo, hi = min(vals), max(vals)
                    sp = (hi - lo) or 1.0
                    spark = "".join(bars[min(7, int((v - lo) / sp * 7))] for v in vals)
                    p_sp = cell.add_paragraph()
                    p_sp.paragraph_format.space_after = Pt(2)
                    rs = p_sp.add_run(spark)
                    rs.font.size = Pt(11.0)
                    rs.font.color.rgb = _rgb(accent)

            tgt = str(card.get("target") or "")
            if tgt:
                p2 = cell.add_paragraph()
                p2.paragraph_format.space_after = Pt(0)
                rt = p2.add_run(tgt)
                rt.font.size = Pt(8.0)
                rt.font.color.rgb = _rgb(theme.muted_ink)
                rt.font.name = theme.font_family

    _tag_tbl_metadata(tbl, compiled["chart_id"], meta)
    tbl_el = tbl._tbl
    if placement and (placement.get("bookmark") or placement.get("paragraph_index") is not None):
        tbl_el.getparent().remove(tbl_el)
        _insert_element_at_target(doc, tbl_el, placement)

    inserted = [tbl_el]
    if source:
        p_src = doc.add_paragraph()
        p_src.paragraph_format.space_before = Pt(2)
        p_src.paragraph_format.space_after = Pt(6)
        r_s = p_src.add_run(str(source))
        r_s.font.size = Pt(typo["footnote"])
        r_s.font.italic = True
        r_s.font.color.rgb = _rgb(theme.muted_ink)
        r_s.font.name = theme.font_family
        src_el = p_src._p
        _tag_companion_paragraph(doc, src_el, compiled["chart_id"], "src")
        src_el.getparent().remove(src_el)
        tbl_el.addnext(src_el)
        inserted.append(src_el)
    return inserted


def _extract_chart_part_data(item: Dict[str, Any]) -> Tuple[List[Any], List[Dict[str, Any]]]:
    """Return (categories, series) from metadata, falling back to embedded .xlsx for pre-existing Office charts."""
    meta = item.get("metadata") or {}
    cats = list(meta.get("categories") or [])
    ser = list(meta.get("series") or [])
    if not ser and item.get("chart_part") is not None:
        for rel in item["chart_part"].rels.values():
            if not rel.is_external and str(rel.target_part.partname).endswith(".xlsx"):
                parsed = read_embedded_xlsx(rel.target_part.blob)
                cats, ser = parsed["categories"], parsed["series"]
                break
    return cats, ser


class WordChartManager:
    """Self-contained Word chart engine attached to WordController."""

    def __init__(self, word_controller: Any):
        self.wc = word_controller

    def _find_chart_entry(self, doc, chart_id: Optional[str]) -> Optional[Dict[str, Any]]:
        items = self._scan_charts(doc)
        if not chart_id:
            if len(items) == 1:
                return items[0]
            if not items:
                raise ValueError("No charts found in the active Word document.")
            raise ValueError(
                f"Multiple charts ({len(items)}) exist in this Word document; pass chart_id explicitly (call word_chart_list)."
            )
        for item in items:
            if item["chart_id"] == chart_id:
                return item
        return None

    def _scan_charts(self, doc) -> List[Dict[str, Any]]:
        """Inspect all embedded charts (classic, chartEx, native KPI/heatmap, static fallback) in a Word doc."""
        found: List[Dict[str, Any]] = []
        body = doc.element.body
        doc_part = doc.part

        for p_idx, p_el in enumerate(body.findall(qn("w:p"))):
            for docpr in p_el.xpath(".//*[local-name()='docPr']"):
                name = docpr.get("name") or ""
                descr = docpr.get("descr") or ""
                drawing_container = docpr.getparent()
                while drawing_container is not None and drawing_container.tag != qn("w:drawing"):
                    drawing_container = drawing_container.getparent()
                if drawing_container is None:
                    continue
                # Promote to enclosing mc:AlternateContent when chartEx is wrapped inside mc:Choice
                parent = drawing_container.getparent()
                if parent is not None and parent.tag == f"{{{MC_NS}}}Choice":
                    grandparent = parent.getparent()
                    if grandparent is not None and grandparent.tag == f"{{{MC_NS}}}AlternateContent":
                        drawing_container = grandparent

                c_ref = drawing_container.find(f".//{{{C_NS}}}chart")
                cx_ref = drawing_container.find(f".//{{{CX_NS}}}chart")
                if c_ref is not None or cx_ref is not None:
                    ref_el = cx_ref if cx_ref is not None else c_ref
                    rid = ref_el.get(f"{{{R_NS}}}id")
                    rel = doc_part.rels.get(rid)
                    if rel is None:
                        continue
                    part = rel.target_part
                    meta = read_meta_from_xml(part.blob)
                    if not meta and descr and descr.startswith("{"):
                        meta = decode_chart_metadata(descr)
                    cid = meta.get("chart_id") or name or f"word_chart_{len(found) + 1}"
                    found.append(
                        {
                            "chart_id": cid,
                            "chart_type": meta.get("chart_type") or ("waterfall" if cx_ref is not None else "column_clustered"),
                            "tier": meta.get("tier") or ("native_chartex_office" if cx_ref is not None else "native_classic_ooxml"),
                            "paragraph_index": p_idx,
                            "paragraph_el": p_el,
                            "container_el": drawing_container,
                            "rel_id": rid,
                            "chart_part": part,
                            "metadata": meta,
                            "data_mode": meta.get("data_mode", "embedded"),
                            "link": meta.get("link"),
                            "title": meta.get("title"),
                            "theme": meta.get("theme"),
                        }
                    )
                elif descr.startswith("{") and '"static_fallback_only"' in descr:
                    meta = decode_chart_metadata(descr)
                    found.append(
                        {
                            "chart_id": meta.get("chart_id") or name,
                            "chart_type": meta.get("chart_type") or "static_fallback",
                            "tier": "static_fallback_only",
                            "paragraph_index": p_idx,
                            "paragraph_el": p_el,
                            "container_el": drawing_container,
                            "rel_id": None,
                            "chart_part": None,
                            "metadata": meta,
                            "data_mode": meta.get("data_mode", "embedded"),
                            "link": meta.get("link"),
                            "title": meta.get("title"),
                            "theme": meta.get("theme"),
                        }
                    )

        for tbl_idx, tbl_el in enumerate(body.findall(qn("w:tbl"))):
            tbl_pr = tbl_el.find(qn("w:tblPr"))
            if tbl_pr is None:
                continue
            cap = tbl_pr.find(qn("w:tblCaption"))
            if cap is None:
                continue
            cap_val = cap.get(qn("w:val")) or ""
            if not cap_val.startswith("m365_chart:"):
                continue
            desc = tbl_pr.find(qn("w:tblDescription"))
            meta = decode_chart_metadata(desc.get(qn("w:val")) if desc is not None else "")
            found.append(
                {
                    "chart_id": meta.get("chart_id") or cap_val.split(":", 1)[1],
                    "chart_type": meta.get("chart_type") or "kpi_card",
                    "tier": "native_office_shape_table",
                    "table_index": tbl_idx,
                    "table_el": tbl_el,
                    "metadata": meta,
                    "data_mode": meta.get("data_mode", "embedded"),
                    "link": meta.get("link"),
                    "title": meta.get("title"),
                    "theme": meta.get("theme"),
                }
            )
        return found

    def _attach_ooxml_chart_parts(self, doc, compiled: Dict[str, Any]) -> Tuple[str, bool]:
        pkg = doc.part.package
        is_cx = compiled["tier"] == "native_chartex_office"
        if is_cx:
            _upgrade_word_compatibility_mode(doc)

        xl_idx = _next_part_index(pkg, "/word/embeddings/Microsoft_Excel_Worksheet", ".xlsx")
        xl_part = Part(
            partname=PackURI(f"/word/embeddings/Microsoft_Excel_Worksheet{xl_idx}.xlsx"),
            content_type=CT_XLSX,
            blob=compiled["xlsx_bytes"],
            package=pkg,
        )

        if is_cx:
            c_idx = _next_part_index(pkg, "/word/charts/chartEx", ".xml")
            chart_part = Part(
                partname=PackURI(f"/word/charts/chartEx{c_idx}.xml"),
                content_type=CT_CHARTEX,
                blob=compiled["chart_xml"],
                package=pkg,
            )
            chart_part.relate_to(xl_part, RT_PACKAGE)
            if compiled.get("style_xml"):
                s_idx = _next_part_index(pkg, "/word/charts/style", ".xml")
                st_part = Part(
                    partname=PackURI(f"/word/charts/style{s_idx}.xml"),
                    content_type=CT_CHART_STYLE,
                    blob=compiled["style_xml"],
                    package=pkg,
                )
                chart_part.relate_to(st_part, RT_CHART_STYLE)
            if compiled.get("colors_xml"):
                co_idx = _next_part_index(pkg, "/word/charts/colors", ".xml")
                co_part = Part(
                    partname=PackURI(f"/word/charts/colors{co_idx}.xml"),
                    content_type=CT_CHART_COLORS,
                    blob=compiled["colors_xml"],
                    package=pkg,
                )
                chart_part.relate_to(co_part, RT_CHART_COLORS)
            rel_type = RT_CHARTEX
        else:
            c_idx = _next_part_index(pkg, "/word/charts/chart", ".xml")
            chart_part = Part(
                partname=PackURI(f"/word/charts/chart{c_idx}.xml"),
                content_type=CT_CLASSIC_CHART,
                blob=compiled["chart_xml"],
                package=pkg,
            )
            chart_part.relate_to(xl_part, RT_PACKAGE)
            rel_type = RT_CLASSIC_CHART

        link = compiled.get("link") or {}
        if link.get("native_office_link") and link.get("workbook_path"):
            chart_part.relate_to(Path(link["workbook_path"]).as_uri(), RT_EXTERNAL_LINK, is_external=True)

        rid = doc.part.relate_to(chart_part, rel_type)
        return rid, is_cx

    def _insert_compiled_into_doc(
        self,
        doc,
        compiled: Dict[str, Any],
        *,
        width_in: float,
        height_in: float,
        layout: Optional[Dict[str, Any]] = None,
        placement: Optional[Dict[str, Any]] = None,
        caption: Optional[str] = None,
        caption_label: str = "Figure",
    ) -> List[etree._Element]:
        meta = compiled["metadata"]
        meta["width_in"] = width_in
        meta["height_in"] = height_in
        meta["layout"] = dict(layout or {})
        meta["caption"] = caption
        meta["caption_label"] = caption_label
        _upgrade_word_compatibility_mode(doc)

        if compiled["tier"] == "native_office_shape_table":
            return _append_native_word_kpi_or_heatmap(doc, compiled, placement)

        if compiled["tier"] == "static_fallback_only":
            tmp_p = doc.add_paragraph()
            tmp_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if (layout or {}).get("keep_together", True):
                tmp_p.paragraph_format.keep_with_next = True
            run = tmp_p.add_run()
            run.add_picture(io.BytesIO(compiled["png_bytes"]), width=Inches(width_in))
            for docpr in tmp_p._p.xpath(".//*[local-name()='docPr']"):
                docpr.set("name", compiled["chart_id"])
                docpr.set("descr", encode_chart_metadata(meta))
            if placement and (placement.get("bookmark") or placement.get("paragraph_index") is not None):
                el = tmp_p._p
                el.getparent().remove(el)
                _insert_element_at_target(doc, el, placement)
            target_after = tmp_p._p
        else:
            p_el = OxmlElement("w:p")
            p_pr = OxmlElement("w:pPr")
            if (layout or {}).get("keep_together", True):
                p_pr.append(OxmlElement("w:keepNext"))
                p_pr.append(OxmlElement("w:keepLines"))
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), "center")
            p_pr.append(jc)
            p_el.append(p_pr)

            rid, is_cx = self._attach_ooxml_chart_parts(doc, compiled)
            r_el = OxmlElement("w:r")
            drawing = _build_word_drawing_xml(
                rel_id=rid,
                docpr_id=_next_docpr_id(doc),
                chart_id=compiled["chart_id"],
                is_chartex=is_cx,
                width_in=width_in,
                height_in=height_in,
                layout=layout,
                descr_json=encode_chart_metadata(meta) if is_cx else compiled["chart_id"],
            )
            r_el.append(drawing)
            p_el.append(r_el)
            _insert_element_at_target(doc, p_el, placement)
            target_after = p_el

        inserted = [target_after]
        theme: ChartTheme = compiled["theme"]
        typo = typography_scale("word")
        if caption:
            cap_p = self.wc._append_caption_paragraph(doc, label=caption_label, text=caption, keep_with_next=bool(meta.get("source_footnote")))
            compiled["caption_bookmark"] = getattr(cap_p, "_m365_bookmark_name", None)
            cap_el = cap_p._p
            _tag_companion_paragraph(doc, cap_el, compiled["chart_id"], "cap")
            if cap_el.getparent() is not None:
                cap_el.getparent().remove(cap_el)
            target_after.addnext(cap_el)
            target_after = cap_el
            inserted.append(cap_el)

        source_txt = meta.get("source_footnote")
        if source_txt and compiled["tier"] != "static_fallback_only":
            src_p = doc.add_paragraph()
            src_p.paragraph_format.space_before = Pt(2)
            src_p.paragraph_format.space_after = Pt(8)
            r_s = src_p.add_run(str(source_txt))
            r_s.font.size = Pt(typo["footnote"])
            r_s.font.italic = True
            r_s.font.color.rgb = _rgb(theme.muted_ink)
            r_s.font.name = theme.font_family
            src_el = src_p._p
            _tag_companion_paragraph(doc, src_el, compiled["chart_id"], "src")
            if src_el.getparent() is not None:
                src_el.getparent().remove(src_el)
            target_after.addnext(src_el)
            inserted.append(src_el)
        return inserted

    async def _recompile_from_meta(
        self,
        item: Dict[str, Any],
        *,
        data_mode: str = "embedded",
        categories: Optional[Sequence[Any]] = None,
        series: Optional[Sequence[Dict[str, Any]]] = None,
        excel_link: Optional[Dict[str, Any]] = None,
        chart_type: Optional[str] = None,
        title: Optional[str] = None,
        subtitle: Optional[str] = None,
        source_footnote: Optional[str] = None,
        number_format: Optional[str] = None,
        secondary_number_format: Optional[str] = None,
        theme_name: Optional[str] = None,
        colors: Optional[Sequence[str]] = None,
        font_family: Optional[str] = None,
        elements: Optional[Dict[str, Any]] = None,
        axes: Optional[Dict[str, Any]] = None,
        style: Optional[Dict[str, Any]] = None,
        filters: Optional[Dict[str, Any]] = None,
        options: Optional[Dict[str, Any]] = None,
        width_in: Optional[float] = None,
        height_in: Optional[float] = None,
        layout_override: Optional[Dict[str, Any]] = None,
        strict_design: bool = False,
        preserve_data_mode: Optional[str] = None,
        preserve_link: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        meta = copy.deepcopy(item["metadata"])
        fb_cats, fb_ser = _extract_chart_part_data(item)
        w_in = float(width_in if width_in is not None else meta.get("width_in", 6.3))
        h_in = float(height_in if height_in is not None else meta.get("height_in", 3.8))
        compiled = await compile_chart_artifact(
            host="word",
            chart_type=chart_type or meta.get("chart_type") or item["chart_type"],
            data_mode=data_mode,
            categories=categories if categories is not None else fb_cats,
            series=series if series is not None else fb_ser,
            excel_link=excel_link,
            title=title if title is not None else meta.get("title"),
            subtitle=subtitle if subtitle is not None else meta.get("subtitle"),
            source_footnote=source_footnote if source_footnote is not None else meta.get("source_footnote"),
            number_format=number_format if number_format is not None else meta.get("number_format"),
            secondary_number_format=secondary_number_format if secondary_number_format is not None else meta.get("secondary_number_format"),
            theme_name=theme_name or meta.get("theme"),
            colors=colors,
            font_family=font_family or meta.get("font_family"),
            elements=elements if elements is not None else meta.get("elements"),
            axes=axes if axes is not None else meta.get("axes"),
            style=style if style is not None else meta.get("style"),
            filters=filters if filters is not None else meta.get("filters"),
            options=options if options is not None else meta.get("options"),
            strict_design=strict_design,
            width_in=w_in,
            height_in=h_in,
            chart_id=item["chart_id"],
            preserve_data_mode=preserve_data_mode,
            preserve_link=preserve_link,
            extra_meta={
                "width_in": w_in,
                "height_in": h_in,
                "layout": layout_override if layout_override is not None else (meta.get("layout") or {}),
                "caption": meta.get("caption"),
                "caption_label": meta.get("caption_label", "Figure"),
            },
            applescript=self.wc.applescript,
            language=meta.get("language"),
        )
        return compiled

    def _replace_existing_chart(self, doc, entry: Dict[str, Any], old_item: Dict[str, Any], compiled: Dict[str, Any]) -> None:
        meta = compiled["metadata"]
        width_in = float(meta.get("width_in", 6.3))
        height_in = float(meta.get("height_in", 3.8))
        layout = meta.get("layout") or {}

        deleted_parts: set[str] = entry.setdefault("deleted_ooxml_parts", set())
        old_part = old_item.get("chart_part")
        if old_part is not None:
            deleted_parts.add(str(old_part.partname).lstrip("/"))
            for rel in list(old_part.rels.values()):
                if not rel.is_external:
                    deleted_parts.add(str(rel.target_part.partname).lstrip("/"))
        old_rid = old_item.get("rel_id")
        if old_rid and old_rid in doc.part.rels:
            doc.part.rels.pop(old_rid, None)

        old_tier = old_item.get("tier")
        if old_tier == "static_fallback_only" and old_item.get("container_el") is not None:
            for blip in old_item["container_el"].xpath(".//*[local-name()='blip']"):
                blip_rid = blip.get(f"{{{R_NS}}}embed")
                if blip_rid and blip_rid in doc.part.rels:
                    rel = doc.part.rels.pop(blip_rid, None)
                    if rel is not None and not rel.is_external:
                        deleted_parts.add(str(rel.target_part.partname).lstrip("/"))

        footnote_changed = (old_item.get("metadata") or {}).get("source_footnote") != meta.get("source_footnote")
        if (
            old_item.get("table_el") is not None
            or old_tier == "static_fallback_only"
            or footnote_changed
            or compiled["tier"] not in ("native_classic_ooxml", "native_chartex_office")
        ):
            anchor_el = old_item.get("table_el") if old_item.get("table_el") is not None else old_item["paragraph_el"]
            parent = anchor_el.getparent()
            idx = list(parent).index(anchor_el)
            _remove_companion_paragraphs(doc, old_item["chart_id"])
            parent.remove(anchor_el)
            inserted = self._insert_compiled_into_doc(
                doc,
                compiled,
                width_in=width_in,
                height_in=height_in,
                layout=layout,
                caption=meta.get("caption"),
                caption_label=meta.get("caption_label", "Figure"),
            )
            for offset, el in enumerate(inserted):
                if el.getparent() is not None:
                    el.getparent().remove(el)
                parent.insert(idx + offset, el)
            return

        rid, is_cx = self._attach_ooxml_chart_parts(doc, compiled)
        new_drawing = _build_word_drawing_xml(
            rel_id=rid,
            docpr_id=_next_docpr_id(doc),
            chart_id=compiled["chart_id"],
            is_chartex=is_cx,
            width_in=width_in,
            height_in=height_in,
            layout=layout,
            descr_json=encode_chart_metadata(meta) if is_cx else compiled["chart_id"],
        )
        old_c = old_item["container_el"]
        old_c.getparent().replace(old_c, new_drawing)

    async def create_chart(
        self,
        document_id: Optional[str] = None,
        chart_type: str = "column_clustered",
        data_mode: str = "embedded",
        categories: Optional[Sequence[Any]] = None,
        series: Optional[Sequence[Dict[str, Any]]] = None,
        excel_link: Optional[Dict[str, Any]] = None,
        title: Optional[str] = None,
        subtitle: Optional[str] = None,
        source_footnote: Optional[str] = None,
        number_format: Optional[str] = None,
        secondary_number_format: Optional[str] = None,
        theme: Optional[str] = None,
        colors: Optional[Sequence[str]] = None,
        font_family: Optional[str] = None,
        elements: Optional[Dict[str, Any]] = None,
        axes: Optional[Dict[str, Any]] = None,
        style: Optional[Dict[str, Any]] = None,
        filters: Optional[Dict[str, Any]] = None,
        layout: Optional[Dict[str, Any]] = None,
        placement: Optional[Dict[str, Any]] = None,
        width: float = 6.3,
        height: float = 3.8,
        caption: Optional[str] = None,
        caption_label: str = "Figure",
        options: Optional[Dict[str, Any]] = None,
        strict_design: bool = False,
    ) -> Dict[str, Any]:
        doc_id = self.wc._resolve_document_id(document_id)
        entry = self.wc._get_entry(doc_id)
        doc = entry["docx_object"]

        compiled = await compile_chart_artifact(
            host="word",
            chart_type=chart_type,
            data_mode=data_mode,
            categories=categories,
            series=series,
            excel_link=excel_link,
            title=title,
            subtitle=subtitle,
            source_footnote=source_footnote,
            number_format=number_format,
            secondary_number_format=secondary_number_format,
            theme_name=theme,
            colors=colors,
            font_family=font_family,
            elements=elements,
            axes=axes,
            style=style,
            filters=filters,
            options=options,
            strict_design=strict_design,
            width_in=width,
            height_in=height,
            extra_meta={
                "width_in": width,
                "height_in": height,
                "layout": dict(layout or {}),
                "caption": caption,
                "caption_label": caption_label,
            },
            applescript=self.wc.applescript,
            language=entry["metadata"].get("language") or (doc.core_properties.language or None),
        )

        async with self.wc._get_handle_lock(doc_id):
            self._insert_compiled_into_doc(
                doc,
                compiled,
                width_in=width,
                height_in=height,
                layout=layout,
                placement=placement,
                caption=caption,
                caption_label=caption_label,
            )
            await self.wc._save_working_copy(entry)

        out: Dict[str, Any] = {
            "status": "success",
            "document_id": doc_id,
            "chart_id": compiled["chart_id"],
            "chart_type": compiled["chart_type"],
            "render_tier": compiled["tier"],
            "data_mode": compiled["data_mode"],
            "theme": compiled["theme"].name,
            "link": compiled["link"],
            "design_warnings": compiled["design_warnings"],
        }
        if compiled.get("caption_bookmark"):
            out["bookmark_name"] = compiled["caption_bookmark"]
        return out

    async def update_chart(
        self,
        document_id: Optional[str] = None,
        chart_id: Optional[str] = None,
        chart_type: Optional[str] = None,
        switch_row_column: bool = False,
        title: Optional[str] = None,
        subtitle: Optional[str] = None,
        source_footnote: Optional[str] = None,
        number_format: Optional[str] = None,
        secondary_number_format: Optional[str] = None,
        theme: Optional[str] = None,
        colors: Optional[Sequence[str]] = None,
        font_family: Optional[str] = None,
        elements: Optional[Dict[str, Any]] = None,
        axes: Optional[Dict[str, Any]] = None,
        style: Optional[Dict[str, Any]] = None,
        filters: Optional[Dict[str, Any]] = None,
        layout: Optional[Dict[str, Any]] = None,
        width: Optional[float] = None,
        height: Optional[float] = None,
        options: Optional[Dict[str, Any]] = None,
        strict_design: bool = False,
    ) -> Dict[str, Any]:
        doc_id = self.wc._resolve_document_id(document_id)
        entry = self.wc._get_entry(doc_id)
        doc = entry["docx_object"]

        item = self._find_chart_entry(doc, chart_id)
        if item is None:
            raise ValueError(f"Chart '{chart_id}' not found in document '{doc_id}'. Call word_chart_list to see available chart_ids.")

        meta = copy.deepcopy(item["metadata"])
        cats, ser = _extract_chart_part_data(item)
        if switch_row_column:
            cats, ser = transpose_categories_and_series(cats, ser)

        compiled = await self._recompile_from_meta(
            item,
            chart_type=chart_type,
            categories=cats,
            series=ser,
            title=title,
            subtitle=subtitle,
            source_footnote=source_footnote,
            number_format=number_format,
            secondary_number_format=secondary_number_format,
            theme_name=theme,
            colors=colors,
            font_family=font_family,
            elements={**(meta.get("elements") or {}), **(elements or {})},
            axes={**(meta.get("axes") or {}), **(axes or {})},
            style={**(meta.get("style") or {}), **(style or {})},
            filters={**(meta.get("filters") or {}), **(filters or {})},
            options={**(meta.get("options") or {}), **(options or {})},
            width_in=width,
            height_in=height,
            layout_override={**(meta.get("layout") or {}), **(layout or {})},
            strict_design=strict_design,
            preserve_data_mode=meta.get("data_mode", "embedded"),
            preserve_link=meta.get("link"),
        )

        async with self.wc._get_handle_lock(doc_id):
            self._replace_existing_chart(doc, entry, item, compiled)
            await self.wc._save_working_copy(entry)

        return {
            "status": "success",
            "document_id": doc_id,
            "chart_id": compiled["chart_id"],
            "chart_type": compiled["chart_type"],
            "render_tier": compiled["tier"],
            "switched_row_column": bool(switch_row_column),
            "theme": compiled["theme"].name,
            "design_warnings": compiled["design_warnings"],
        }

    async def chart_data(
        self,
        document_id: Optional[str] = None,
        action: str = "inspect",
        chart_id: Optional[str] = None,
        categories: Optional[Sequence[Any]] = None,
        series: Optional[Sequence[Dict[str, Any]]] = None,
        number_format: Optional[str] = None,
        excel_link: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        doc_id = self.wc._resolve_document_id(document_id)
        entry = self.wc._get_entry(doc_id)
        doc = entry["docx_object"]
        act = str(action or "inspect").strip().lower()

        if act == "refresh_links":
            items = [self._find_chart_entry(doc, chart_id)] if chart_id else self._scan_charts(doc)
            items = [it for it in items if it is not None and it.get("data_mode") == "linked_excel" and it.get("link")]
            if not items:
                return {"status": "success", "document_id": doc_id, "refreshed_count": 0, "charts": []}
            refreshed: List[Dict[str, Any]] = []
            for it in items:
                lk = dict(it["link"])
                try:
                    extracted = await extract_excel_range_data(
                        workbook_path=str(lk["workbook_path"]),
                        cell_range=str(lk["cell_range"]),
                        sheet_name=lk.get("sheet_name"),
                        orientation=str(lk.get("orientation", "columns")),
                        has_headers=bool(lk.get("has_headers", True)),
                        auto_recalc=True,
                        applescript=self.wc.applescript,
                    )
                except FileNotFoundError as exc:
                    raise FileNotFoundError(
                        f"Linked workbook for chart '{it['chart_id']}' moved or missing: '{lk['workbook_path']}'. "
                        "Use word_chart_data(action='relink', ...) to point to its new location."
                    ) from exc
                new_link = {
                    **lk,
                    "source_mtime": extracted["source_mtime"],
                    "last_refreshed_utc": extracted["last_refreshed_utc"],
                    "recalculated_live": extracted["recalculated_live"],
                }
                compiled = await self._recompile_from_meta(
                    it,
                    categories=extracted["categories"],
                    series=extracted["series"],
                    number_format=it["metadata"].get("number_format") or extracted.get("number_format"),
                    preserve_data_mode="linked_excel",
                    preserve_link=new_link,
                )
                async with self.wc._get_handle_lock(doc_id):
                    self._replace_existing_chart(doc, entry, it, compiled)
                    await self.wc._save_working_copy(entry)
                refreshed.append({"chart_id": it["chart_id"], "workbook_path": lk["workbook_path"], "recalculated_live": extracted["recalculated_live"]})
            return {"status": "success", "document_id": doc_id, "refreshed_count": len(refreshed), "charts": refreshed}

        item = self._find_chart_entry(doc, chart_id)
        if item is None:
            raise ValueError(f"Chart '{chart_id}' not found in document '{doc_id}'.")

        if act == "inspect":
            cats, ser = _extract_chart_part_data(item)
            return {
                "status": "success",
                "document_id": doc_id,
                "chart_id": item["chart_id"],
                "chart_type": item["chart_type"],
                "render_tier": item["tier"],
                "data_mode": item["data_mode"],
                "link": item["link"],
                "categories": cats,
                "series": ser,
                "number_format": item["metadata"].get("number_format"),
            }

        if act == "break_link":
            compiled = await self._recompile_from_meta(item, data_mode="embedded")
            async with self.wc._get_handle_lock(doc_id):
                self._replace_existing_chart(doc, entry, item, compiled)
                await self.wc._save_working_copy(entry)
            return {"status": "success", "document_id": doc_id, "chart_id": item["chart_id"], "data_mode": "embedded", "link": None}

        if act in ("link_excel", "relink"):
            compiled = await self._recompile_from_meta(
                item,
                data_mode="linked_excel",
                excel_link=dict(excel_link or {}),
                number_format=number_format or item["metadata"].get("number_format"),
            )
            async with self.wc._get_handle_lock(doc_id):
                self._replace_existing_chart(doc, entry, item, compiled)
                await self.wc._save_working_copy(entry)
            return {"status": "success", "document_id": doc_id, "chart_id": item["chart_id"], "data_mode": "linked_excel", "link": compiled["link"]}

        if act == "edit":
            fb_cats, fb_ser = _extract_chart_part_data(item)
            new_cats = list(categories) if categories is not None else fb_cats
            new_ser = list(series) if series is not None else fb_ser
            compiled = await self._recompile_from_meta(
                item,
                data_mode="embedded",
                categories=new_cats,
                series=new_ser,
                number_format=number_format or item["metadata"].get("number_format"),
            )
            async with self.wc._get_handle_lock(doc_id):
                self._replace_existing_chart(doc, entry, item, compiled)
                await self.wc._save_working_copy(entry)
            return {
                "status": "success",
                "document_id": doc_id,
                "chart_id": item["chart_id"],
                "data_mode": "embedded",
                "series_count": len(new_ser),
                "category_count": len(new_cats),
            }

        raise ValueError(f"Unsupported action '{action}'. Use: inspect, edit, link_excel, relink, break_link, refresh_links.")

    async def list_charts(self, document_id: Optional[str] = None) -> Dict[str, Any]:
        doc_id = self.wc._resolve_document_id(document_id)
        doc = self.wc._get_entry(doc_id)["docx_object"]
        items = self._scan_charts(doc)
        return {
            "status": "success",
            "document_id": doc_id,
            "count": len(items),
            "charts": [
                {
                    "chart_id": it["chart_id"],
                    "chart_type": it["chart_type"],
                    "render_tier": it["tier"],
                    "title": it.get("title"),
                    "theme": it.get("theme"),
                    "data_mode": it["data_mode"],
                    "link": it.get("link"),
                    "paragraph_index": it.get("paragraph_index"),
                }
                for it in items
            ],
        }

    async def delete_chart(self, document_id: Optional[str] = None, chart_id: Optional[str] = None) -> Dict[str, Any]:
        doc_id = self.wc._resolve_document_id(document_id)
        entry = self.wc._get_entry(doc_id)
        doc = entry["docx_object"]
        item = self._find_chart_entry(doc, chart_id)
        if item is None:
            raise ValueError(f"Chart '{chart_id}' not found in document '{doc_id}'.")
        resolved_cid = item["chart_id"]

        async with self.wc._get_handle_lock(doc_id):
            deleted_parts: set[str] = entry.setdefault("deleted_ooxml_parts", set())
            old_part = item.get("chart_part")
            if old_part is not None:
                deleted_parts.add(str(old_part.partname).lstrip("/"))
                for rel in list(old_part.rels.values()):
                    if not rel.is_external:
                        deleted_parts.add(str(rel.target_part.partname).lstrip("/"))
            old_rid = item.get("rel_id")
            if old_rid and old_rid in doc.part.rels:
                doc.part.rels.pop(old_rid, None)

            _remove_companion_paragraphs(doc, resolved_cid)
            if item.get("table_el") is not None:
                t_el = item["table_el"]
                t_el.getparent().remove(t_el)
            else:
                p_el = item["paragraph_el"]
                p_el.getparent().remove(p_el)
            await self.wc._save_working_copy(entry)

        return {"status": "success", "document_id": doc_id, "deleted_chart_id": resolved_cid}

    async def export_chart_image(
        self,
        document_id: Optional[str] = None,
        chart_id: Optional[str] = None,
        output_path: str = "",
        file_format: str = "png",
    ) -> Dict[str, Any]:
        """Export a single Word chart to PNG or PDF via isolated focus-safe Microsoft Word rendering."""
        doc_id = self.wc._resolve_document_id(document_id)
        entry = self.wc._get_entry(doc_id)
        doc = entry["docx_object"]
        item = self._find_chart_entry(doc, chart_id)
        if item is None:
            raise ValueError(f"Chart '{chart_id}' not found in document '{doc_id}'.")
        chart_id = item["chart_id"]

        fmt = str(file_format or "png").strip().lower().lstrip(".")
        if fmt not in ("png", "pdf"):
            raise ValueError("file_format must be 'png' or 'pdf'.")
        out_p = resolve_file_path(output_path, must_exist=False, for_write=True)
        if not out_p.suffix:
            out_p = assert_safe_write_path(out_p.with_suffix(f".{fmt}"), raw_input=output_path)
        out_p.parent.mkdir(parents=True, exist_ok=True)

        if item["tier"] == "static_fallback_only" and fmt == "png":
            blip = item["container_el"].find(f".//{{{A_NS}}}blip")
            if blip is not None:
                embed_rid = blip.get(f"{{{R_NS}}}embed")
                if embed_rid and embed_rid in doc.part.rels:
                    out_p.write_bytes(doc.part.rels[embed_rid].target_part.blob)
                    return {"status": "success", "document_id": doc_id, "chart_id": chart_id, "file_path": str(out_p), "format": "png", "render_engine": "embedded_png"}

        if not DEFAULT_CONFIG.get("enable_applescript", True):
            raise RuntimeError("Exporting native Word charts to PNG/PDF requires macOS Microsoft Word AppleScript (M365_MCP_ENABLE_APPLESCRIPT=true).")

        meta = item["metadata"]
        w_in = float(meta.get("width_in", 6.5))
        h_in = float(meta.get("height_in", 4.0))
        iso_doc = Document()
        sec = iso_doc.sections[0]
        sec.page_width = Inches(w_in + 0.4)
        sec.page_height = Inches(h_in + 0.8)
        sec.top_margin = Inches(0.2)
        sec.bottom_margin = Inches(0.2)
        sec.left_margin = Inches(0.2)
        sec.right_margin = Inches(0.2)

        compiled = await self._recompile_from_meta(item, data_mode="embedded", width_in=w_in, height_in=h_in)
        self._insert_compiled_into_doc(iso_doc, compiled, width_in=w_in, height_in=h_in, layout={"wrap_style": "inline"})

        # Stage temporary export files alongside output_path (same directory as caller's target)
        tmp_docx = out_p.parent / f".m365_wchart_{uuid.uuid4().hex[:8]}.docx"
        tmp_pdf = out_p if fmt == "pdf" else (out_p.parent / f".m365_wchart_{uuid.uuid4().hex[:8]}.pdf")
        try:
            await asyncio.to_thread(iso_doc.save, str(tmp_docx))
            open_res = await self.wc.applescript.open_word_file(str(tmp_docx), read_only=False, activate=False)
            live_doc_name = str((open_res or {}).get("document_name") or tmp_docx.name)
            try:
                await self.wc.applescript.save_word_document(document_name=live_doc_name, file_path=str(tmp_pdf), file_format="pdf")
            finally:
                try:
                    await self.wc.applescript.close_word_document(document_name=live_doc_name, save_changes="no")
                except Exception as close_exc:
                    logger.debug(f"Best-effort close of isolated Word export document failed: {close_exc}")

            if fmt == "png":
                proc = await asyncio.create_subprocess_exec(
                    "/usr/bin/sips",
                    "-s",
                    "format",
                    "png",
                    "-s",
                    "dpiHeight",
                    "300",
                    "-s",
                    "dpiWidth",
                    "300",
                    str(tmp_pdf),
                    "--out",
                    str(out_p),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.PIPE,
                )
                try:
                    _, stderr = await asyncio.wait_for(proc.communicate(), timeout=30.0)
                except (asyncio.TimeoutError, asyncio.CancelledError):
                    await self.wc.applescript._terminate_and_reap(proc, wait_timeout=2.0)
                    raise
                if proc.returncode != 0 or not out_p.exists():
                    raise RuntimeError(f"macOS sips PDF->PNG conversion failed: {stderr.decode('utf-8', 'ignore').strip()}")
        finally:
            for p in (tmp_docx, None if fmt == "pdf" else tmp_pdf):
                if p and p.exists():
                    try:
                        p.unlink()
                    except OSError:
                        pass

        return {
            "status": "success",
            "document_id": doc_id,
            "chart_id": chart_id,
            "file_path": str(out_p),
            "format": fmt,
            "render_engine": "word_macos",
        }
