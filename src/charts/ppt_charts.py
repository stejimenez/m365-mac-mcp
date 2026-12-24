"""Independent native PowerPoint (.pptx) chart suite manager (zero Word dependencies)."""

from __future__ import annotations

import asyncio
import copy
import io
import re
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt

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
from utils.ooxml_preserve import reconcile_ooxml_package
from utils.validators import assert_safe_write_path, resolve_file_path

logger = setup_logger(__name__)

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

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX_NS = "http://schemas.microsoft.com/office/drawing/2014/chartex"
CX1_NS = "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

EMU_PER_INCH = 914400

SLIDE_LAYOUT_PRESETS: Dict[str, Tuple[float, float, float, float]] = {
    "full_body": (0.65, 1.35, 12.03, 5.45),
    "left_half": (0.65, 1.35, 5.85, 5.45),
    "right_half": (6.83, 1.35, 5.85, 5.45),
    "top_half": (0.65, 1.35, 12.03, 2.60),
    "bottom_half": (0.65, 4.20, 12.03, 2.60),
    "quadrant_tl": (0.65, 1.35, 5.85, 2.60),
    "quadrant_tr": (6.83, 1.35, 5.85, 2.60),
    "quadrant_bl": (0.65, 4.20, 5.85, 2.60),
    "quadrant_br": (6.83, 4.20, 5.85, 2.60),
}


def _rgb(hex_c: str) -> RGBColor:
    h = normalize_hex(hex_c)
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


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


def _next_shape_id(slide) -> int:
    max_id = 10
    for el in slide._element.xpath(".//*[local-name()='cNvPr']"):
        raw = el.get("id")
        if raw and raw.isdigit():
            max_id = max(max_id, int(raw))
    return max_id + 1


def _resolve_box(
    prs,
    position: Optional[Dict[str, float]],
    size: Optional[Dict[str, float]],
    layout: Optional[Dict[str, Any]],
) -> Tuple[float, float, float, float]:
    lay = dict(layout or {})
    preset = str(lay.get("preset") or "").strip().lower()
    if preset in SLIDE_LAYOUT_PRESETS:
        x, y, w, h = SLIDE_LAYOUT_PRESETS[preset]
    else:
        x = float((position or {}).get("x", 0.65))
        y = float((position or {}).get("y", 1.35))
        w = float((size or {}).get("width", 11.9))
        h = float((size or {}).get("height", 5.35))

    slide_w = prs.slide_width / EMU_PER_INCH
    slide_h = prs.slide_height / EMU_PER_INCH
    margin = float(lay.get("margin", 0.5))

    align = str(lay.get("align") or "").strip().lower()
    if align == "center":
        x = max(margin, (slide_w - w) / 2.0)
    elif align == "left":
        x = margin
    elif align == "right":
        x = max(margin, slide_w - margin - w)

    valign = str(lay.get("vertical_align") or "").strip().lower()
    if valign == "middle":
        y = max(margin, (slide_h - h) / 2.0)

    if lay.get("snap_to_grid"):
        grid = float(lay.get("grid_step", 0.25))
        x = round(x / grid) * grid
        y = round(y / grid) * grid
        w = max(grid * 4, round(w / grid) * grid)
        h = max(grid * 4, round(h / grid) * grid)

    return x, y, w, h


def _apply_z_order(sp_tree: etree._Element, shape_el: etree._Element, z_order: Optional[str]) -> None:
    zo = str(z_order or "").strip().lower()
    if not zo or shape_el.getparent() is not sp_tree:
        return
    children = list(sp_tree)
    first_shape_idx = 2
    cur_idx = children.index(shape_el)
    if zo == "front":
        sp_tree.remove(shape_el)
        sp_tree.append(shape_el)
    elif zo == "back":
        sp_tree.remove(shape_el)
        sp_tree.insert(first_shape_idx, shape_el)
    elif zo == "forward" and cur_idx < len(children) - 1:
        sp_tree.remove(shape_el)
        sp_tree.insert(cur_idx + 1, shape_el)
    elif zo == "backward" and cur_idx > first_shape_idx:
        sp_tree.remove(shape_el)
        sp_tree.insert(cur_idx - 1, shape_el)


def _build_ppt_graphic_frame(
    *,
    rel_id: str,
    shape_id: int,
    chart_id: str,
    is_chartex: bool,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    lock_aspect: bool = False,
    descr_json: str = "",
) -> etree._Element:
    x = int(round(x_in * EMU_PER_INCH))
    y = int(round(y_in * EMU_PER_INCH))
    cx = int(round(w_in * EMU_PER_INCH))
    cy = int(round(h_in * EMU_PER_INCH))
    lock_xml = '<a:graphicFrameLocks noChangeAspect="1"/>' if lock_aspect else ""

    if is_chartex:
        gdata = (
            f'<a:graphicData uri="{CX_NS}">'
            f'<cx:chart xmlns:cx="{CX_NS}" xmlns:r="{R_NS}" r:id="{xml_escape(rel_id)}"/>'
            f"</a:graphicData>"
        )
    else:
        gdata = (
            f'<a:graphicData uri="{C_NS}">'
            f'<c:chart xmlns:c="{C_NS}" xmlns:r="{R_NS}" r:id="{xml_escape(rel_id)}"/>'
            f"</a:graphicData>"
        )

    gf = parse_xml(
        f'<p:graphicFrame xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        f"<p:nvGraphicFramePr>"
        f'<p:cNvPr id="{shape_id}" name="" descr=""/>'
        f"<p:cNvGraphicFramePr>{lock_xml}</p:cNvGraphicFramePr>"
        f"<p:nvPr/>"
        f"</p:nvGraphicFramePr>"
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm>'
        f"<a:graphic>{gdata}</a:graphic>"
        f"</p:graphicFrame>"
    )
    cnv = gf.find(f".//{{{P_NS}}}cNvPr")
    if cnv is not None:
        cnv.set("name", str(chart_id))
        cnv.set("descr", str(descr_json or chart_id))
    if not is_chartex:
        return gf

    alt = parse_xml(
        f'<mc:AlternateContent xmlns:mc="{MC_NS}" xmlns:p="{P_NS}">'
        f'<mc:Choice xmlns:cx1="{CX1_NS}" Requires="cx1"/>'
        f"<mc:Fallback/>"
        f"</mc:AlternateContent>"
    )
    alt.find(f"{{{MC_NS}}}Choice").append(gf)
    return alt


def _add_native_ppt_kpi_or_heatmap(slide, compiled: Dict[str, Any], x_in: float, y_in: float, w_in: float, h_in: float) -> None:
    ctype = compiled["chart_type"]
    theme: ChartTheme = compiled["theme"]
    meta = compiled["metadata"]
    opt = dict(meta.get("options") or {})
    typo = typography_scale("ppt")
    cid = compiled["chart_id"]
    meta_json = encode_chart_metadata(meta)

    if ctype == "heatmap":
        cats = compiled["categories"]
        ser = compiled["series"]
        rows_n = len(ser) + 1
        cols_n = len(cats) + 1
        tbl_shape = slide.shapes.add_table(rows_n, cols_n, Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
        tbl_shape._element.xpath(".//*[local-name()='cNvPr']")[0].set("name", cid)
        tbl_shape._element.xpath(".//*[local-name()='cNvPr']")[0].set("descr", meta_json)
        tbl = tbl_shape.table
        vals = [float(v) for s in ser for v in (s.get("values") or []) if v is not None]
        vmin, vmax = (min(vals), max(vals)) if vals else (0.0, 1.0)
        span = (vmax - vmin) or 1.0

        for c_i in range(cols_n):
            cell = tbl.cell(0, c_i)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(theme.total)
            cell.text = str(meta.get("title") or "") if c_i == 0 else str(cats[c_i - 1])
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.CENTER
            p.font.bold = True
            p.font.size = Pt(typo["axis"])
            p.font.color.rgb = _rgb("FFFFFF")
            p.font.name = theme.font_family

        for r_i, s in enumerate(ser):
            c0 = tbl.cell(r_i + 1, 0)
            c0.fill.solid()
            c0.fill.fore_color.rgb = _rgb(theme.card_bg)
            c0.text = str(s.get("name") or f"Row {r_i + 1}")
            p0 = c0.text_frame.paragraphs[0]
            p0.font.bold = True
            p0.font.size = Pt(typo["axis"])
            p0.font.color.rgb = _rgb(theme.ink)
            p0.font.name = theme.font_family
            s_vals = s.get("values") or []
            for c_i in range(len(cats)):
                v = s_vals[c_i] if c_i < len(s_vals) else None
                cell = tbl.cell(r_i + 1, c_i + 1)
                if v is not None:
                    t_norm = (float(v) - vmin) / span
                    bg = interpolate_hex("EDF2F7", theme.series[0], t_norm)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = _rgb(bg)
                    cell.text = f"{float(v):,.1f}" if abs(float(v)) < 1000 else f"{float(v):,.0f}"
                    p = cell.text_frame.paragraphs[0]
                    p.alignment = PP_ALIGN.RIGHT
                    p.font.size = Pt(typo["label"])
                    p.font.bold = t_norm > 0.65
                    p.font.color.rgb = _rgb(pick_contrast_text(bg))
                    p.font.name = theme.font_family
        return

    cards = opt.get("cards") or [
        {
            "label": meta.get("title") or (compiled["series"][0].get("name") if compiled["series"] else "KPI"),
            "value": opt.get("value_text") or (
                f"{compiled['series'][0]['values'][-1]:,.2f}"
                if compiled["series"] and compiled["series"][0].get("values")
                else "N/A"
            ),
            "delta": opt.get("delta_text") or "",
            "delta_positive": opt.get("delta_positive", True),
            "target": opt.get("target_text") or meta.get("subtitle") or "",
            "actual_ratio": opt.get("actual_ratio"),
        }
    ]
    n = len(cards)
    gap = 0.22
    card_w = (w_in - gap * (n - 1)) / n
    for i, card in enumerate(cards):
        cx = x_in + i * (card_w + gap)
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(y_in), Inches(card_w), Inches(h_in))
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(theme.card_bg)
        shp.line.color.rgb = _rgb(theme.card_border)
        shp.line.width = Pt(1.0)
        cnv = shp._element.xpath(".//*[local-name()='cNvPr']")[0]
        cnv.set("name", cid if i == 0 else f"{cid}_card_{i}")
        if i == 0:
            cnv.set("descr", meta_json)

        tf = shp.text_frame
        tf.word_wrap = True
        p0 = tf.paragraphs[0]
        r_lbl = p0.add_run()
        r_lbl.text = str(card.get("label") or "").upper()
        r_lbl.font.size = Pt(9.5)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = _rgb(theme.muted_ink)
        r_lbl.font.name = theme.font_family

        p1 = tf.add_paragraph()
        r_val = p1.add_run()
        r_val.text = str(card.get("value") or "")
        r_val.font.size = Pt(28.0)
        r_val.font.bold = True
        r_val.font.color.rgb = _rgb(theme.ink)
        r_val.font.name = theme.font_family

        delta_txt = str(card.get("delta") or "")
        if delta_txt:
            p2 = tf.add_paragraph()
            r_d = p2.add_run()
            r_d.text = delta_txt
            r_d.font.size = Pt(12.0)
            r_d.font.bold = True
            is_pos = card.get("delta_positive", not delta_txt.strip().startswith("-"))
            r_d.font.color.rgb = _rgb(theme.positive if is_pos else theme.negative)
            r_d.font.name = theme.font_family

        if ctype == "bullet_gauge" and card.get("actual_ratio") is not None:
            ratio = max(0.0, min(1.0, float(card["actual_ratio"])))
            p_b = tf.add_paragraph()
            filled = int(round(ratio * 18))
            rb = p_b.add_run()
            rb.text = ("█" * filled) + ("░" * (18 - filled))
            rb.font.size = Pt(10.0)
            rb.font.color.rgb = _rgb(theme.series[i % len(theme.series)])
        elif ctype == "sparkline_card" and compiled["series"]:
            vals = [float(v) for v in (compiled["series"][min(i, len(compiled["series"]) - 1)].get("values") or []) if v is not None]
            if vals:
                bars = "▁▂▃▄▅▆▇█"
                lo, hi = min(vals), max(vals)
                sp = (hi - lo) or 1.0
                p_s = tf.add_paragraph()
                rs = p_s.add_run()
                rs.text = "".join(bars[min(7, int((v - lo) / sp * 7))] for v in vals)
                rs.font.size = Pt(14.0)
                rs.font.color.rgb = _rgb(theme.series[i % len(theme.series)])

        tgt = str(card.get("target") or "")
        if tgt:
            p3 = tf.add_paragraph()
            rt = p3.add_run()
            rt.text = tgt
            rt.font.size = Pt(9.0)
            rt.font.color.rgb = _rgb(theme.muted_ink)
            rt.font.name = theme.font_family


def _extract_ppt_chart_data(item: Dict[str, Any]) -> Tuple[List[Any], List[Dict[str, Any]]]:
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


class PowerPointChartManager:
    """Self-contained PowerPoint chart engine attached to PowerPointController."""

    def __init__(self, ppt_controller: Any):
        self.pc = ppt_controller

    def _scan_charts(self, prs_id: str) -> List[Dict[str, Any]]:
        pres_entry = self.pc.active_presentations[prs_id]
        prs = pres_entry["pptx_object"]
        slide_id_by_idx = {sinfo["metadata"]["index"]: sid for sid, sinfo in pres_entry["slides"].items()}
        found: List[Dict[str, Any]] = []

        for s_idx, slide in enumerate(prs.slides):
            sid = slide_id_by_idx.get(s_idx, f"slide_{s_idx}")
            sp_tree = slide.shapes._spTree
            for child in list(sp_tree):
                c_ref = child.find(f".//{{{C_NS}}}chart")
                cx_ref = child.find(f".//{{{CX_NS}}}chart")
                cnv = child.find(f".//{{{P_NS}}}cNvPr")
                name = cnv.get("name") if cnv is not None else ""
                descr = cnv.get("descr") if cnv is not None else ""

                if c_ref is not None or cx_ref is not None:
                    ref_el = cx_ref if cx_ref is not None else c_ref
                    rid = ref_el.get(f"{{{R_NS}}}id")
                    rel = slide.part.rels.get(rid)
                    if rel is None:
                        continue
                    part = rel.target_part
                    meta = read_meta_from_xml(part.blob)
                    if not meta and descr and descr.startswith("{"):
                        meta = decode_chart_metadata(descr)
                    cid = meta.get("chart_id") or name or f"ppt_chart_{len(found) + 1}"
                    found.append(
                        {
                            "chart_id": cid,
                            "chart_type": meta.get("chart_type") or ("waterfall" if cx_ref is not None else "column_clustered"),
                            "tier": meta.get("tier") or ("native_chartex_office" if cx_ref is not None else "native_classic_ooxml"),
                            "slide_id": sid,
                            "slide_index": s_idx,
                            "slide": slide,
                            "element": child,
                            "rel_id": rid,
                            "chart_part": part,
                            "metadata": meta,
                            "data_mode": meta.get("data_mode", "embedded"),
                            "link": meta.get("link"),
                            "title": meta.get("title"),
                            "theme": meta.get("theme"),
                        }
                    )
                elif descr and descr.startswith("{") and ('"static_fallback_only"' in descr or '"native_office_shape_table"' in descr):
                    meta = decode_chart_metadata(descr)
                    found.append(
                        {
                            "chart_id": meta.get("chart_id") or name,
                            "chart_type": meta.get("chart_type") or "kpi_card",
                            "tier": meta.get("tier") or "native_office_shape_table",
                            "slide_id": sid,
                            "slide_index": s_idx,
                            "slide": slide,
                            "element": child,
                            "rel_id": None,
                            "chart_part": None,
                            "metadata": meta,
                            "data_mode": meta.get("data_mode", "embedded"),
                            "link": meta.get("link"),
                            "title": meta.get("title"),
                            "theme": meta.get("theme"),
                        }
                    )
        return found

    def _find_chart(self, prs_id: str, chart_id: Optional[str]) -> Optional[Dict[str, Any]]:
        items = self._scan_charts(prs_id)
        if not chart_id:
            if len(items) == 1:
                return items[0]
            if not items:
                raise ValueError("No charts found in the active PowerPoint presentation.")
            raise ValueError(
                f"Multiple charts ({len(items)}) exist in this presentation; pass chart_id explicitly (call ppt_chart_list)."
            )
        for item in items:
            if item["chart_id"] == chart_id:
                return item
        return None

    def _attach_ooxml_chart_parts(self, slide, compiled: Dict[str, Any]) -> Tuple[str, bool]:
        pkg = slide.part.package
        is_cx = compiled["tier"] == "native_chartex_office"

        xl_idx = _next_part_index(pkg, "/ppt/embeddings/Microsoft_Excel_Worksheet", ".xlsx")
        xl_part = Part(
            partname=PackURI(f"/ppt/embeddings/Microsoft_Excel_Worksheet{xl_idx}.xlsx"),
            content_type=CT_XLSX,
            package=pkg,
            blob=compiled["xlsx_bytes"],
        )

        if is_cx:
            c_idx = _next_part_index(pkg, "/ppt/charts/chartEx", ".xml")
            chart_part = Part(
                partname=PackURI(f"/ppt/charts/chartEx{c_idx}.xml"),
                content_type=CT_CHARTEX,
                package=pkg,
                blob=compiled["chart_xml"],
            )
            chart_part.relate_to(xl_part, RT_PACKAGE)
            if compiled.get("style_xml"):
                s_idx = _next_part_index(pkg, "/ppt/charts/style", ".xml")
                st_part = Part(PackURI(f"/ppt/charts/style{s_idx}.xml"), CT_CHART_STYLE, pkg, compiled["style_xml"])
                chart_part.relate_to(st_part, RT_CHART_STYLE)
            if compiled.get("colors_xml"):
                co_idx = _next_part_index(pkg, "/ppt/charts/colors", ".xml")
                co_part = Part(PackURI(f"/ppt/charts/colors{co_idx}.xml"), CT_CHART_COLORS, pkg, compiled["colors_xml"])
                chart_part.relate_to(co_part, RT_CHART_COLORS)
            rel_type = RT_CHARTEX
        else:
            c_idx = _next_part_index(pkg, "/ppt/charts/chart", ".xml")
            chart_part = Part(
                partname=PackURI(f"/ppt/charts/chart{c_idx}.xml"),
                content_type=CT_CLASSIC_CHART,
                package=pkg,
                blob=compiled["chart_xml"],
            )
            chart_part.relate_to(xl_part, RT_PACKAGE)
            rel_type = RT_CLASSIC_CHART

        link = compiled.get("link") or {}
        if link.get("native_office_link") and link.get("workbook_path"):
            chart_part.relate_to(Path(link["workbook_path"]).as_uri(), RT_EXTERNAL_LINK, is_external=True)

        rid = slide.part.relate_to(chart_part, rel_type)
        return rid, is_cx

    def _insert_compiled_into_slide(
        self,
        prs,
        slide,
        compiled: Dict[str, Any],
        *,
        x_in: float,
        y_in: float,
        w_in: float,
        h_in: float,
        layout: Optional[Dict[str, Any]] = None,
    ) -> None:
        lay = dict(layout or {})
        meta = compiled["metadata"]
        meta["position"] = {"x": x_in, "y": y_in}
        meta["size"] = {"width": w_in, "height": h_in}
        meta["layout"] = lay

        sp_tree = slide.shapes._spTree
        source_txt = meta.get("source_footnote")
        chart_h = (h_in - 0.30) if (source_txt and compiled["tier"] != "static_fallback_only") else h_in

        if compiled["tier"] == "native_office_shape_table":
            _add_native_ppt_kpi_or_heatmap(slide, compiled, x_in, y_in, w_in, chart_h)
            inserted_el = sp_tree[-1]
        elif compiled["tier"] == "static_fallback_only":
            pic = slide.shapes.add_picture(io.BytesIO(compiled["png_bytes"]), Inches(x_in), Inches(y_in), width=Inches(w_in), height=Inches(h_in))
            cnv = pic._element.xpath(".//*[local-name()='cNvPr']")[0]
            cnv.set("name", compiled["chart_id"])
            cnv.set("descr", encode_chart_metadata(meta))
            inserted_el = pic._element
        else:
            rid, is_cx = self._attach_ooxml_chart_parts(slide, compiled)
            gf = _build_ppt_graphic_frame(
                rel_id=rid,
                shape_id=_next_shape_id(slide),
                chart_id=compiled["chart_id"],
                is_chartex=is_cx,
                x_in=x_in,
                y_in=y_in,
                w_in=w_in,
                h_in=chart_h,
                lock_aspect=bool(lay.get("lock_aspect_ratio", False)),
                descr_json=encode_chart_metadata(meta) if is_cx else compiled["chart_id"],
            )
            sp_tree.append(gf)
            inserted_el = gf

        _apply_z_order(sp_tree, inserted_el, lay.get("z_order"))

        if source_txt and compiled["tier"] != "static_fallback_only":
            theme: ChartTheme = compiled["theme"]
            typo = typography_scale("ppt")
            tb = slide.shapes.add_textbox(Inches(x_in), Inches(y_in + chart_h + 0.04), Inches(w_in), Inches(0.24))
            tb._element.xpath(".//*[local-name()='cNvPr']")[0].set("name", f"{compiled['chart_id']}_footnote")
            p = tb.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = str(source_txt)
            r.font.size = Pt(typo["footnote"])
            r.font.italic = True
            r.font.color.rgb = _rgb(theme.muted_ink)
            r.font.name = theme.font_family

    def _remove_chart_elements(self, pres_entry: Dict[str, Any], item: Dict[str, Any]) -> None:
        slide = item["slide"]
        sp_tree = slide.shapes._spTree
        cid = item["chart_id"]
        deleted_parts: set[str] = pres_entry.setdefault("deleted_ooxml_parts", set())
        old_part = item.get("chart_part")
        if old_part is not None:
            deleted_parts.add(str(old_part.partname).lstrip("/"))
            for rel in list(old_part.rels.values()):
                if not rel.is_external:
                    deleted_parts.add(str(rel.target_part.partname).lstrip("/"))
        old_rid = item.get("rel_id")
        if old_rid and old_rid in slide.part.rels:
            slide.part.rels.pop(old_rid)

        el = item["element"]
        if el.getparent() is sp_tree:
            sp_tree.remove(el)

        for child in list(sp_tree):
            cnv = child.find(f".//{{{P_NS}}}cNvPr")
            cname = cnv.get("name") if cnv is not None else ""
            if cname == f"{cid}_footnote" or cname.startswith(f"{cid}_card_"):
                sp_tree.remove(child)

    async def _recompile_from_meta(
        self,
        item: Dict[str, Any],
        *,
        w_in: float,
        h_in: float,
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
        x_in: Optional[float] = None,
        y_in: Optional[float] = None,
        layout_meta: Optional[Dict[str, Any]] = None,
        strict_design: bool = False,
        preserve_data_mode: Optional[str] = None,
        preserve_link: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        meta = copy.deepcopy(item["metadata"])
        fb_cats, fb_ser = _extract_ppt_chart_data(item)
        extra: Dict[str, Any] = {
            "position": {"x": x_in, "y": y_in} if (x_in is not None and y_in is not None) else meta.get("position"),
            "size": {"width": w_in, "height": h_in},
            "layout": layout_meta if layout_meta is not None else (meta.get("layout") or {}),
        }
        return await compile_chart_artifact(
            host="ppt",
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
            extra_meta=extra,
            applescript=self.pc.applescript,
            language=meta.get("language"),
        )

    async def create_chart(
        self,
        slide_id: Optional[str] = None,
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
        position: Optional[Dict[str, float]] = None,
        size: Optional[Dict[str, float]] = None,
        options: Optional[Dict[str, Any]] = None,
        strict_design: bool = False,
    ) -> Dict[str, Any]:
        prs_id, resolved_sid, slide = self.pc._find_slide(slide_id)
        pres_entry = self.pc.active_presentations[prs_id]
        prs = pres_entry["pptx_object"]
        x_in, y_in, w_in, h_in = _resolve_box(prs, position, size, layout)

        compiled = await compile_chart_artifact(
            host="ppt",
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
            width_in=w_in,
            height_in=h_in,
            extra_meta={
                "position": {"x": x_in, "y": y_in},
                "size": {"width": w_in, "height": h_in},
                "layout": dict(layout or {}),
            },
            applescript=self.pc.applescript,
            language=pres_entry["metadata"].get("language") or (prs.core_properties.language or None),
        )

        async with self.pc._get_handle_lock(prs_id):
            self._insert_compiled_into_slide(prs, slide, compiled, x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in, layout=layout)
            pres_entry["dirty"] = True

        return {
            "status": "success",
            "presentation_id": prs_id,
            "slide_id": resolved_sid,
            "chart_id": compiled["chart_id"],
            "chart_type": compiled["chart_type"],
            "render_tier": compiled["tier"],
            "data_mode": compiled["data_mode"],
            "theme": compiled["theme"].name,
            "link": compiled["link"],
            "design_warnings": compiled["design_warnings"],
        }

    async def update_chart(
        self,
        presentation_id: Optional[str] = None,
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
        position: Optional[Dict[str, float]] = None,
        size: Optional[Dict[str, float]] = None,
        options: Optional[Dict[str, Any]] = None,
        strict_design: bool = False,
    ) -> Dict[str, Any]:
        prs_id = self.pc._resolve_presentation_id(presentation_id)
        pres_entry = self.pc.active_presentations[prs_id]
        prs = pres_entry["pptx_object"]
        item = self._find_chart(prs_id, chart_id)
        if item is None:
            raise ValueError(f"Chart '{chart_id}' not found in presentation '{prs_id}'. Call ppt_chart_list first.")

        meta = copy.deepcopy(item["metadata"])
        cats, ser = _extract_ppt_chart_data(item)
        if switch_row_column:
            cats, ser = transpose_categories_and_series(cats, ser)

        merged_lay = {**(meta.get("layout") or {}), **(layout or {})}
        # Explicit position/size overrides any previously saved preset unless caller passed a new preset
        if (position is not None or size is not None) and not (layout or {}).get("preset"):
            merged_lay.pop("preset", None)
        merged_pos = {**(meta.get("position") or {}), **(position or {})} or None
        merged_size = {**(meta.get("size") or {}), **(size or {})} or None
        x_in, y_in, w_in, h_in = _resolve_box(
            prs,
            merged_pos,
            merged_size,
            merged_lay if layout else None,
        )

        compiled = await self._recompile_from_meta(
            item,
            w_in=w_in,
            h_in=h_in,
            x_in=x_in,
            y_in=y_in,
            layout_meta=merged_lay,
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
            strict_design=strict_design,
            preserve_data_mode=meta.get("data_mode", "embedded"),
            preserve_link=meta.get("link"),
        )

        async with self.pc._get_handle_lock(prs_id):
            self._remove_chart_elements(pres_entry, item)
            self._insert_compiled_into_slide(prs, item["slide"], compiled, x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in, layout=merged_lay)
            pres_entry["dirty"] = True

        return {
            "status": "success",
            "presentation_id": prs_id,
            "slide_id": item["slide_id"],
            "chart_id": compiled["chart_id"],
            "chart_type": compiled["chart_type"],
            "render_tier": compiled["tier"],
            "switched_row_column": bool(switch_row_column),
            "theme": compiled["theme"].name,
            "design_warnings": compiled["design_warnings"],
        }

    async def chart_data(
        self,
        presentation_id: Optional[str] = None,
        action: str = "inspect",
        chart_id: Optional[str] = None,
        categories: Optional[Sequence[Any]] = None,
        series: Optional[Sequence[Dict[str, Any]]] = None,
        number_format: Optional[str] = None,
        excel_link: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        prs_id = self.pc._resolve_presentation_id(presentation_id)
        pres_entry = self.pc.active_presentations[prs_id]
        prs = pres_entry["pptx_object"]
        act = str(action or "inspect").strip().lower()

        if act == "refresh_links":
            items = [self._find_chart(prs_id, chart_id)] if chart_id else self._scan_charts(prs_id)
            items = [it for it in items if it is not None and it.get("data_mode") == "linked_excel" and it.get("link")]
            if not items:
                return {"status": "success", "presentation_id": prs_id, "refreshed_count": 0, "charts": []}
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
                        applescript=self.pc.applescript,
                    )
                except FileNotFoundError as exc:
                    raise FileNotFoundError(
                        f"Linked workbook for chart '{it['chart_id']}' moved or missing: '{lk['workbook_path']}'. "
                        "Use ppt_chart_data(action='relink', ...) to point to its new location."
                    ) from exc
                new_link = {
                    **lk,
                    "source_mtime": extracted["source_mtime"],
                    "last_refreshed_utc": extracted["last_refreshed_utc"],
                    "recalculated_live": extracted["recalculated_live"],
                }
                x_in, y_in, w_in, h_in = _resolve_box(prs, it["metadata"].get("position"), it["metadata"].get("size"), None)
                compiled = await self._recompile_from_meta(
                    it,
                    w_in=w_in,
                    h_in=h_in,
                    categories=extracted["categories"],
                    series=extracted["series"],
                    number_format=it["metadata"].get("number_format") or extracted.get("number_format"),
                    preserve_data_mode="linked_excel",
                    preserve_link=new_link,
                )
                async with self.pc._get_handle_lock(prs_id):
                    self._remove_chart_elements(pres_entry, it)
                    self._insert_compiled_into_slide(prs, it["slide"], compiled, x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in, layout=it["metadata"].get("layout"))
                    pres_entry["dirty"] = True
                refreshed.append({"chart_id": it["chart_id"], "workbook_path": lk["workbook_path"], "recalculated_live": extracted["recalculated_live"]})
            return {"status": "success", "presentation_id": prs_id, "refreshed_count": len(refreshed), "charts": refreshed}

        item = self._find_chart(prs_id, chart_id)
        if item is None:
            raise ValueError(f"Chart '{chart_id}' not found in presentation '{prs_id}'.")

        if act == "inspect":
            cats, ser = _extract_ppt_chart_data(item)
            return {
                "status": "success",
                "presentation_id": prs_id,
                "slide_id": item["slide_id"],
                "chart_id": item["chart_id"],
                "chart_type": item["chart_type"],
                "render_tier": item["tier"],
                "data_mode": item["data_mode"],
                "link": item["link"],
                "categories": cats,
                "series": ser,
                "number_format": item["metadata"].get("number_format"),
            }

        x_in, y_in, w_in, h_in = _resolve_box(prs, item["metadata"].get("position"), item["metadata"].get("size"), None)
        if act == "break_link":
            compiled = await self._recompile_from_meta(item, w_in=w_in, h_in=h_in, data_mode="embedded")
            async with self.pc._get_handle_lock(prs_id):
                self._remove_chart_elements(pres_entry, item)
                self._insert_compiled_into_slide(prs, item["slide"], compiled, x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in, layout=item["metadata"].get("layout"))
                pres_entry["dirty"] = True
            return {"status": "success", "presentation_id": prs_id, "chart_id": item["chart_id"], "data_mode": "embedded", "link": None}

        if act in ("link_excel", "relink"):
            compiled = await self._recompile_from_meta(
                item,
                w_in=w_in,
                h_in=h_in,
                data_mode="linked_excel",
                excel_link=dict(excel_link or {}),
                number_format=number_format or item["metadata"].get("number_format"),
            )
            async with self.pc._get_handle_lock(prs_id):
                self._remove_chart_elements(pres_entry, item)
                self._insert_compiled_into_slide(prs, item["slide"], compiled, x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in, layout=item["metadata"].get("layout"))
                pres_entry["dirty"] = True
            return {"status": "success", "presentation_id": prs_id, "chart_id": item["chart_id"], "data_mode": "linked_excel", "link": compiled["link"]}

        if act == "edit":
            fb_cats, fb_ser = _extract_ppt_chart_data(item)
            new_cats = list(categories) if categories is not None else fb_cats
            new_ser = list(series) if series is not None else fb_ser
            compiled = await self._recompile_from_meta(
                item,
                w_in=w_in,
                h_in=h_in,
                data_mode="embedded",
                categories=new_cats,
                series=new_ser,
                number_format=number_format or item["metadata"].get("number_format"),
            )
            async with self.pc._get_handle_lock(prs_id):
                self._remove_chart_elements(pres_entry, item)
                self._insert_compiled_into_slide(prs, item["slide"], compiled, x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in, layout=item["metadata"].get("layout"))
                pres_entry["dirty"] = True
            return {
                "status": "success",
                "presentation_id": prs_id,
                "chart_id": item["chart_id"],
                "data_mode": "embedded",
                "series_count": len(new_ser),
                "category_count": len(new_cats),
            }

        raise ValueError(f"Unsupported action '{action}'. Use: inspect, edit, link_excel, relink, break_link, refresh_links.")

    async def list_charts(self, presentation_id: Optional[str] = None) -> Dict[str, Any]:
        prs_id = self.pc._resolve_presentation_id(presentation_id)
        items = self._scan_charts(prs_id)
        return {
            "status": "success",
            "presentation_id": prs_id,
            "count": len(items),
            "charts": [
                {
                    "chart_id": it["chart_id"],
                    "chart_type": it["chart_type"],
                    "render_tier": it["tier"],
                    "slide_id": it["slide_id"],
                    "slide_index": it["slide_index"],
                    "title": it.get("title"),
                    "theme": it.get("theme"),
                    "data_mode": it["data_mode"],
                    "link": it.get("link"),
                }
                for it in items
            ],
        }

    async def delete_chart(self, presentation_id: Optional[str] = None, chart_id: Optional[str] = None) -> Dict[str, Any]:
        prs_id = self.pc._resolve_presentation_id(presentation_id)
        pres_entry = self.pc.active_presentations[prs_id]
        item = self._find_chart(prs_id, chart_id)
        if item is None:
            raise ValueError(f"Chart '{chart_id}' not found in presentation '{prs_id}'.")
        resolved_cid = item["chart_id"]
        async with self.pc._get_handle_lock(prs_id):
            self._remove_chart_elements(pres_entry, item)
            pres_entry["dirty"] = True
        return {"status": "success", "presentation_id": prs_id, "deleted_chart_id": resolved_cid}

    async def export_chart_image(
        self,
        presentation_id: Optional[str] = None,
        chart_id: Optional[str] = None,
        output_path: str = "",
        file_format: str = "png",
    ) -> Dict[str, Any]:
        """Export a single PowerPoint chart to PNG or PDF via focus-safe PowerPoint AppleScript."""
        prs_id = self.pc._resolve_presentation_id(presentation_id)
        pres_entry = self.pc.active_presentations[prs_id]
        prs = pres_entry["pptx_object"]
        item = self._find_chart(prs_id, chart_id)
        if item is None:
            raise ValueError(f"Chart '{chart_id}' not found in presentation '{prs_id}'.")
        chart_id = item["chart_id"]

        fmt = str(file_format or "png").strip().lower().lstrip(".")
        if fmt not in ("png", "pdf"):
            raise ValueError("file_format must be 'png' or 'pdf'.")
        out_p = resolve_file_path(output_path, must_exist=False, for_write=True)
        if not out_p.suffix:
            out_p = assert_safe_write_path(out_p.with_suffix(f".{fmt}"), raw_input=output_path)
        out_p.parent.mkdir(parents=True, exist_ok=True)

        if item["tier"] == "static_fallback_only" and fmt == "png":
            blip = item["element"].find(f".//{{{A_NS}}}blip")
            if blip is not None:
                embed_rid = blip.get(f"{{{R_NS}}}embed")
                if embed_rid and embed_rid in item["slide"].part.rels:
                    out_p.write_bytes(item["slide"].part.rels[embed_rid].target_part.blob)
                    return {"status": "success", "presentation_id": prs_id, "chart_id": chart_id, "file_path": str(out_p), "format": "png", "render_engine": "embedded_png"}

        if not DEFAULT_CONFIG.get("enable_applescript", True):
            raise RuntimeError("Exporting native PowerPoint charts to PNG/PDF requires macOS PowerPoint AppleScript (M365_MCP_ENABLE_APPLESCRIPT=true).")

        # Stage alongside output_path under handle lock to avoid concurrent mutation races
        tmp_pptx = out_p.parent / f".m365_pchart_{uuid.uuid4().hex[:8]}.pptx"
        snapshot = pres_entry.get("ooxml_snapshot") or {}

        def _save_stage() -> None:
            prs.save(str(tmp_pptx))
            if snapshot:
                reconcile_ooxml_package(tmp_pptx, snapshot, deleted_parts=pres_entry.get("deleted_ooxml_parts"))

        try:
            async with self.pc._get_handle_lock(prs_id):
                await asyncio.to_thread(_save_stage)
            sp_tree = item["slide"].shapes._spTree
            shape_children = [ch for ch in list(sp_tree)[2:]]
            shape_idx = shape_children.index(item["element"]) if item["element"] in shape_children else 0
            exp = await self.pc.applescript.export_powerpoint_media(
                source_pptx=str(tmp_pptx),
                output_path=str(out_p),
                file_format=fmt,
                slide_index=item["slide_index"],
                shape_index=shape_idx,
                chart_only=(fmt == "png"),
            )
            return {
                "status": "success",
                "presentation_id": prs_id,
                "chart_id": chart_id,
                "file_path": str(exp.get("file_path") or out_p),
                "format": fmt,
                "render_engine": "powerpoint_macos",
            }
        finally:
            if tmp_pptx.exists():
                try:
                    tmp_pptx.unlink()
                except OSError:
                    pass
