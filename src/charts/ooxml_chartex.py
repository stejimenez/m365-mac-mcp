"""Office 2016+ <cx:chartSpace> builder for Waterfall, Funnel, Treemap, Sunburst, Histogram, Box & Whisker, and Pareto."""

from __future__ import annotations

import math
import uuid
from typing import Any, Dict, List, Optional, Sequence
from lxml import etree

from charts.design_system import ChartTheme, normalize_hex, pick_contrast_text, typography_scale
from charts.taxonomy import BRIDGE_PRESETS

CX_NS = "http://schemas.microsoft.com/office/drawing/2014/chartex"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CS_NS = "http://schemas.microsoft.com/office/drawing/2012/chartStyle"

CX_NSMAP = {"cx": CX_NS, "a": A_NS, "r": R_NS}


def _cx(tag: str) -> str:
    return f"{{{CX_NS}}}{tag}"


def _a(tag: str) -> str:
    return f"{{{A_NS}}}{tag}"


def _r(tag: str) -> str:
    return f"{{{R_NS}}}{tag}"


def _sub(parent: etree._Element, tag: str, **attrib: str) -> etree._Element:
    el = etree.SubElement(parent, tag)
    for k, v in attrib.items():
        el.set(k, str(v))
    return el


def _set_run_props(r_pr: etree._Element, size_pt: float, font: str, hex_color: str, bold: bool = False) -> None:
    r_pr.set("lang", "en-US")
    r_pr.set("sz", str(int(round(size_pt * 100))))
    r_pr.set("b", "1" if bold else "0")
    sf = _sub(r_pr, _a("solidFill"))
    _sub(sf, _a("srgbClr"), val=normalize_hex(hex_color))
    _sub(r_pr, _a("latin"), typeface=font)
    _sub(r_pr, _a("cs"), typeface=font)


def _add_cx_txpr(parent: etree._Element, size_pt: float, font: str, hex_color: str, bold: bool = False) -> None:
    tx_pr = _sub(parent, _cx("txPr"))
    _sub(tx_pr, _a("bodyPr"), rot="0", spcFirstLastPara="1", vertOverflow="ellipsis", vert="horz", wrap="square")
    _sub(tx_pr, _a("lstStyle"))
    p = _sub(tx_pr, _a("p"))
    p_pr = _sub(p, _a("pPr"))
    def_rpr = _sub(p_pr, _a("defRPr"))
    _set_run_props(def_rpr, size_pt, font, hex_color, bold=bold)
    _sub(p, _a("endParaRPr"), lang="en-US")


def _add_solid_fill(sp_pr: etree._Element, hex_color: str) -> None:
    sf = _sub(sp_pr, _a("solidFill"))
    _sub(sf, _a("srgbClr"), val=normalize_hex(hex_color))


def _add_line(sp_pr: etree._Element, hex_color: str, width_pt: float = 0.75) -> None:
    ln = _sub(sp_pr, _a("ln"), w=str(int(round(width_pt * 12700))))
    _add_solid_fill(ln, hex_color)


def build_chart_colors_xml(
    theme: ChartTheme,
    chart_type: str = "waterfall",
    has_custom_colors: bool = False,
) -> bytes:
    """Build companion cs:colorStyle XML so Office 365 renders native chartEx in the active executive theme."""
    root = etree.Element(f"{{{CS_NS}}}colorStyle", nsmap={"cs": CS_NS, "a": A_NS}, meth="cycle", id="10")
    if not has_custom_colors and chart_type in ("waterfall", "revenue_bridge", "ebitda_bridge", "cashflow_waterfall", "capex_breakdown"):
        head = [theme.positive, theme.negative, theme.total]
        head_norm = {normalize_hex(c) for c in head}
        palette = head + [c for c in theme.series if normalize_hex(c) not in head_norm]
    else:
        palette = list(theme.series)
    for hex_c in palette[:12]:
        _sub(root, _a("srgbClr"), val=normalize_hex(hex_c))
    _sub(root, f"{{{CS_NS}}}variation")
    for lum_mod, lum_off in ((60000, None), (80000, 20000), (80000, None), (60000, 40000), (50000, None), (70000, 30000)):
        var = _sub(root, f"{{{CS_NS}}}variation")
        _sub(var, _a("lumMod"), val=str(lum_mod))
        if lum_off is not None:
            _sub(var, _a("lumOff"), val=str(lum_off))
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _normalize_parent_label_layout(raw: Any) -> str:
    val = str(raw or "overlapping").strip().lower()
    if val not in ("none", "banner", "overlapping"):
        raise ValueError(f"Invalid treemap parent_label_layout {raw!r}; expected 'none', 'banner', or 'overlapping'.")
    return val


def _normalize_quartile_method(raw: Any) -> str:
    val = str(raw or "exclusive").strip().lower()
    if val not in ("inclusive", "exclusive"):
        raise ValueError(f"Invalid box_whisker quartile_method {raw!r}; expected 'inclusive' or 'exclusive'.")
    return val


def _use_light_inner_labels(chart_type: str, theme: ChartTheme, parent_label_layout: Any = None) -> bool:
    if chart_type not in ("treemap", "sunburst", "funnel"):
        return False
    if chart_type == "treemap" and _normalize_parent_label_layout(parent_label_layout) == "banner":
        return False
    return pick_contrast_text(theme.series[0]) == "FFFFFF"


def build_chart_style_xml(
    theme: ChartTheme,
    host: str = "word",
    chart_type: str = "",
    parent_label_layout: Any = None,
) -> bytes:
    """Build complete Microsoft Office schema-valid cs:chartStyle XML matching the active executive theme."""
    typo = typography_scale(host)
    ink = normalize_hex(theme.ink)
    muted = normalize_hex(theme.muted_ink)
    grid = normalize_hex(theme.gridline)
    sz_axis = str(int(round(typo["axis"] * 100)))
    sz_lbl = str(int(round(typo["label"] * 100)))
    sz_title = str(int(round(typo["title"] * 100)))
    sz_leg = str(int(round(typo["legend"] * 100)))
    inner_label_chart = _use_light_inner_labels(chart_type, theme, parent_label_layout)

    def _cs(tag: str) -> str:
        return f"{{{CS_NS}}}{tag}"

    def _add_refs(parent: etree._Element, font_hex: str, *, auto_fill: bool = False, auto_ln: bool = False) -> None:
        ln_ref = _sub(parent, _cs("lnRef"), idx="0")
        if auto_ln:
            _sub(ln_ref, _cs("styleClr"), val="auto")
        fill_ref = _sub(parent, _cs("fillRef"), idx="0")
        if auto_fill:
            _sub(fill_ref, _cs("styleClr"), val="auto")
        _sub(parent, _cs("effectRef"), idx="0")
        fr = _sub(parent, _cs("fontRef"), idx="minor")
        _sub(fr, _a("srgbClr"), val=font_hex)

    def _add_def_rpr(parent: etree._Element, sz: str, *, bold: bool = False) -> None:
        attrs = {"sz": sz}
        if bold:
            attrs["b"] = "1"
        dr = _sub(parent, _cs("defRPr"), **attrs)
        _sub(dr, _a("latin"), typeface=theme.font_family)
        _sub(dr, _a("cs"), typeface=theme.font_family)

    root = etree.Element(_cs("chartStyle"), nsmap={"cs": CS_NS, "a": A_NS}, id="395")

    # 1. axisTitle
    el = _sub(root, _cs("axisTitle"))
    _add_refs(el, muted)
    _add_def_rpr(el, sz_axis)

    # 2. categoryAxis
    el = _sub(root, _cs("categoryAxis"))
    _add_refs(el, muted)
    sp = _sub(el, _cs("spPr"))
    ln = _sub(sp, _a("ln"), w="9525", cap="flat", cmpd="sng", algn="ctr")
    _add_solid_fill(ln, grid)
    _add_def_rpr(el, sz_axis)

    # 3. chartArea (transparent background, zero outer border)
    el = _sub(root, _cs("chartArea"), mods="allowNoFillOverride allowNoLineOverride")
    _add_refs(el, ink)
    sp = _sub(el, _cs("spPr"))
    _sub(sp, _a("noFill"))
    _sub(_sub(sp, _a("ln")), _a("noFill"))
    _add_def_rpr(el, sz_axis)

    # 4. dataLabel (white bold inside dark tiles/rings/bars on treemap/sunburst/funnel; dark ink outside on axis charts)
    el = _sub(root, _cs("dataLabel"))
    _add_refs(el, "FFFFFF" if inner_label_chart else ink)
    _add_def_rpr(el, sz_lbl, bold=inner_label_chart)

    # 5. dataLabelCallout
    el = _sub(root, _cs("dataLabelCallout"))
    _add_refs(el, muted)
    sp = _sub(el, _cs("spPr"))
    _add_solid_fill(sp, "FFFFFF")
    _add_line(sp, grid, width_pt=0.75)
    _add_def_rpr(el, sz_lbl)

    # 6. dataPoint & dataPoint3D
    for tag in ("dataPoint", "dataPoint3D"):
        el = _sub(root, _cs(tag))
        _add_refs(el, ink, auto_fill=True)
        sp = _sub(el, _cs("spPr"))
        _sub(_sub(sp, _a("solidFill")), _a("schemeClr"), val="phClr")

    # 7. dataPointLine
    el = _sub(root, _cs("dataPointLine"))
    _add_refs(el, ink, auto_ln=True)
    sp = _sub(el, _cs("spPr"))
    ln = _sub(sp, _a("ln"), w="25400", cap="rnd")
    _sub(_sub(ln, _a("solidFill")), _a("schemeClr"), val="phClr")

    # 8. dataPointMarker & dataPointMarkerLayout
    el = _sub(root, _cs("dataPointMarker"))
    _add_refs(el, ink, auto_fill=True)
    sp = _sub(el, _cs("spPr"))
    _sub(_sub(sp, _a("solidFill")), _a("schemeClr"), val="phClr")
    _add_line(sp, "FFFFFF", width_pt=0.75)
    _sub(root, _cs("dataPointMarkerLayout"), symbol="circle", size="5")

    # 9. dataPointWireframe
    el = _sub(root, _cs("dataPointWireframe"))
    _add_refs(el, ink, auto_ln=True)
    sp = _sub(el, _cs("spPr"))
    ln = _sub(sp, _a("ln"), w="25400", cap="rnd")
    _sub(_sub(ln, _a("solidFill")), _a("schemeClr"), val="phClr")

    # 10. dataTable
    el = _sub(root, _cs("dataTable"))
    _add_refs(el, muted)
    _add_line(_sub(el, _cs("spPr")), grid, width_pt=0.75)
    _add_def_rpr(el, sz_axis)

    # 11. downBar, dropLine, errorBar, floor
    el = _sub(root, _cs("downBar"))
    _add_refs(el, ink)
    _add_solid_fill(_sub(el, _cs("spPr")), theme.negative)

    for tag in ("dropLine", "errorBar"):
        el = _sub(root, _cs(tag))
        _add_refs(el, ink)
        _add_line(_sub(el, _cs("spPr")), muted, width_pt=0.75)

    el = _sub(root, _cs("floor"))
    _add_refs(el, ink)

    # 12. gridlineMajor & gridlineMinor (subtle hairline horizontal gridlines)
    for tag in ("gridlineMajor", "gridlineMinor"):
        el = _sub(root, _cs(tag))
        _add_refs(el, ink)
        _add_line(_sub(el, _cs("spPr")), grid, width_pt=0.5)

    # 13. hiLoLine & leaderLine
    for tag in ("hiLoLine", "leaderLine"):
        el = _sub(root, _cs(tag))
        _add_refs(el, ink)
        _add_line(_sub(el, _cs("spPr")), muted, width_pt=0.75)

    # 14. legend
    el = _sub(root, _cs("legend"))
    _add_refs(el, muted)
    _add_def_rpr(el, sz_leg)

    # 15. plotArea & plotArea3D
    for tag in ("plotArea", "plotArea3D"):
        el = _sub(root, _cs(tag), mods="allowNoFillOverride allowNoLineOverride")
        _add_refs(el, ink)

    # 16. seriesAxis & seriesLine (waterfall connector lines)
    el = _sub(root, _cs("seriesAxis"))
    _add_refs(el, muted)
    _add_line(_sub(el, _cs("spPr")), grid, width_pt=0.75)
    _add_def_rpr(el, sz_axis)

    el = _sub(root, _cs("seriesLine"))
    _add_refs(el, ink)
    _add_line(_sub(el, _cs("spPr")), "CBD5E1", width_pt=0.75)

    # 17. title, trendline, trendlineLabel, upBar, valueAxis, wall
    el = _sub(root, _cs("title"))
    _add_refs(el, ink)
    _add_def_rpr(el, sz_title)

    el = _sub(root, _cs("trendline"))
    _add_refs(el, ink, auto_ln=True)
    ln = _sub(_sub(el, _cs("spPr")), _a("ln"), w="19050", cap="rnd")
    _sub(_sub(ln, _a("solidFill")), _a("schemeClr"), val="phClr")
    _sub(ln, _a("prstDash"), val="sysDash")

    el = _sub(root, _cs("trendlineLabel"))
    _add_refs(el, muted)
    _add_def_rpr(el, sz_lbl)

    el = _sub(root, _cs("upBar"))
    _add_refs(el, ink)
    _add_solid_fill(_sub(el, _cs("spPr")), theme.positive)

    el = _sub(root, _cs("valueAxis"))
    _add_refs(el, muted)
    _add_def_rpr(el, sz_axis)

    el = _sub(root, _cs("wall"))
    _add_refs(el, ink)

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _resolve_waterfall_totals(raw_vals: Sequence[Optional[float]], total_indices: Optional[Sequence[int]], preset: Optional[str]) -> List[int]:
    n = len(raw_vals)
    if total_indices is not None:
        resolved = []
        for ti in total_indices:
            idx = n + int(ti) if int(ti) < 0 else int(ti)
            if 0 <= idx < n and idx not in resolved:
                resolved.append(idx)
        return sorted(resolved)
    out: List[int] = []
    if n >= 1:
        preset_cfg = BRIDGE_PRESETS.get(preset or "", {})
        if preset_cfg.get("first_total", True):
            out.append(0)
        if n > 2:
            nums = [float(v or 0.0) for v in raw_vals]
            if preset_cfg.get("last_total", False) or abs(sum(nums[:-1]) - nums[-1]) < 1e-4:
                out.append(n - 1)
    return sorted(set(out))


def _resolve_cx_show_data_labels(el_cfg: Dict[str, Any], default: bool = True) -> bool:
    for key in ("data_labels", "show_data_labels"):
        if key in el_cfg and el_cfg[key] is not None:
            raw = el_cfg[key]
            if isinstance(raw, dict):
                if "show" in raw:
                    return bool(raw["show"])
                if "enabled" in raw:
                    return bool(raw["enabled"])
                return True
            return bool(raw)
    return default


def _series_cx_show_data_labels(series_dict: Dict[str, Any], chart_default: bool) -> bool:
    for key in ("data_labels", "show_data_labels"):
        if key in series_dict and series_dict[key] is not None:
            raw = series_dict[key]
            if isinstance(raw, dict):
                if "show" in raw:
                    return bool(raw["show"])
                if "enabled" in raw:
                    return bool(raw["enabled"])
                return True
            return bool(raw)
    return chart_default


def build_chartex_xml(
    *,
    chart_type: str,
    categories: Sequence[str],
    series: Sequence[Dict[str, Any]],
    coord_map: Dict[str, Any],
    theme: ChartTheme,
    host: str = "word",
    title: Optional[str] = None,
    subtitle: Optional[str] = None,
    number_format: Optional[str] = None,
    elements: Optional[Dict[str, Any]] = None,
    axes: Optional[Dict[str, Any]] = None,
    style: Optional[Dict[str, Any]] = None,
    filters: Optional[Dict[str, Any]] = None,
    options: Optional[Dict[str, Any]] = None,
    hierarchy_levels: Optional[Sequence[Sequence[str]]] = None,
    external_rid: str = "rId1",
    language: Optional[str] = None,
) -> bytes:
    """Build a complete, Office 365 for Mac compatible <cx:chartSpace> XML document."""
    el_cfg = dict(elements or {})
    ax_cfg = dict(axes or {})
    fl_cfg = dict(filters or {})
    opt_cfg = dict(options or {})
    typo = typography_scale(host)

    hidden_cat = {str(x).strip().lower() for x in (fl_cfg.get("hide_categories") or [])}
    hidden_ser = {str(x).strip().lower() for x in (fl_cfg.get("hide_series") or [])}
    cat_indices = [i for i, c in enumerate(categories) if str(c).strip().lower() not in hidden_cat] if categories else []
    vis_cats = [str(categories[i]) for i in cat_indices] if categories else []
    vis_pairs = [
        (i, s)
        for i, s in enumerate(series)
        if str(s.get("name", "")).strip().lower() not in hidden_ser and str(i) not in hidden_ser
    ]
    if not vis_pairs:
        raise ValueError("Chart filter hid all series; at least 1 series must remain visible.")

    is_waterfall = chart_type in ("waterfall", "revenue_bridge", "ebitda_bridge", "cashflow_waterfall", "capex_breakdown")
    preset_cfg = BRIDGE_PRESETS.get(chart_type, {})
    eff_fmt = number_format or preset_cfg.get("default_format") or "#,##0"

    root = etree.Element(_cx("chartSpace"), nsmap=CX_NSMAP)
    chart_data = _sub(root, _cx("chartData"))
    _sub(chart_data, _cx("externalData"), **{_r("id"): external_rid, _cx("autoUpdate"): "0"})

    cat_ref = coord_map.get("cat_ref", "Sheet1!$A$2:$A$2")
    ser_refs = coord_map.get("series") or []

    def _slice(vals: Sequence[Any]) -> List[Optional[float]]:
        if not cat_indices or len(vals) != len(categories):
            return [float(v) if v is not None else None for v in vals]
        return [float(vals[i]) if vals[i] is not None else None for i in cat_indices]

    # Populate <cx:data id="..."> blocks referenced by each series
    for s_pos, (orig_i, s) in enumerate(vis_pairs):
        d_el = _sub(chart_data, _cx("data"), id=str(s_pos))
        vals = _slice(s.get("values") or [])
        sref = ser_refs[orig_i] if orig_i < len(ser_refs) else {"val_ref": "Sheet1!$B$2:$B$2"}

        if chart_type != "histogram":
            sdim = _sub(d_el, _cx("strDim"), type="cat")
            f_cat = _sub(sdim, _cx("f"))
            f_cat.text = cat_ref
            if hierarchy_levels:
                # Multi-level hierarchy for Treemap / Sunburst (innermost level first in OOXML chartEx)
                for lvl_seq in reversed(list(hierarchy_levels)):
                    lvl_vals = [str(lvl_seq[i]) if i < len(lvl_seq) else "" for i in (cat_indices or range(len(lvl_seq)))]
                    lvl = _sub(sdim, _cx("lvl"), ptCount=str(len(lvl_vals)))
                    for p_i, txt in enumerate(lvl_vals):
                        pt = _sub(lvl, _cx("pt"), idx=str(p_i))
                        pt.text = txt
            else:
                lvl = _sub(sdim, _cx("lvl"), ptCount=str(len(vis_cats)))
                for p_i, txt in enumerate(vis_cats):
                    pt = _sub(lvl, _cx("pt"), idx=str(p_i))
                    pt.text = str(txt)

        ndim_type = "size" if chart_type in ("treemap", "sunburst") else "val"
        ndim = _sub(d_el, _cx("numDim"), type=ndim_type)
        f_val = _sub(ndim, _cx("f"))
        f_val.text = sref["val_ref"]
        nlvl = _sub(ndim, _cx("lvl"), ptCount=str(len(vals)), formatCode=str(s.get("number_format") or eff_fmt))
        for p_i, v in enumerate(vals):
            if v is None:
                continue
            pt = _sub(nlvl, _cx("pt"), idx=str(p_i))
            pt.text = repr(float(v))

    show_leg = el_cfg.get("show_legend")
    if show_leg is None:
        show_leg = is_waterfall or chart_type == "sunburst" or len(vis_pairs) > 1
    pos_map = {"top": "t", "bottom": "b", "left": "l", "right": "r", "t": "t", "b": "b", "l": "l", "r": "r"}
    leg_pos = pos_map.get(str(el_cfg.get("legend_position") or "b").strip().lower(), "b")

    chart = _sub(root, _cx("chart"))
    if title or subtitle:
        # Office 365 places title(pos="t", align="min") and legend(pos="t", align="ctr") on the same top row;
        # center title only when an explicit top legend is active so they stack cleanly without colliding.
        title_align = "ctr" if (show_leg and leg_pos == "t") else "min"
        p_align = "ctr" if title_align == "ctr" else "l"
        t_el = _sub(chart, _cx("title"), pos="t", align=title_align, overlay="0")
        tx = _sub(t_el, _cx("tx"))
        rich = _sub(tx, _cx("rich"))
        _sub(rich, _a("bodyPr"), wrap="square")
        _sub(rich, _a("lstStyle"))
        if title:
            p1 = _sub(rich, _a("p"))
            _sub(p1, _a("pPr"), algn=p_align)
            r1 = _sub(p1, _a("r"))
            _set_run_props(_sub(r1, _a("rPr")), typo["title"], theme.font_family, theme.ink, bold=True)
            _sub(r1, _a("t")).text = str(title)
        if subtitle:
            p2 = _sub(rich, _a("p"))
            _sub(p2, _a("pPr"), algn=p_align)
            r2 = _sub(p2, _a("r"))
            _set_run_props(_sub(r2, _a("rPr")), typo["subtitle"], theme.font_family, theme.muted_ink, bold=False)
            _sub(r2, _a("t")).text = str(subtitle)

    plot_area = _sub(chart, _cx("plotArea"))
    region = _sub(plot_area, _cx("plotAreaRegion"))

    layout_map = {
        "waterfall": "waterfall",
        "revenue_bridge": "waterfall",
        "ebitda_bridge": "waterfall",
        "cashflow_waterfall": "waterfall",
        "capex_breakdown": "waterfall",
        "funnel": "funnel",
        "treemap": "treemap",
        "sunburst": "sunburst",
        "histogram": "clusteredColumn",
        "box_whisker": "boxWhisker",
        "pareto": "clusteredColumn",
    }
    layout_id = layout_map[chart_type]
    show_dlbls = _resolve_cx_show_data_labels(el_cfg, chart_type not in ("box_whisker",))

    for s_pos, (orig_i, s) in enumerate(vis_pairs):
        ser_guid = "{" + str(uuid.uuid4()).upper() + "}"
        ser = _sub(region, _cx("series"), layoutId=layout_id, uniqueId=ser_guid)
        tx = _sub(ser, _cx("tx"))
        tx_d = _sub(tx, _cx("txData"))
        sref = ser_refs[orig_i] if orig_i < len(ser_refs) else {"name_ref": "Sheet1!$B$1"}
        _sub(tx_d, _cx("f")).text = sref["name_ref"]
        _sub(tx_d, _cx("v")).text = str(s.get("name") or f"Series {s_pos + 1}")

        vals = _slice(s.get("values") or [])
        totals: List[int] = []
        if is_waterfall:
            totals = _resolve_waterfall_totals(vals, opt_cfg.get("total_indices"), chart_type)
            total_set = set(totals)
            for p_i, pv in enumerate(vals):
                dpt = _sub(ser, _cx("dataPt"), idx=str(p_i))
                psp = _sub(dpt, _cx("spPr"))
                if p_i in total_set:
                    _add_solid_fill(psp, theme.total)
                elif (pv or 0.0) >= 0:
                    _add_solid_fill(psp, theme.positive)
                else:
                    _add_solid_fill(psp, theme.negative)
                ln = _sub(psp, _a("ln"))
                _sub(ln, _a("noFill"))
        elif chart_type == "funnel":
            for p_i in range(len(vals)):
                dpt = _sub(ser, _cx("dataPt"), idx=str(p_i))
                psp = _sub(dpt, _cx("spPr"))
                _add_solid_fill(psp, theme.series[min(p_i, len(theme.series) - 1)])
                ln = _sub(psp, _a("ln"))
                _sub(ln, _a("noFill"))

        use_light_lbl = _use_light_inner_labels(chart_type, theme, opt_cfg.get("parent_label_layout"))
        if _series_cx_show_data_labels(s, show_dlbls):
            dl_attrs: Dict[str, str] = {}
            if is_waterfall or chart_type in ("histogram", "pareto"):
                dl_attrs["pos"] = "outEnd"
            dl = _sub(ser, _cx("dataLabels"), **dl_attrs)
            _sub(dl, _cx("numFmt"), formatCode=str(s.get("number_format") or eff_fmt), sourceLinked="0")
            _add_cx_txpr(
                dl,
                typo["label"],
                theme.font_family,
                "FFFFFF" if use_light_lbl else theme.ink,
                bold=(is_waterfall or use_light_lbl),
            )
            _sub(
                dl,
                _cx("visibility"),
                seriesName="0",
                categoryName="1" if chart_type in ("treemap", "sunburst") else "0",
                value="1",
            )

        _sub(ser, _cx("dataId"), val=str(s_pos))
        lpr = _sub(ser, _cx("layoutPr"))
        if is_waterfall:
            if opt_cfg.get("connector_lines") is False:
                _sub(lpr, _cx("visibility"), connectorLines="0")
            if totals:
                subs = _sub(lpr, _cx("subtotals"))
                for t_idx in totals:
                    _sub(subs, _cx("idx"), val=str(t_idx))
        elif chart_type == "treemap":
            _sub(lpr, _cx("parentLabelLayout"), val=_normalize_parent_label_layout(opt_cfg.get("parent_label_layout")))
        elif chart_type == "histogram":
            bin_el = _sub(lpr, _cx("binning"), intervalClosed="r")
            if opt_cfg.get("bin_size") is not None:
                bs = float(opt_cfg["bin_size"])
                if not (math.isfinite(bs) and bs > 0):
                    raise ValueError(f"histogram bin_size must be a finite positive number, got {opt_cfg['bin_size']!r}.")
                _sub(bin_el, _cx("binSize"), val=str(bs))
            elif opt_cfg.get("bin_count") is not None:
                _sub(bin_el, _cx("binCount"), val=str(max(2, int(opt_cfg["bin_count"]))))
        elif chart_type == "box_whisker":
            _sub(lpr, _cx("visibility"), meanLine="0", meanMarker="1", nonoutliers="0", outliers="1")
            _sub(lpr, _cx("statistics"), quartileMethod=_normalize_quartile_method(opt_cfg.get("quartile_method")))
        elif chart_type == "pareto":
            _sub(lpr, _cx("aggregation"))
            _sub(ser, _cx("axisId"), val="1")

    # Pareto cumulative percentage overlay series (real Office 365 requires ownerIdx="0" + axisId val="2")
    if chart_type == "pareto":
        p_guid = "{" + str(uuid.uuid4()).upper() + "}"
        p_ser = _sub(region, _cx("series"), layoutId="paretoLine", ownerIdx="0", uniqueId=p_guid)
        _sub(p_ser, _cx("dataId"), val="0")
        _sub(p_ser, _cx("axisId"), val="2")

    # Axes for chartEx types that use axes (styled via companion style*.xml; number format inherited from numDim/lvl)
    if chart_type in ("waterfall", "revenue_bridge", "ebitda_bridge", "cashflow_waterfall", "capex_breakdown", "histogram", "box_whisker", "pareto"):
        x_cfg = dict(ax_cfg.get("x") or ax_cfg.get("category") or {})
        y_cfg = dict(ax_cfg.get("y") or ax_cfg.get("primary_y") or {})

        ax0_attrs: Dict[str, str] = {"id": "0"}
        if x_cfg.get("hidden"):
            ax0_attrs["hidden"] = "1"
        ax0 = _sub(plot_area, _cx("axis"), **ax0_attrs)
        _sub(ax0, _cx("catScaling"), gapWidth="0" if chart_type == "histogram" else "0.5")
        if x_cfg.get("title"):
            at0 = _sub(ax0, _cx("title"))
            _sub(_sub(_sub(at0, _cx("tx")), _cx("txData")), _cx("v")).text = str(x_cfg["title"])
        _sub(ax0, _cx("tickLabels"))

        ax1_attrs: Dict[str, str] = {"id": "1"}
        if y_cfg.get("hidden"):
            ax1_attrs["hidden"] = "1"
        ax1 = _sub(plot_area, _cx("axis"), **ax1_attrs)
        vs_attr: Dict[str, str] = {}
        if y_cfg.get("min") is not None:
            vs_attr["min"] = str(float(y_cfg["min"]))
        if y_cfg.get("max") is not None:
            vs_attr["max"] = str(float(y_cfg["max"]))
        if y_cfg.get("major_unit") is not None:
            vs_attr["majorUnit"] = str(float(y_cfg["major_unit"]))
        _sub(ax1, _cx("valScaling"), **vs_attr)
        if y_cfg.get("title"):
            at1 = _sub(ax1, _cx("title"))
            _sub(_sub(_sub(at1, _cx("tx")), _cx("txData")), _cx("v")).text = str(y_cfg["title"])
        if el_cfg.get("show_gridlines", True):
            _sub(ax1, _cx("majorGridlines"))
        _sub(ax1, _cx("tickLabels"))

        if chart_type == "pareto":
            ax2 = _sub(plot_area, _cx("axis"), id="2")
            _sub(ax2, _cx("valScaling"), min="0", max="1")
            _sub(ax2, _cx("units"), unit="percentage")
            _sub(ax2, _cx("tickLabels"))

    # Legend (styled via companion style*.xml; defaults to bottom to keep left-aligned executive titles collision-free)
    if show_leg:
        _sub(chart, _cx("legend"), pos=leg_pos, align="ctr", overlay="0")

    # Note: Do NOT emit custom <cx:extLst> elements inside <cx:chartSpace> — Office 365 rejects unknown
    # chartEx extensions. Host adapters store metadata on <p:cNvPr descr> / <wp:docPr descr> instead.
    eff_lang = str(language or "en-US").strip() or "en-US"
    if eff_lang != "en-US":
        for node in root.iter():
            if node.get("lang") == "en-US":
                node.set("lang", eff_lang)

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
