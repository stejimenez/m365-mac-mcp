"""Schema-valid ECMA-376 <c:chartSpace> builder and executive styling engine."""

from __future__ import annotations

from typing import Any, Dict, List, Optional, Sequence, Tuple
from lxml import etree

from utils.ooxml_preserve import parse_xml_safe

from charts.design_system import (
    ChartTheme,
    normalize_hex,
    pick_contrast_text,
    resolve_series_colors,
    typography_scale,
)
from charts.excel_source import META_EXT_URI, META_NS, decode_chart_metadata, encode_chart_metadata

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

NSMAP = {"c": C_NS, "a": A_NS, "r": R_NS}


def _c(tag: str) -> str:
    return f"{{{C_NS}}}{tag}"


def _a(tag: str) -> str:
    return f"{{{A_NS}}}{tag}"


def _r(tag: str) -> str:
    return f"{{{R_NS}}}{tag}"


def _sub(parent: etree._Element, tag: str, **attrib: str) -> etree._Element:
    el = etree.SubElement(parent, tag)
    for k, v in attrib.items():
        el.set(k, str(v))
    return el


def _set_run_props(r_pr: etree._Element, size_pt: float, font: str, hex_color: str, bold: bool = False, italic: bool = False) -> None:
    r_pr.set("lang", "en-US")
    r_pr.set("sz", str(int(round(size_pt * 100))))
    r_pr.set("b", "1" if bold else "0")
    if italic:
        r_pr.set("i", "1")
    sf = _sub(r_pr, _a("solidFill"))
    _sub(sf, _a("srgbClr"), val=normalize_hex(hex_color))
    _sub(r_pr, _a("latin"), typeface=font)
    _sub(r_pr, _a("cs"), typeface=font)


def _add_txpr(parent: etree._Element, size_pt: float, font: str, hex_color: str, bold: bool = False, italic: bool = False) -> None:
    tx_pr = _sub(parent, _c("txPr"))
    _sub(tx_pr, _a("bodyPr"), rot="0", spcFirstLastPara="1", vertOverflow="ellipsis", vert="horz", wrap="square", anchor="ctr", anchorCtr="1")
    _sub(tx_pr, _a("lstStyle"))
    p = _sub(tx_pr, _a("p"))
    p_pr = _sub(p, _a("pPr"))
    def_rpr = _sub(p_pr, _a("defRPr"))
    _set_run_props(def_rpr, size_pt, font, hex_color, bold=bold, italic=italic)
    _sub(p, _a("endParaRPr"), lang="en-US")


def _add_rich_title(parent: etree._Element, title: Optional[str], subtitle: Optional[str], theme: ChartTheme, typo: Dict[str, float]) -> None:
    if not title and not subtitle:
        return
    t_el = _sub(parent, _c("title"))
    tx = _sub(t_el, _c("tx"))
    rich = _sub(tx, _c("rich"))
    _sub(rich, _a("bodyPr"), wrap="square", lIns="0", tIns="0", rIns="0", bIns="38100")
    _sub(rich, _a("lstStyle"))
    if title:
        p1 = _sub(rich, _a("p"))
        _sub(p1, _a("pPr"), algn="l")
        r1 = _sub(p1, _a("r"))
        r1_pr = _sub(r1, _a("rPr"))
        _set_run_props(r1_pr, typo["title"], theme.font_family, theme.ink, bold=True)
        t1 = _sub(r1, _a("t"))
        t1.text = str(title)
    if subtitle:
        p2 = _sub(rich, _a("p"))
        p2_pr = _sub(p2, _a("pPr"), algn="l")
        spc_bef = _sub(p2_pr, _a("spcBef"))
        _sub(spc_bef, _a("spcPts"), val="200")
        r2 = _sub(p2, _a("r"))
        r2_pr = _sub(r2, _a("rPr"))
        _set_run_props(r2_pr, typo["subtitle"], theme.font_family, theme.muted_ink, bold=False)
        t2 = _sub(r2, _a("t"))
        t2.text = str(subtitle)
    _sub(t_el, _c("layout"))
    _sub(t_el, _c("overlay"), val="0")


def _add_axis_title(parent: etree._Element, text: str, theme: ChartTheme, typo: Dict[str, float]) -> None:
    t_el = _sub(parent, _c("title"))
    tx = _sub(t_el, _c("tx"))
    rich = _sub(tx, _c("rich"))
    _sub(rich, _a("bodyPr"))
    _sub(rich, _a("lstStyle"))
    p = _sub(rich, _a("p"))
    r = _sub(p, _a("r"))
    r_pr = _sub(r, _a("rPr"))
    _set_run_props(r_pr, typo["axis"], theme.font_family, theme.muted_ink, bold=True)
    t = _sub(r, _a("t"))
    t.text = str(text)
    _sub(t_el, _c("layout"))
    _sub(t_el, _c("overlay"), val="0")


def _add_str_ref(parent: etree._Element, tag: str, formula: str, values: Sequence[str]) -> None:
    container = _sub(parent, _c(tag))
    sref = _sub(container, _c("strRef"))
    f_el = _sub(sref, _c("f"))
    f_el.text = formula
    cache = _sub(sref, _c("strCache"))
    _sub(cache, _c("ptCount"), val=str(len(values)))
    for i, val in enumerate(values):
        pt = _sub(cache, _c("pt"), idx=str(i))
        v = _sub(pt, _c("v"))
        v.text = str(val)


def _add_num_ref(parent: etree._Element, tag: str, formula: str, values: Sequence[Optional[float]], num_fmt: Optional[str] = None) -> None:
    container = _sub(parent, _c(tag))
    nref = _sub(container, _c("numRef"))
    f_el = _sub(nref, _c("f"))
    f_el.text = formula
    cache = _sub(nref, _c("numCache"))
    if num_fmt:
        fc = _sub(cache, _c("formatCode"))
        fc.text = str(num_fmt)
    _sub(cache, _c("ptCount"), val=str(len(values)))
    for i, val in enumerate(values):
        if val is None:
            continue
        pt = _sub(cache, _c("pt"), idx=str(i))
        v = _sub(pt, _c("v"))
        v.text = repr(float(val))


def _add_series_tx(ser: etree._Element, formula: str, name: str) -> None:
    tx = _sub(ser, _c("tx"))
    sref = _sub(tx, _c("strRef"))
    f_el = _sub(sref, _c("f"))
    f_el.text = formula
    cache = _sub(sref, _c("strCache"))
    _sub(cache, _c("ptCount"), val="1")
    pt = _sub(cache, _c("pt"), idx="0")
    v = _sub(pt, _c("v"))
    v.text = str(name)


def _add_solid_fill(sp_pr: etree._Element, hex_color: str, alpha_pct: Optional[int] = None) -> None:
    sf = _sub(sp_pr, _a("solidFill"))
    clr = _sub(sf, _a("srgbClr"), val=normalize_hex(hex_color))
    if alpha_pct is not None and 0 < alpha_pct < 100:
        _sub(clr, _a("alpha"), val=str(int(alpha_pct * 1000)))


def _add_line_sppr(sp_pr: etree._Element, hex_color: str, width_pt: float = 2.25, dash: Optional[str] = None) -> None:
    ln = _sub(sp_pr, _a("ln"), w=str(int(round(width_pt * 12700))), cap="rnd")
    _add_solid_fill(ln, hex_color)
    if dash:
        _sub(ln, _a("prstDash"), val=dash)


def _add_data_labels(
    parent: etree._Element,
    *,
    show_val: bool,
    show_pct: bool = False,
    show_cat: bool = False,
    show_ser: bool = False,
    num_fmt: Optional[str] = None,
    position: Optional[str] = None,
    theme: ChartTheme,
    typo: Dict[str, float],
    text_color: Optional[str] = None,
    bold: bool = False,
    only_last_idx: Optional[int] = None,
    total_pts: int = 0,
) -> None:
    dlbls = _sub(parent, _c("dLbls"))
    if only_last_idx is not None and total_pts > 1:
        # Hide all points except the last point for clean direct end-of-line labels
        for pt_i in range(total_pts):
            if pt_i == only_last_idx:
                continue
            dl = _sub(dlbls, _c("dLbl"))
            _sub(dl, _c("idx"), val=str(pt_i))
            _sub(dl, _c("delete"), val="1")
    if num_fmt:
        _sub(dlbls, _c("numFmt"), formatCode=str(num_fmt), sourceLinked="0")
    _add_txpr(dlbls, typo["label"], theme.font_family, text_color or theme.ink, bold=bold)
    if position:
        _sub(dlbls, _c("dLblPos"), val=position)
    _sub(dlbls, _c("showLegendKey"), val="0")
    _sub(dlbls, _c("showVal"), val="1" if show_val else "0")
    _sub(dlbls, _c("showCatName"), val="1" if show_cat else "0")
    _sub(dlbls, _c("showSerName"), val="1" if show_ser else "0")
    _sub(dlbls, _c("showPercent"), val="1" if show_pct else "0")
    _sub(dlbls, _c("showBubbleSize"), val="0")
    if show_cat or show_ser:
        sep = _sub(dlbls, _c("separator"))
        sep.text = " · "


def _add_trendline(ser: etree._Element, cfg: Dict[str, Any], color: str) -> None:
    tl = _sub(ser, _c("trendline"))
    sp = _sub(tl, _c("spPr"))
    _add_line_sppr(sp, color, width_pt=1.25, dash="dash")
    t_type = str(cfg.get("type", "linear")).strip()
    valid = {"linear", "exp", "log", "movingAvg", "poly", "power"}
    _sub(tl, _c("trendlineType"), val=t_type if t_type in valid else "linear")
    if t_type == "poly":
        _sub(tl, _c("order"), val=str(max(2, min(6, int(cfg.get("order", 2))))))
    if t_type == "movingAvg":
        _sub(tl, _c("period"), val=str(max(2, int(cfg.get("period", 2)))))
    _sub(tl, _c("dispRSqr"), val="1" if cfg.get("show_r_squared", False) else "0")
    _sub(tl, _c("dispEq"), val="1" if cfg.get("show_equation", False) else "0")


def _add_error_bars(ser: etree._Element, cfg: Dict[str, Any], theme: ChartTheme) -> None:
    eb = _sub(ser, _c("errBars"))
    _sub(eb, _c("errDir"), val=str(cfg.get("direction", "y")))
    _sub(eb, _c("errBarType"), val=str(cfg.get("bar_type", "both")))
    val_type = str(cfg.get("type", "percentage"))
    _sub(eb, _c("errValType"), val=val_type if val_type in {"fixedVal", "percentage", "stdDev", "stdErr"} else "percentage")
    _sub(eb, _c("noEndCap"), val="0")
    if "value" in cfg and cfg["value"] is not None:
        _sub(eb, _c("val"), val=str(float(cfg["value"])))
    sp = _sub(eb, _c("spPr"))
    _add_line_sppr(sp, theme.muted_ink, width_pt=0.9)


def _add_cat_ax(
    plot_area: etree._Element,
    ax_id: str,
    cross_ax_id: str,
    ax_pos: str,
    *,
    theme: ChartTheme,
    typo: Dict[str, float],
    ax_cfg: Dict[str, Any],
    hide_line: bool = False,
) -> None:
    ax = _sub(plot_area, _c("catAx"))
    _sub(ax, _c("axId"), val=ax_id)
    sc = _sub(ax, _c("scaling"))
    _sub(sc, _c("orientation"), val="maxMin" if ax_cfg.get("reverse_order") else "minMax")
    _sub(ax, _c("delete"), val="1" if ax_cfg.get("hidden") else "0")
    _sub(ax, _c("axPos"), val=ax_pos)
    if ax_cfg.get("title"):
        _add_axis_title(ax, str(ax_cfg["title"]), theme, typo)
    _sub(ax, _c("majorTickMark"), val="none")
    _sub(ax, _c("minorTickMark"), val="none")
    _sub(ax, _c("tickLblPos"), val=str(ax_cfg.get("tick_label_pos", "low")))
    sp = _sub(ax, _c("spPr"))
    if hide_line:
        ln = _sub(sp, _a("ln"))
        _sub(ln, _a("noFill"))
    else:
        _add_line_sppr(sp, theme.axis_line, width_pt=0.75)
    _add_txpr(ax, typo["axis"], theme.font_family, theme.muted_ink)
    _sub(ax, _c("crossAx"), val=cross_ax_id)
    _sub(ax, _c("crosses"), val="autoZero")
    _sub(ax, _c("auto"), val="1")
    _sub(ax, _c("lblAlgn"), val="ctr")
    _sub(ax, _c("lblOffset"), val="100")


def _add_val_ax(
    plot_area: etree._Element,
    ax_id: str,
    cross_ax_id: str,
    ax_pos: str,
    *,
    theme: ChartTheme,
    typo: Dict[str, float],
    ax_cfg: Dict[str, Any],
    show_major_grid: bool,
    show_minor_grid: bool = False,
    num_fmt: Optional[str] = None,
    crosses: str = "autoZero",
) -> None:
    ax = _sub(plot_area, _c("valAx"))
    _sub(ax, _c("axId"), val=ax_id)
    sc = _sub(ax, _c("scaling"))
    if ax_cfg.get("log_base"):
        _sub(sc, _c("logBase"), val=str(float(ax_cfg["log_base"])))
    _sub(sc, _c("orientation"), val="maxMin" if ax_cfg.get("reverse_order") else "minMax")
    if ax_cfg.get("max") is not None:
        _sub(sc, _c("max"), val=str(float(ax_cfg["max"])))
    if ax_cfg.get("min") is not None:
        _sub(sc, _c("min"), val=str(float(ax_cfg["min"])))
    _sub(ax, _c("delete"), val="1" if ax_cfg.get("hidden") else "0")
    _sub(ax, _c("axPos"), val=ax_pos)
    if show_major_grid:
        mg = _sub(ax, _c("majorGridlines"))
        sp_g = _sub(mg, _c("spPr"))
        _add_line_sppr(sp_g, theme.gridline, width_pt=0.5)
    if show_minor_grid:
        mng = _sub(ax, _c("minorGridlines"))
        sp_mg = _sub(mng, _c("spPr"))
        _add_line_sppr(sp_mg, theme.gridline, width_pt=0.35, dash="dot")
    if ax_cfg.get("title"):
        _add_axis_title(ax, str(ax_cfg["title"]), theme, typo)
    eff_fmt = ax_cfg.get("number_format") or num_fmt
    if eff_fmt:
        _sub(ax, _c("numFmt"), formatCode=str(eff_fmt), sourceLinked="0")
    _sub(ax, _c("majorTickMark"), val="none")
    _sub(ax, _c("minorTickMark"), val="none")
    _sub(ax, _c("tickLblPos"), val=str(ax_cfg.get("tick_label_pos", "nextTo")))
    sp_ax = _sub(ax, _c("spPr"))
    ln_ax = _sub(sp_ax, _a("ln"))
    _sub(ln_ax, _a("noFill"))
    _add_txpr(ax, typo["axis"], theme.font_family, theme.muted_ink)
    _sub(ax, _c("crossAx"), val=cross_ax_id)
    _sub(ax, _c("crosses"), val=crosses)
    _sub(ax, _c("crossBetween"), val="between")
    if ax_cfg.get("major_unit") is not None:
        _sub(ax, _c("majorUnit"), val=str(float(ax_cfg["major_unit"])))
    if ax_cfg.get("minor_unit") is not None:
        _sub(ax, _c("minorUnit"), val=str(float(ax_cfg["minor_unit"])))
    disp_u = str(ax_cfg.get("display_units") or "").strip().lower()
    unit_map = {"hundreds": "hundreds", "thousands": "thousands", "millions": "millions", "billions": "billions", "trillions": "trillions"}
    if disp_u in unit_map:
        du = _sub(ax, _c("dispUnits"))
        _sub(du, _c("builtInUnit"), val=unit_map[disp_u])


def _append_meta_ext(chart_space: etree._Element, metadata: Dict[str, Any]) -> None:
    ext_lst = _sub(chart_space, _c("extLst"))
    ext = _sub(ext_lst, _c("ext"), uri=META_EXT_URI)
    m_el = etree.SubElement(ext, f"{{{META_NS}}}meta")
    m_el.text = encode_chart_metadata(metadata)


def read_meta_from_xml(xml_bytes: bytes) -> Dict[str, Any]:
    """Extract embedded M365 MCP JSON metadata from a classic or chartEx XML payload."""
    try:
        root = parse_xml_safe(xml_bytes)
    except etree.XMLSyntaxError:
        return {}
    node = root.find(f".//{{{META_NS}}}meta")
    if node is not None and node.text:
        return decode_chart_metadata(node.text)
    return {}


def _resolve_show_data_labels(el_cfg: Dict[str, Any], default: bool = True) -> bool:
    """Resolve global data-label visibility from elements['data_labels'] or elements['show_data_labels']."""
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


def _series_show_data_labels(series_dict: Dict[str, Any], chart_default: bool) -> bool:
    """Resolve per-series data_labels override (falls back to chart-level default)."""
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


def build_classic_chart_xml(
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
    secondary_number_format: Optional[str] = None,
    elements: Optional[Dict[str, Any]] = None,
    axes: Optional[Dict[str, Any]] = None,
    style: Optional[Dict[str, Any]] = None,
    filters: Optional[Dict[str, Any]] = None,
    options: Optional[Dict[str, Any]] = None,
    external_rid: str = "rId1",
    metadata: Optional[Dict[str, Any]] = None,
    language: Optional[str] = None,
) -> bytes:
    """Build a complete, schema-valid, designer-styled ECMA-376 <c:chartSpace> XML document."""
    el_cfg = dict(elements or {})
    ax_cfg = dict(axes or {})
    st_cfg = dict(style or {})
    fl_cfg = dict(filters or {})
    opt_cfg = dict(options or {})
    typo = typography_scale(host)

    # Apply non-destructive filters (hide/reorder series & hide categories) on view slice
    hidden_ser = {str(x).strip().lower() for x in (fl_cfg.get("hide_series") or [])}
    hidden_cat = {str(x).strip().lower() for x in (fl_cfg.get("hide_categories") or [])}
    cat_indices = [i for i, c in enumerate(categories) if str(c).strip().lower() not in hidden_cat] if categories else []
    vis_cats = [str(categories[i]) for i in cat_indices] if categories else []

    ser_indexed = list(enumerate(series))
    if fl_cfg.get("series_order"):
        order_names = [str(n).strip().lower() for n in fl_cfg["series_order"]]
        ser_indexed.sort(key=lambda pair: order_names.index(str(pair[1].get("name", "")).strip().lower()) if str(pair[1].get("name", "")).strip().lower() in order_names else 9999)
    vis_series_pairs = [
        (orig_i, s)
        for orig_i, s in ser_indexed
        if str(s.get("name", "")).strip().lower() not in hidden_ser and str(orig_i) not in hidden_ser
    ]
    if not vis_series_pairs:
        raise ValueError("Chart filter hid all series; at least 1 series must remain visible.")

    vis_series = [s for _, s in vis_series_pairs]
    colors = resolve_series_colors(
        vis_series,
        theme,
        custom_colors=st_cfg.get("colors"),
        highlight_series=st_cfg.get("highlight_series") or fl_cfg.get("highlight_series"),
    )

    eff_lang = str(language or "en-US").strip() or "en-US"
    root = etree.Element(_c("chartSpace"), nsmap=NSMAP)
    _sub(root, _c("date1904"), val="0")
    _sub(root, _c("lang"), val=eff_lang)
    _sub(root, _c("roundedCorners"), val="1" if st_cfg.get("rounded_corners") else "0")

    chart = _sub(root, _c("chart"))
    if title or subtitle:
        _add_rich_title(chart, title, subtitle, theme, typo)
        _sub(chart, _c("autoTitleDeleted"), val="0")
    else:
        _sub(chart, _c("autoTitleDeleted"), val="1")

    plot_area = _sub(chart, _c("plotArea"))
    _sub(plot_area, _c("layout"))

    cat_ref = coord_map.get("cat_ref", "Sheet1!$A$2:$A$2")
    ser_refs = coord_map.get("series") or []

    def _slice_vals(raw_vals: Sequence[Any]) -> List[Optional[float]]:
        if not cat_indices or len(raw_vals) != len(categories):
            return [float(v) if v is not None else None for v in raw_vals]
        return [float(raw_vals[i]) if raw_vals[i] is not None else None for i in cat_indices]

    show_dlbls = _resolve_show_data_labels(el_cfg, True)
    dlbl_pct = bool(el_cfg.get("show_percent", chart_type in ("pie", "doughnut", "pie_of_pie", "bar_of_pie")))
    dlbl_cat = bool(el_cfg.get("show_category_name", chart_type in ("pie", "doughnut", "pie_of_pie", "bar_of_pie")))
    dlbl_ser = bool(el_cfg.get("show_series_name", chart_type == "slope"))
    show_major_grid = el_cfg.get("show_gridlines", chart_type not in ("slope", "pie", "doughnut", "pie_of_pie", "bar_of_pie"))
    show_minor_grid = bool(el_cfg.get("show_minor_gridlines", False))
    stroke_w = float(st_cfg.get("line_width", 2.25))
    hidden_legend_indices: set[int] = set()

    cat_ax_id = "100001"
    val_ax_id = "100002"
    val_ax2_id = "100003"
    need_cat_val_axes = False
    need_xy_axes = False
    need_secondary_val_ax = False
    is_horizontal_bar = False
    is_stacked = False

    if chart_type in ("column_clustered", "column_stacked", "column_stacked_100", "bar_clustered", "bar_stacked", "bar_stacked_100", "variance_bar", "tornado", "lollipop", "bullet_chart", "combo"):
        need_cat_val_axes = True
        is_horizontal_bar = chart_type in ("bar_clustered", "bar_stacked", "bar_stacked_100", "tornado", "bullet_chart")
        is_stacked = chart_type in ("column_stacked", "column_stacked_100", "bar_stacked", "bar_stacked_100", "tornado")
        is_pct = chart_type in ("column_stacked_100", "bar_stacked_100")

        # Partition primary bars, primary-axis lines, and secondary-axis lines for combo/lollipop/bullet
        primary_list: List[Tuple[int, int, Dict[str, Any]]] = []
        primary_line_list: List[Tuple[int, int, Dict[str, Any]]] = []
        secondary_list: List[Tuple[int, int, Dict[str, Any]]] = []
        if chart_type == "combo":
            force_single_axis = ax_cfg.get("secondary_y") is False
            any_explicit_secondary = any(
                str(s.get("axis") or "").strip().lower() == "secondary"
                for _, s in vis_series_pairs
            )
            any_explicit_primary = any(
                str(s.get("axis") or "").strip().lower() == "primary"
                for _, s in vis_series_pairs
            )
            has_secondary_hints = bool(secondary_number_format or ax_cfg.get("secondary_y_title"))
            for v_i, (orig_i, s) in enumerate(vis_series_pairs):
                ax_raw = str(s.get("axis") or "").strip().lower()
                st_raw = str(s.get("chart_type", s.get("type", "")) or "").strip().lower()
                is_line_type = st_raw in ("line", "line_markers", "line_smooth", "line_stacked")
                if ax_raw == "secondary" and not force_single_axis:
                    secondary_list.append((v_i, orig_i, s))
                elif is_line_type and (
                    ax_raw == "primary"
                    or force_single_axis
                    or (not ax_raw and any_explicit_primary and not any_explicit_secondary and not has_secondary_hints)
                ):
                    primary_line_list.append((v_i, orig_i, s))
                elif is_line_type:
                    # Backwards-compatible default: line series without explicit axis plots on secondary Y
                    secondary_list.append((v_i, orig_i, s))
                else:
                    primary_list.append((v_i, orig_i, s))
            if not secondary_list and not primary_line_list and len(primary_list) >= 2:
                last_item = primary_list.pop()
                last_ax = str(last_item[2].get("axis") or "").strip().lower()
                if last_ax == "primary" or force_single_axis:
                    primary_line_list.append(last_item)
                else:
                    secondary_list.append(last_item)
            if not primary_list or (not secondary_list and not primary_line_list):
                raise ValueError("combo chart requires at least 1 primary series and 1 line/secondary series.")
            need_secondary_val_ax = bool(secondary_list)
        else:
            primary_list = [(v_i, orig_i, s) for v_i, (orig_i, s) in enumerate(vis_series_pairs)]

        bar_el = _sub(plot_area, _c("barChart"))
        _sub(bar_el, _c("barDir"), val="bar" if is_horizontal_bar else "col")
        grp_val = "percentStacked" if is_pct else ("stacked" if is_stacked else "clustered")
        _sub(bar_el, _c("grouping"), val=grp_val)
        _sub(bar_el, _c("varyColors"), val="0")

        for v_i, orig_i, s in primary_list:
            ser = _sub(bar_el, _c("ser"))
            _sub(ser, _c("idx"), val=str(v_i))
            _sub(ser, _c("order"), val=str(v_i))
            sref = ser_refs[orig_i] if orig_i < len(ser_refs) else {"name_ref": f"Sheet1!$B$1", "val_ref": "Sheet1!$B$2:$B$2"}
            _add_series_tx(ser, sref["name_ref"], str(s.get("name") or f"Series {v_i + 1}"))
            vals = _slice_vals(s.get("values") or [])
            sp = _sub(ser, _c("spPr"))
            if s.get("hidden_offset"):
                _sub(sp, _a("noFill"))
                ln = _sub(sp, _a("ln"))
                _sub(ln, _a("noFill"))
                hidden_legend_indices.add(v_i)
            else:
                _add_solid_fill(sp, colors[v_i])
                ln = _sub(sp, _a("ln"))
                _sub(ln, _a("noFill"))
            _sub(ser, _c("invertIfNegative"), val="0")

            # Per-point semantic fills for variance_bar
            if chart_type == "variance_bar":
                for p_i, pv in enumerate(vals):
                    if pv is None:
                        continue
                    dpt = _sub(ser, _c("dPt"))
                    _sub(dpt, _c("idx"), val=str(p_i))
                    _sub(dpt, _c("bubble3D"), val="0")
                    psp = _sub(dpt, _c("spPr"))
                    _add_solid_fill(psp, theme.positive if pv >= 0 else theme.negative)

            if _series_show_data_labels(s, show_dlbls) and not s.get("hidden_offset") and chart_type != "lollipop":
                is_combo_bar = bool(primary_line_list or secondary_list)
                pos = "ctr" if is_stacked else ("inEnd" if is_combo_bar else "outEnd")
                lbl_clr = pick_contrast_text(colors[v_i]) if (is_stacked or is_combo_bar) else theme.ink
                _add_data_labels(
                    ser,
                    show_val=True,
                    num_fmt=s.get("number_format") or number_format,
                    position=pos,
                    theme=theme,
                    typo=typo,
                    text_color=lbl_clr,
                    bold=is_combo_bar,
                )
            if el_cfg.get("trendline") and v_i == 0:
                _add_trendline(ser, el_cfg["trendline"], theme.focal_accent)
            if el_cfg.get("error_bars") and v_i == 0:
                _add_error_bars(ser, el_cfg["error_bars"], theme)
            _add_str_ref(ser, "cat", cat_ref, vis_cats)
            _add_num_ref(ser, "val", sref["val_ref"], vals, s.get("number_format") or number_format)

        gap_w = "500" if chart_type == "lollipop" else ("65" if is_stacked else "80")
        _sub(bar_el, _c("gapWidth"), val=gap_w)
        if is_stacked:
            _sub(bar_el, _c("overlap"), val="100")
        elif len(primary_list) > 1:
            _sub(bar_el, _c("overlap"), val="-15")
        _sub(bar_el, _c("axId"), val=cat_ax_id)
        _sub(bar_el, _c("axId"), val=val_ax_id)

        # Lollipop top dot overlay on primary axis
        if chart_type == "lollipop":
            line_el = _sub(plot_area, _c("lineChart"))
            _sub(line_el, _c("grouping"), val="standard")
            _sub(line_el, _c("varyColors"), val="0")
            for v_i, orig_i, s in primary_list:
                ser = _sub(line_el, _c("ser"))
                idx_l = len(primary_list) + v_i
                _sub(ser, _c("idx"), val=str(idx_l))
                _sub(ser, _c("order"), val=str(idx_l))
                hidden_legend_indices.add(idx_l)
                sref = ser_refs[orig_i] if orig_i < len(ser_refs) else {"name_ref": "Sheet1!$B$1", "val_ref": "Sheet1!$B$2:$B$2"}
                _add_series_tx(ser, sref["name_ref"], str(s.get("name") or f"Series {v_i + 1}"))
                sp = _sub(ser, _c("spPr"))
                ln = _sub(sp, _a("ln"))
                _sub(ln, _a("noFill"))
                mk = _sub(ser, _c("marker"))
                _sub(mk, _c("symbol"), val="circle")
                _sub(mk, _c("size"), val="10")
                msp = _sub(mk, _c("spPr"))
                _add_solid_fill(msp, colors[v_i])
                _add_line_sppr(msp, "FFFFFF", width_pt=1.25)
                if _series_show_data_labels(s, show_dlbls):
                    _add_data_labels(ser, show_val=True, num_fmt=s.get("number_format") or number_format, position="t", theme=theme, typo=typo)
                _add_str_ref(ser, "cat", cat_ref, vis_cats)
                _add_num_ref(ser, "val", sref["val_ref"], _slice_vals(s.get("values") or []), s.get("number_format") or number_format)
            _sub(line_el, _c("axId"), val=cat_ax_id)
            _sub(line_el, _c("axId"), val=val_ax_id)

        # Line overlay(s) for combo charts: primary-axis lines share val_ax_id; secondary-axis lines use val_ax2_id
        if primary_line_list or secondary_list:
            has_explicit_colors = bool(
                st_cfg.get("colors") or st_cfg.get("highlight_series") or fl_cfg.get("highlight_series")
            )
            primary_colors = {normalize_hex(colors[v_i]) for v_i, _, _ in primary_list}
            focal_hex = normalize_hex(theme.focal_accent)
            line_pos = 0
            for group_list, target_val_ax_id, group_num_fmt in (
                (primary_line_list, val_ax_id, number_format),
                (secondary_list, val_ax2_id, secondary_number_format),
            ):
                if not group_list:
                    continue
                line_el = _sub(plot_area, _c("lineChart"))
                _sub(line_el, _c("grouping"), val="standard")
                _sub(line_el, _c("varyColors"), val="0")
                for v_i, orig_i, s in group_list:
                    line_color = (
                        colors[v_i]
                        if (has_explicit_colors or s.get("color") or line_pos > 0 or focal_hex in primary_colors)
                        else focal_hex
                    )
                    line_pos += 1
                    ser = _sub(line_el, _c("ser"))
                    _sub(ser, _c("idx"), val=str(v_i))
                    _sub(ser, _c("order"), val=str(v_i))
                    sref = ser_refs[orig_i] if orig_i < len(ser_refs) else {"name_ref": "Sheet1!$C$1", "val_ref": "Sheet1!$C$2:$C$2"}
                    _add_series_tx(ser, sref["name_ref"], str(s.get("name") or f"Series {v_i + 1}"))
                    sp = _sub(ser, _c("spPr"))
                    _add_line_sppr(sp, line_color, width_pt=stroke_w)
                    mk = _sub(ser, _c("marker"))
                    _sub(mk, _c("symbol"), val="circle")
                    _sub(mk, _c("size"), val="6")
                    msp = _sub(mk, _c("spPr"))
                    _add_solid_fill(msp, line_color)
                    _add_line_sppr(msp, "FFFFFF", width_pt=1.0)
                    if _series_show_data_labels(s, show_dlbls):
                        _add_data_labels(
                            ser,
                            show_val=True,
                            num_fmt=s.get("number_format") or group_num_fmt,
                            position="t",
                            theme=theme,
                            typo=typo,
                            text_color=line_color,
                            bold=True,
                        )
                    _add_str_ref(ser, "cat", cat_ref, vis_cats)
                    _add_num_ref(ser, "val", sref["val_ref"], _slice_vals(s.get("values") or []), s.get("number_format") or group_num_fmt)
                    _sub(ser, _c("smooth"), val="0")
                _sub(line_el, _c("axId"), val=cat_ax_id)
                _sub(line_el, _c("axId"), val=target_val_ax_id)

    elif chart_type in ("line", "line_markers", "line_smooth", "line_stacked", "line_stacked_100", "slope"):
        need_cat_val_axes = True
        line_el = _sub(plot_area, _c("lineChart"))
        grp = "percentStacked" if chart_type == "line_stacked_100" else ("stacked" if chart_type == "line_stacked" else "standard")
        _sub(line_el, _c("grouping"), val=grp)
        _sub(line_el, _c("varyColors"), val="0")
        use_markers = chart_type in ("line_markers", "slope")
        use_smooth = chart_type == "line_smooth"
        end_only = bool(el_cfg.get("end_of_line_labels", len(vis_series) > 1 and chart_type != "slope"))

        for v_i, (orig_i, s) in enumerate(vis_series_pairs):
            ser = _sub(line_el, _c("ser"))
            _sub(ser, _c("idx"), val=str(v_i))
            _sub(ser, _c("order"), val=str(v_i))
            sref = ser_refs[orig_i] if orig_i < len(ser_refs) else {"name_ref": "Sheet1!$B$1", "val_ref": "Sheet1!$B$2:$B$2"}
            _add_series_tx(ser, sref["name_ref"], str(s.get("name") or f"Series {v_i + 1}"))
            sp = _sub(ser, _c("spPr"))
            _add_line_sppr(sp, colors[v_i], width_pt=stroke_w)
            mk = _sub(ser, _c("marker"))
            _sub(mk, _c("symbol"), val="circle" if use_markers else "none")
            if use_markers:
                _sub(mk, _c("size"), val="6")
                msp = _sub(mk, _c("spPr"))
                _add_solid_fill(msp, colors[v_i])
                _add_line_sppr(msp, "FFFFFF", width_pt=1.0)
            vals = _slice_vals(s.get("values") or [])
            if _series_show_data_labels(s, show_dlbls):
                _add_data_labels(
                    ser,
                    show_val=True,
                    show_ser=dlbl_ser or end_only,
                    num_fmt=s.get("number_format") or number_format,
                    position="r" if end_only else "t",
                    theme=theme,
                    typo=typo,
                    text_color=colors[v_i],
                    bold=True,
                    only_last_idx=(len(vals) - 1) if (end_only and len(vals) > 1) else None,
                    total_pts=len(vals),
                )
            if el_cfg.get("trendline") and v_i == 0:
                _add_trendline(ser, el_cfg["trendline"], theme.focal_accent)
            if el_cfg.get("error_bars") and v_i == 0:
                _add_error_bars(ser, el_cfg["error_bars"], theme)
            _add_str_ref(ser, "cat", cat_ref, vis_cats)
            _add_num_ref(ser, "val", sref["val_ref"], vals, s.get("number_format") or number_format)
            _sub(ser, _c("smooth"), val="1" if use_smooth else "0")
        _sub(line_el, _c("axId"), val=cat_ax_id)
        _sub(line_el, _c("axId"), val=val_ax_id)

    elif chart_type in ("area", "area_stacked", "area_stacked_100"):
        need_cat_val_axes = True
        area_el = _sub(plot_area, _c("areaChart"))
        grp = "percentStacked" if chart_type == "area_stacked_100" else ("stacked" if chart_type == "area_stacked" else "standard")
        _sub(area_el, _c("grouping"), val=grp)
        _sub(area_el, _c("varyColors"), val="0")
        for v_i, (orig_i, s) in enumerate(vis_series_pairs):
            ser = _sub(area_el, _c("ser"))
            _sub(ser, _c("idx"), val=str(v_i))
            _sub(ser, _c("order"), val=str(v_i))
            sref = ser_refs[orig_i] if orig_i < len(ser_refs) else {"name_ref": "Sheet1!$B$1", "val_ref": "Sheet1!$B$2:$B$2"}
            _add_series_tx(ser, sref["name_ref"], str(s.get("name") or f"Series {v_i + 1}"))
            sp = _sub(ser, _c("spPr"))
            _add_solid_fill(sp, colors[v_i], alpha_pct=72 if grp == "standard" else 88)
            _add_line_sppr(sp, colors[v_i], width_pt=1.5)
            vals = _slice_vals(s.get("values") or [])
            if _series_show_data_labels(s, show_dlbls) and (len(vis_series) == 1 or "data_labels" in s or "show_data_labels" in s):
                _add_data_labels(ser, show_val=True, num_fmt=s.get("number_format") or number_format, theme=theme, typo=typo)
            _add_str_ref(ser, "cat", cat_ref, vis_cats)
            _add_num_ref(ser, "val", sref["val_ref"], vals, s.get("number_format") or number_format)
        _sub(area_el, _c("axId"), val=cat_ax_id)
        _sub(area_el, _c("axId"), val=val_ax_id)

    elif chart_type in ("pie", "doughnut", "pie_of_pie", "bar_of_pie"):
        tag = "pieChart" if chart_type == "pie" else ("doughnutChart" if chart_type == "doughnut" else "ofPieChart")
        p_el = _sub(plot_area, _c(tag))
        if tag == "ofPieChart":
            _sub(p_el, _c("ofPieType"), val="bar" if chart_type == "bar_of_pie" else "pie")
        _sub(p_el, _c("varyColors"), val="1")
        orig_i, s = vis_series_pairs[0]
        ser = _sub(p_el, _c("ser"))
        _sub(ser, _c("idx"), val="0")
        _sub(ser, _c("order"), val="0")
        sref = ser_refs[orig_i] if orig_i < len(ser_refs) else {"name_ref": "Sheet1!$B$1", "val_ref": "Sheet1!$B$2:$B$2"}
        _add_series_tx(ser, sref["name_ref"], str(s.get("name") or "Share"))
        vals = _slice_vals(s.get("values") or [])
        slice_colors = st_cfg.get("colors") or list(theme.series)
        for p_i in range(len(vals)):
            dpt = _sub(ser, _c("dPt"))
            _sub(dpt, _c("idx"), val=str(p_i))
            _sub(dpt, _c("bubble3D"), val="0")
            psp = _sub(dpt, _c("spPr"))
            _add_solid_fill(psp, slice_colors[p_i % len(slice_colors)])
            _add_line_sppr(psp, "FFFFFF", width_pt=1.5)
        if _series_show_data_labels(s, show_dlbls):
            _add_data_labels(
                ser,
                show_val=bool(el_cfg.get("show_values", False)),
                show_pct=dlbl_pct,
                show_cat=dlbl_cat,
                num_fmt=s.get("number_format") or number_format or "0.0%",
                position="outEnd" if chart_type == "doughnut" else "bestFit",
                theme=theme,
                typo=typo,
            )
        _add_str_ref(ser, "cat", cat_ref, vis_cats)
        _add_num_ref(ser, "val", sref["val_ref"], vals, s.get("number_format") or number_format)
        if chart_type == "doughnut":
            hole = max(35, min(80, int(opt_cfg.get("hole_size", 62))))
            _sub(p_el, _c("firstSliceAng"), val="0")
            _sub(p_el, _c("holeSize"), val=str(hole))
        elif tag == "ofPieChart":
            _sub(p_el, _c("splitType"), val=str(opt_cfg.get("split_type", "pos")))
            _sub(p_el, _c("splitPos"), val=str(int(opt_cfg.get("split_pos", 2))))
            _sub(p_el, _c("secondPieSize"), val="75")
            _sub(p_el, _c("serLines"))

    elif chart_type in ("scatter", "scatter_lines", "scatter_smooth", "step_line", "strip_dot"):
        need_xy_axes = True
        sc_el = _sub(plot_area, _c("scatterChart"))
        sc_style = {
            "scatter": "lineMarker",
            "scatter_lines": "lineMarker",
            "scatter_smooth": "smoothMarker",
            "step_line": "line",
            "strip_dot": "lineMarker",
        }[chart_type]
        _sub(sc_el, _c("scatterStyle"), val=sc_style)
        _sub(sc_el, _c("varyColors"), val="0")
        for v_i, (orig_i, s) in enumerate(vis_series_pairs):
            ser = _sub(sc_el, _c("ser"))
            _sub(ser, _c("idx"), val=str(v_i))
            _sub(ser, _c("order"), val=str(v_i))
            sref = ser_refs[orig_i] if orig_i < len(ser_refs) else {"name_ref": "Sheet1!$B$1", "x_ref": "Sheet1!$A$2:$A$2", "y_ref": "Sheet1!$B$2:$B$2"}
            _add_series_tx(ser, sref["name_ref"], str(s.get("name") or f"Series {v_i + 1}"))
            sp = _sub(ser, _c("spPr"))
            if chart_type in ("scatter", "strip_dot"):
                ln = _sub(sp, _a("ln"))
                _sub(ln, _a("noFill"))
            else:
                _add_line_sppr(sp, colors[v_i], width_pt=stroke_w)
            mk = _sub(ser, _c("marker"))
            _sub(mk, _c("symbol"), val="none" if chart_type == "step_line" else "circle")
            if chart_type != "step_line":
                _sub(mk, _c("size"), val="7")
                msp = _sub(mk, _c("spPr"))
                _add_solid_fill(msp, colors[v_i], alpha_pct=85)
                _add_line_sppr(msp, "FFFFFF", width_pt=0.75)
            if el_cfg.get("trendline") and v_i == 0:
                _add_trendline(ser, el_cfg["trendline"], theme.focal_accent)
            x_vals = [float(x) if x is not None else None for x in (s.get("x_values") or list(range(1, len(s.get("values") or s.get("y_values") or []) + 1)))]
            y_vals = [float(y) if y is not None else None for y in (s.get("y_values") if s.get("y_values") is not None else (s.get("values") or []))]
            _add_num_ref(ser, "xVal", sref["x_ref"], x_vals)
            _add_num_ref(ser, "yVal", sref["y_ref"], y_vals, s.get("number_format") or number_format)
            _sub(ser, _c("smooth"), val="1" if chart_type == "scatter_smooth" else "0")
        _sub(sc_el, _c("axId"), val=cat_ax_id)
        _sub(sc_el, _c("axId"), val=val_ax_id)

    elif chart_type == "bubble":
        need_xy_axes = True
        b_el = _sub(plot_area, _c("bubbleChart"))
        _sub(b_el, _c("varyColors"), val="0")
        for v_i, (orig_i, s) in enumerate(vis_series_pairs):
            ser = _sub(b_el, _c("ser"))
            _sub(ser, _c("idx"), val=str(v_i))
            _sub(ser, _c("order"), val=str(v_i))
            sref = ser_refs[orig_i] if orig_i < len(ser_refs) else {"name_ref": "Sheet1!$B$1", "x_ref": "Sheet1!$A$2:$A$2", "y_ref": "Sheet1!$B$2:$B$2", "size_ref": "Sheet1!$C$2:$C$2"}
            _add_series_tx(ser, sref["name_ref"], str(s.get("name") or f"Series {v_i + 1}"))
            sp = _sub(ser, _c("spPr"))
            _add_solid_fill(sp, colors[v_i], alpha_pct=68)
            _add_line_sppr(sp, colors[v_i], width_pt=1.25)
            x_vals = [float(x) if x is not None else None for x in (s.get("x_values") or list(range(1, len(s.get("y_values") or s.get("values") or []) + 1)))]
            y_vals = [float(y) if y is not None else None for y in (s.get("y_values") if s.get("y_values") is not None else (s.get("values") or []))]
            sz_vals = [float(z) if z is not None else 1.0 for z in (s.get("sizes") or [1.0] * len(y_vals))]
            _add_num_ref(ser, "xVal", sref["x_ref"], x_vals)
            _add_num_ref(ser, "yVal", sref["y_ref"], y_vals, s.get("number_format") or number_format)
            _add_num_ref(ser, "bubbleSize", sref.get("size_ref", sref["y_ref"]), sz_vals)
            _sub(ser, _c("bubble3D"), val="0")
        _sub(b_el, _c("bubbleScale"), val=str(int(opt_cfg.get("bubble_scale", 85))))
        _sub(b_el, _c("sizeRepresents"), val="area")
        _sub(b_el, _c("axId"), val=cat_ax_id)
        _sub(b_el, _c("axId"), val=val_ax_id)

    elif chart_type in ("stock_hlc", "stock_ohlc", "stock_vhlc", "stock_vohlc"):
        need_cat_val_axes = True
        has_vol = chart_type in ("stock_vhlc", "stock_vohlc")
        has_open = chart_type in ("stock_ohlc", "stock_vohlc")
        stock_start = 1 if has_vol else 0

        if has_vol:
            need_secondary_val_ax = True
            bar_el = _sub(plot_area, _c("barChart"))
            _sub(bar_el, _c("barDir"), val="col")
            _sub(bar_el, _c("grouping"), val="clustered")
            _sub(bar_el, _c("varyColors"), val="0")
            orig_i, s_vol = vis_series_pairs[0]
            ser = _sub(bar_el, _c("ser"))
            _sub(ser, _c("idx"), val="0")
            _sub(ser, _c("order"), val="0")
            sref = ser_refs[orig_i]
            _add_series_tx(ser, sref["name_ref"], str(s_vol.get("name") or "Volume"))
            sp = _sub(ser, _c("spPr"))
            _add_solid_fill(sp, theme.muted_context, alpha_pct=65)
            _sub(ser, _c("invertIfNegative"), val="0")
            _add_str_ref(ser, "cat", cat_ref, vis_cats)
            _add_num_ref(ser, "val", sref["val_ref"], _slice_vals(s_vol.get("values") or []))
            _sub(bar_el, _c("axId"), val=cat_ax_id)
            _sub(bar_el, _c("axId"), val=val_ax_id)

        st_el = _sub(plot_area, _c("stockChart"))
        for k_i, (orig_i, s) in enumerate(vis_series_pairs[stock_start:]):
            ser = _sub(st_el, _c("ser"))
            s_idx = stock_start + k_i
            _sub(ser, _c("idx"), val=str(s_idx))
            _sub(ser, _c("order"), val=str(s_idx))
            sref = ser_refs[orig_i]
            _add_series_tx(ser, sref["name_ref"], str(s.get("name") or f"Price {k_i + 1}"))
            sp = _sub(ser, _c("spPr"))
            ln = _sub(sp, _a("ln"))
            _sub(ln, _a("noFill"))
            mk = _sub(ser, _c("marker"))
            _sub(mk, _c("symbol"), val="none")
            _add_str_ref(ser, "cat", cat_ref, vis_cats)
            _add_num_ref(ser, "val", sref["val_ref"], _slice_vals(s.get("values") or []), number_format)
        hl = _sub(st_el, _c("hiLowLines"))
        hl_sp = _sub(hl, _c("spPr"))
        _add_line_sppr(hl_sp, theme.ink, width_pt=1.0)
        if has_open:
            ud = _sub(st_el, _c("upDownBars"))
            _sub(ud, _c("gapWidth"), val="80")
            up = _sub(ud, _c("upBars"))
            up_sp = _sub(up, _c("spPr"))
            _add_solid_fill(up_sp, theme.positive)
            _add_line_sppr(up_sp, theme.positive, width_pt=0.75)
            dn = _sub(ud, _c("downBars"))
            dn_sp = _sub(dn, _c("spPr"))
            _add_solid_fill(dn_sp, theme.negative)
            _add_line_sppr(dn_sp, theme.negative, width_pt=0.75)
        _sub(st_el, _c("axId"), val=cat_ax_id)
        _sub(st_el, _c("axId"), val=val_ax2_id if has_vol else val_ax_id)

    # Axes assembly
    if need_cat_val_axes:
        x_cfg = dict(ax_cfg.get("x") or ax_cfg.get("category") or {})
        y_cfg = dict(ax_cfg.get("y") or ax_cfg.get("primary_y") or {})
        if chart_type == "slope":
            y_cfg.setdefault("hidden", True)
        _add_cat_ax(
            plot_area,
            cat_ax_id,
            val_ax_id,
            "l" if is_horizontal_bar else "b",
            theme=theme,
            typo=typo,
            ax_cfg=x_cfg,
            hide_line=chart_type == "slope",
        )
        _add_val_ax(
            plot_area,
            val_ax_id,
            cat_ax_id,
            "b" if is_horizontal_bar else "l",
            theme=theme,
            typo=typo,
            ax_cfg=y_cfg,
            show_major_grid=show_major_grid,
            show_minor_grid=show_minor_grid,
            num_fmt=number_format,
        )
        if need_secondary_val_ax:
            y2_cfg = dict(ax_cfg.get("secondary_y") or {})
            _add_val_ax(
                plot_area,
                val_ax2_id,
                cat_ax_id,
                "r",
                theme=theme,
                typo=typo,
                ax_cfg=y2_cfg,
                show_major_grid=False,
                show_minor_grid=False,
                num_fmt=secondary_number_format,
                crosses="max",
            )
    elif need_xy_axes:
        x_cfg = dict(ax_cfg.get("x") or {})
        y_cfg = dict(ax_cfg.get("y") or ax_cfg.get("primary_y") or {})
        _add_val_ax(plot_area, cat_ax_id, val_ax_id, "b", theme=theme, typo=typo, ax_cfg=x_cfg, show_major_grid=show_major_grid, num_fmt=x_cfg.get("number_format"))
        _add_val_ax(plot_area, val_ax_id, cat_ax_id, "l", theme=theme, typo=typo, ax_cfg=y_cfg, show_major_grid=show_major_grid, num_fmt=number_format)

    # Embedded Data Table (Corner Quick Control +)
    if el_cfg.get("show_data_table") and need_cat_val_axes:
        dt = _sub(plot_area, _c("dTable"))
        _sub(dt, _c("showHorzBorder"), val="1")
        _sub(dt, _c("showVertBorder"), val="0")
        _sub(dt, _c("showOutline"), val="0")
        _sub(dt, _c("showKeys"), val="1")
        _add_txpr(dt, typo["axis"], theme.font_family, theme.ink)

    # Clean plot area background (no border, transparent fill)
    pa_sp = _sub(plot_area, _c("spPr"))
    _sub(pa_sp, _a("noFill"))
    pa_ln = _sub(pa_sp, _a("ln"))
    _sub(pa_ln, _a("noFill"))

    # Legend (auto-hidden on single series unless explicitly requested)
    show_leg = el_cfg.get("show_legend")
    if show_leg is None:
        show_leg = (len(vis_series) > 1 or chart_type in ("pie", "doughnut", "pie_of_pie", "bar_of_pie")) and chart_type not in ("slope",)
    if show_leg:
        leg = _sub(chart, _c("legend"))
        pos_map = {"top": "t", "bottom": "b", "left": "l", "right": "r", "top_right": "tr"}
        _sub(leg, _c("legendPos"), val=pos_map.get(str(el_cfg.get("legend_position", "top")).lower(), "t"))
        for h_idx in sorted(hidden_legend_indices):
            le = _sub(leg, _c("legendEntry"))
            _sub(le, _c("idx"), val=str(h_idx))
            _sub(le, _c("delete"), val="1")
        _sub(leg, _c("overlay"), val="0")
        _add_txpr(leg, typo["legend"], theme.font_family, theme.muted_ink)

    _sub(chart, _c("plotVisOnly"), val="1")
    _sub(chart, _c("dispBlanksAs"), val="gap")
    _sub(chart, _c("showDLblsOverMax"), val="0")

    # Clean outer chartSpace (white/transparent fill, ZERO outer border)
    cs_sp = _sub(root, _c("spPr"))
    if st_cfg.get("background_color"):
        _add_solid_fill(cs_sp, st_cfg["background_color"])
    else:
        _sub(cs_sp, _a("noFill"))
    cs_ln = _sub(cs_sp, _a("ln"))
    _sub(cs_ln, _a("noFill"))

    # External / embedded workbook link
    ext_data = _sub(root, _c("externalData"), **{_r("id"): external_rid})
    _sub(ext_data, _c("autoUpdate"), val="0")

    if eff_lang != "en-US":
        for node in root.iter():
            if node.get("lang") == "en-US":
                node.set("lang", eff_lang)

    if metadata:
        _append_meta_ext(root, metadata)

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
