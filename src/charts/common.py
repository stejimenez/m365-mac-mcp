"""Shared chart spec preparation, data-mode resolution, and XML/image compilation."""

from __future__ import annotations

import asyncio
import copy
import math
import uuid
from typing import Any, Dict, List, Optional, Sequence, Tuple

from charts.design_system import get_theme, validate_chart_spec, validate_custom_colors
from charts.excel_source import assert_no_formula_strings, build_embedded_xlsx, extract_excel_range_data
from charts.fallback_renderer import render_static_fallback_png
from charts.ooxml_chartex import build_chart_colors_xml, build_chart_style_xml, build_chartex_xml
from charts.ooxml_classic import build_classic_chart_xml
from charts.taxonomy import resolve_chart_type


def _expand_tornado(categories: Sequence[str], series: Sequence[Dict[str, Any]], baseline: float) -> Tuple[List[str], List[Dict[str, Any]]]:
    rows: List[Tuple[str, float, float]] = []
    if series and "low" in series[0] and "high" in series[0]:
        for i, item in enumerate(series):
            lbl = str(item.get("label") or item.get("name") or (categories[i] if i < len(categories) else f"Driver {i + 1}"))
            rows.append((lbl, float(item["low"]), float(item["high"])))
    elif len(series) >= 2:
        lows = [float(v) for v in (series[0].get("values") or [])]
        highs = [float(v) for v in (series[1].get("values") or [])]
        for i in range(min(len(lows), len(highs))):
            rows.append((str(categories[i]) if i < len(categories) else f"Driver {i + 1}", lows[i], highs[i]))
    else:
        raise ValueError("tornado requires 2 series ([downside, upside]) or a list of {label, low, high} dicts.")

    rows.sort(key=lambda r: abs(r[2] - r[1]))
    min_low = min(min(lo, hi) for _, lo, hi in rows)
    diverging_zero = (min_low < 0.0) or (baseline < 0.0)
    cats, offs, downs, ups = [], [], [], []
    for lbl, lo, hi in rows:
        low_v, high_v = min(lo, hi), max(lo, hi)
        cats.append(lbl)
        if diverging_zero:
            offs.append(0.0)
            downs.append(min(0.0, low_v - baseline))
            ups.append(max(0.0, high_v - baseline))
        else:
            offs.append(low_v)
            downs.append(max(0.0, min(high_v, baseline) - low_v))
            ups.append(max(0.0, high_v - max(baseline, low_v)))
    return cats, [
        {"name": "Offset", "values": offs, "hidden_offset": True},
        {"name": "Downside", "values": downs},
        {"name": "Upside", "values": ups},
    ]


def _expand_step_line(series: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    for s in series:
        ys = list(s.get("y_values") if s.get("y_values") is not None else (s.get("values") or []))
        xs = list(s.get("x_values") or list(range(1, len(ys) + 1)))
        sx: List[float] = []
        sy: List[float] = []
        for i in range(min(len(xs), len(ys))):
            if ys[i] is None:
                continue
            xi, yi = float(xs[i]), float(ys[i])
            if sx:
                sx.append(xi)
                sy.append(sy[-1])
            sx.append(xi)
            sy.append(yi)
        out.append({**s, "x_values": sx, "y_values": sy})
    return out


def _expand_strip_dot(series: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    for s_idx, s in enumerate(series):
        ys = [float(v) for v in (s.get("y_values") if s.get("y_values") is not None else (s.get("values") or [])) if v is not None]
        # Deterministic centered jitter around category index (s_idx + 1)
        n = len(ys)
        xs = [(s_idx + 1) + (((i % 5) - 2) * 0.055) for i in range(n)]
        out.append({**s, "x_values": xs, "y_values": ys})
    return out


async def compile_chart_artifact(
    *,
    host: str,
    chart_type: str,
    data_mode: str = "embedded",
    categories: Optional[Sequence[Any]] = None,
    series: Optional[Sequence[Dict[str, Any]]] = None,
    excel_link: Optional[Dict[str, Any]] = None,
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
    strict_design: bool = False,
    width_in: float = 6.5,
    height_in: float = 4.0,
    chart_id: Optional[str] = None,
    preserve_data_mode: Optional[str] = None,
    preserve_link: Optional[Dict[str, Any]] = None,
    extra_meta: Optional[Dict[str, Any]] = None,
    applescript: Any = None,
    language: Optional[str] = None,
) -> Dict[str, Any]:
    """Resolve data, validate guardrails, and compile XML/xlsx/PNG bytes for a chart."""
    canonical_type, meta = resolve_chart_type(chart_type)
    st_cfg = dict(style or {})
    if colors is not None:
        eff_colors = validate_custom_colors(colors)
        if eff_colors:
            st_cfg["colors"] = eff_colors
        else:
            st_cfg.pop("colors", None)
    else:
        raw_style_colors = st_cfg.get("colors") or st_cfg.get("palette")
        eff_colors = validate_custom_colors(raw_style_colors) if raw_style_colors else []
        if eff_colors:
            st_cfg["colors"] = eff_colors
    theme = get_theme(theme_name, font_family=font_family, custom_colors=eff_colors or None)
    mode = str(data_mode or "embedded").strip().lower()
    if mode not in ("embedded", "linked_excel"):
        raise ValueError(f"Unsupported data_mode '{data_mode}'. Use 'embedded' or 'linked_excel'.")

    link_info: Optional[Dict[str, Any]] = None
    cats: List[str] = [str(c) for c in (categories or [])]
    ser_list: List[Dict[str, Any]] = [copy.deepcopy(dict(s)) for s in (series or [])]
    eff_num_fmt = number_format

    if mode == "linked_excel":
        xl = dict(excel_link or {})
        extracted = await extract_excel_range_data(
            workbook_path=str(xl.get("workbook_path") or ""),
            cell_range=str(xl.get("cell_range") or ""),
            sheet_name=xl.get("sheet_name"),
            orientation=str(xl.get("orientation") or "columns"),
            has_headers=bool(xl.get("has_headers", True)),
            auto_recalc=bool(xl.get("auto_recalc", True)),
            applescript=applescript,
        )
        cats = extracted["categories"]
        ser_list = extracted["series"]
        if not eff_num_fmt and extracted.get("number_format"):
            eff_num_fmt = extracted["number_format"]
        link_info = {
            "workbook_path": extracted["workbook_path"],
            "sheet_name": extracted["sheet_name"],
            "cell_range": extracted["cell_range"],
            "orientation": extracted["orientation"],
            "has_headers": extracted["has_headers"],
            "native_office_link": bool(xl.get("native_office_link", False)),
            "recalculated_live": extracted["recalculated_live"],
            "source_mtime": extracted["source_mtime"],
            "last_refreshed_utc": extracted["last_refreshed_utc"],
        }

    # For special non-standard inputs (tornado {label,low,high}, kpi/sankey/network options), validate appropriately
    is_tornado_dict = canonical_type == "tornado" and ser_list and "low" in ser_list[0] and "high" in ser_list[0]
    if is_tornado_dict:
        for t_idx, item in enumerate(ser_list):
            for bound_k in ("low", "high"):
                raw_v = item.get(bound_k)
                assert_no_formula_strings([raw_v], f"series[{t_idx}].{bound_k}")
                try:
                    num_v = float(raw_v)
                except (TypeError, ValueError) as exc:
                    raise ValueError(f"Non-numeric value {raw_v!r} in tornado series[{t_idx}].{bound_k}.") from exc
                if not math.isfinite(num_v):
                    raise ValueError(f"Non-finite numeric value {raw_v!r} in tornado series[{t_idx}].{bound_k}.")
        design_warnings: List[str] = []
        if not eff_num_fmt:
            design_warnings.append("No number_format specified; supply explicit units for executive clarity.")
        if not source_footnote:
            design_warnings.append("No source footnote provided; add source='Source: ...' for institutional traceability.")
        if strict_design and design_warnings:
            raise ValueError("strict_design=True rejected chart: " + " | ".join(design_warnings))
    else:
        design_warnings, _ = validate_chart_spec(
            meta,
            cats,
            ser_list,
            number_format=eff_num_fmt,
            source_footnote=source_footnote,
            strict_design=strict_design,
        )

    cid = chart_id or f"chart_{uuid.uuid4().hex[:8]}"
    opt = dict(options or {})
    el_cfg = dict(elements or {})
    ax_cfg = dict(axes or {})
    fl_cfg = dict(filters or {})

    eff_data_mode = preserve_data_mode or mode
    eff_link_info = preserve_link if preserve_link is not None else link_info

    # Preserve raw source categories/series inside metadata so type-swap, row/col switch, and filters never lose data
    state_meta: Dict[str, Any] = {
        "chart_id": cid,
        "chart_type": canonical_type,
        "tier": meta.tier,
        "family": meta.family,
        "data_mode": eff_data_mode,
        "link": eff_link_info,
        "title": title,
        "subtitle": subtitle,
        "source_footnote": source_footnote,
        "number_format": eff_num_fmt,
        "secondary_number_format": secondary_number_format,
        "theme": theme.name,
        "font_family": theme.font_family,
        "elements": el_cfg,
        "axes": ax_cfg,
        "style": st_cfg,
        "filters": fl_cfg,
        "options": opt,
        "categories": cats,
        "series": ser_list,
    }
    if language:
        state_meta["language"] = language
    if extra_meta:
        state_meta.update(extra_meta)

    result: Dict[str, Any] = {
        "chart_id": cid,
        "chart_type": canonical_type,
        "tier": meta.tier,
        "family": meta.family,
        "data_mode": eff_data_mode,
        "link": eff_link_info,
        "theme": theme,
        "categories": cats,
        "series": ser_list,
        "design_warnings": design_warnings,
        "metadata": state_meta,
    }

    if meta.tier == "native_office_shape_table":
        return result

    if meta.tier == "static_fallback_only":
        png_bytes = await asyncio.to_thread(
            render_static_fallback_png,
            chart_type=canonical_type,
            categories=cats,
            series=ser_list,
            theme=theme,
            host=host,
            title=title,
            subtitle=subtitle,
            source_footnote=source_footnote,
            width_in=width_in,
            height_in=height_in,
            options=opt,
        )
        result["png_bytes"] = png_bytes
        return result

    # Prepare plotted geometry without mutating saved raw state_meta
    plot_cats = list(cats)
    plot_series = copy.deepcopy(ser_list)
    if canonical_type == "tornado":
        plot_cats, plot_series = _expand_tornado(plot_cats, plot_series, float(opt.get("baseline", 0.0)))
    elif canonical_type == "step_line":
        plot_series = _expand_step_line(plot_series)
    elif canonical_type == "strip_dot":
        plot_series = _expand_strip_dot(plot_series)

    # Apply non-destructive filters BEFORE writing embedded .xlsx so sheet coordinates match XML caches 1:1
    hidden_cat = {str(x).strip().lower() for x in (fl_cfg.get("hide_categories") or [])}
    hidden_ser = {str(x).strip().lower() for x in (fl_cfg.get("hide_series") or [])}
    eff_filters = copy.deepcopy(fl_cfg)
    hierarchy_levels = opt.get("hierarchy_levels")
    if hidden_cat and plot_cats:
        keep_idx = [i for i, c in enumerate(plot_cats) if str(c).strip().lower() not in hidden_cat]
        if not keep_idx:
            raise ValueError("Chart filter hid all categories; at least 1 category must remain visible.")
        plot_cats = [plot_cats[i] for i in keep_idx]
        for s in plot_series:
            if isinstance(s.get("values"), list) and len(s["values"]) >= max(keep_idx) + 1:
                s["values"] = [s["values"][i] for i in keep_idx]
        if isinstance(hierarchy_levels, list):
            hierarchy_levels = [
                [lvl[i] for i in keep_idx if i < len(lvl)]
                if isinstance(lvl, list)
                else lvl
                for lvl in hierarchy_levels
            ]
        eff_filters.pop("hide_categories", None)
    if fl_cfg.get("series_order"):
        order_names = [str(n).strip().lower() for n in fl_cfg["series_order"]]
        plot_series.sort(
            key=lambda s: order_names.index(str(s.get("name", "")).strip().lower())
            if str(s.get("name", "")).strip().lower() in order_names
            else 9999
        )
        eff_filters.pop("series_order", None)
    if hidden_ser:
        plot_series = [
            s for i, s in enumerate(plot_series)
            if str(s.get("name", "")).strip().lower() not in hidden_ser and str(i) not in hidden_ser
        ]
        if not plot_series:
            raise ValueError("Chart filter hid all series; at least 1 series must remain visible.")
        eff_filters.pop("hide_series", None)

    xy_mode = canonical_type in ("scatter", "scatter_lines", "scatter_smooth", "step_line", "strip_dot")
    bubble_mode = canonical_type == "bubble"
    if xy_mode or bubble_mode:
        has_xy_pts = False
        for s in plot_series:
            x_arr = s.get("x_values") or (plot_cats if plot_cats else [])
            y_arr = s.get("y_values") or s.get("values") or []
            if min(len(x_arr), len(y_arr)) > 0:
                has_xy_pts = True
                break
        if not has_xy_pts:
            raise ValueError(f"{canonical_type} chart requires at least 1 non-empty (x, y) data point.")
    else:
        n_pts = len(plot_cats) if plot_cats else (len(plot_series[0].get("values") or []) if plot_series else 0)
        if n_pts <= 0:
            raise ValueError("Chart requires at least 1 non-empty category/data point.")

    xlsx_bytes, coord_map = build_embedded_xlsx(
        plot_cats,
        plot_series,
        number_format=eff_num_fmt,
        xy_mode=xy_mode,
        bubble_mode=bubble_mode,
        hierarchy_levels=hierarchy_levels,
    )
    result["xlsx_bytes"] = xlsx_bytes
    result["coord_map"] = coord_map

    if meta.tier == "native_classic_ooxml":
        result["chart_xml"] = build_classic_chart_xml(
            chart_type=canonical_type,
            categories=plot_cats,
            series=plot_series,
            coord_map=coord_map,
            theme=theme,
            host=host,
            title=title,
            subtitle=subtitle,
            number_format=eff_num_fmt,
            secondary_number_format=secondary_number_format,
            elements=el_cfg,
            axes=ax_cfg,
            style=st_cfg,
            filters=eff_filters,
            options=opt,
            external_rid="rId1",
            metadata=state_meta,
            language=language,
        )
    elif meta.tier == "native_chartex_office":
        result["chart_xml"] = build_chartex_xml(
            chart_type=canonical_type,
            categories=plot_cats,
            series=plot_series,
            coord_map=coord_map,
            theme=theme,
            host=host,
            title=title,
            subtitle=subtitle,
            number_format=eff_num_fmt,
            elements=el_cfg,
            axes=ax_cfg,
            style=st_cfg,
            filters=eff_filters,
            options=opt,
            hierarchy_levels=hierarchy_levels,
            external_rid="rId1",
            language=language,
        )
        result["style_xml"] = build_chart_style_xml(
            theme,
            host=host,
            chart_type=canonical_type,
            parent_label_layout=opt.get("parent_label_layout"),
        )
        result["colors_xml"] = build_chart_colors_xml(
            theme,
            chart_type=canonical_type,
            has_custom_colors=bool(eff_colors),
        )

    return result
