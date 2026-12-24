"""Excel Tables (ListObjects), Charts, and Data Validation management."""

import re
from typing import Any, Callable, Dict, List, Optional, Tuple

from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, PieChart, Reference, ScatterChart, Series
from openpyxl.chart.data_source import AxDataSource, NumRef
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.legend import Legend
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor

from charts.design_system import get_theme, validate_custom_colors
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from controllers.excel.comments_ooxml import _new_guid
from controllers.excel.constants import _TABLE_STYLE_RE
from controllers.excel.extensions_ooxml import (
    ensure_sheet_ext_entry,
    get_sheet_x14_dvs,
    has_cross_sheet_ref,
)
from utils.logger import setup_logger
from utils.validators import sanitize_for_json, validate_cell_ref, validate_range_ref

logger = setup_logger(__name__)

_SHEET_REF_FORMULA_RE = re.compile(r"^(?:'(?:''|[^'])+'|[^,'\"]+)![A-Za-z_$]")
_DIRECT_CELL_REF_RE = re.compile(
    r"^=\s*(?:(?:'((?:''|[^'])+)'|([A-Za-z_][A-Za-z0-9_ .]*))!)?\$?([A-Za-z]{1,3})\$?([1-9]\d*)\s*$"
)

_CM_PER_INCH = 2.54
_EMU_PER_INCH = 914400.0
_DEFAULT_CHART_WIDTH_IN = 20.0 / _CM_PER_INCH   # ~7.87 in (20 cm)
_DEFAULT_CHART_HEIGHT_IN = 12.0 / _CM_PER_INCH  # ~4.72 in (12 cm)
_VALID_LEGEND_POSITIONS = {"b", "t", "r", "l", "tr", "none"}


def _validate_chart_dimensions(
    width: Optional[float],
    height: Optional[float],
) -> Tuple[Optional[float], Optional[float]]:
    """Validate optional chart width/height in inches within safe Excel bounds."""
    w_out: Optional[float] = None
    h_out: Optional[float] = None
    if width is not None:
        w_out = float(width)
        if not (1.5 <= w_out <= 40.0):
            raise ValueError(f"Chart width={width} in is out of range. Expected between 1.5 and 40.0 inches.")
    if height is not None:
        h_out = float(height)
        if not (1.2 <= h_out <= 30.0):
            raise ValueError(f"Chart height={height} in is out of range. Expected between 1.2 and 30.0 inches.")
    return w_out, h_out


def _extract_chart_title(chart: Any) -> str:
    """Safely extract plain text from an openpyxl Chart title (str or Title object)."""
    title_obj = getattr(chart, "title", None)
    if title_obj is None:
        return ""
    if isinstance(title_obj, str):
        return title_obj
    tx = getattr(title_obj, "tx", None)
    if tx is None:
        return ""
    rich = getattr(tx, "rich", None)
    if rich is not None:
        parts: List[str] = []
        for p in getattr(rich, "p", None) or []:
            runs = [str(getattr(r, "t", "") or "") for r in (getattr(p, "r", None) or [])]
            line = "".join(runs).strip()
            if line:
                parts.append(line)
        if parts:
            return " ".join(parts)
    str_ref = getattr(tx, "strRef", None)
    if str_ref is not None and getattr(str_ref, "f", None):
        return str(str_ref.f)
    return ""


def _extract_axis_title(axis: Any) -> str:
    """Safely extract plain text from an openpyxl axis title."""
    if axis is None:
        return ""
    return _extract_chart_title(axis)


def _extract_chart_anchor_and_size(chart: Any) -> Tuple[str, float, float]:
    """Return (top_left_cell, width_in, height_in) across string, OneCellAnchor, and TwoCellAnchor."""
    anchor = getattr(chart, "anchor", None)
    pos = "A1"
    w_in = round(float(getattr(chart, "width", 20.0) or 20.0) / _CM_PER_INCH, 2)
    h_in = round(float(getattr(chart, "height", 12.0) or 12.0) / _CM_PER_INCH, 2)

    if isinstance(anchor, str) and anchor.strip():
        pos = anchor.strip().upper()
    elif isinstance(anchor, (OneCellAnchor, TwoCellAnchor)):
        frm = getattr(anchor, "_from", None)
        if frm is not None and frm.col is not None and frm.row is not None:
            pos = f"{get_column_letter(int(frm.col) + 1)}{int(frm.row) + 1}"
        if isinstance(anchor, OneCellAnchor):
            ext = getattr(anchor, "ext", None)
            if ext is not None and getattr(ext, "width", None) and getattr(ext, "height", None):
                w_in = round(float(ext.width) / _EMU_PER_INCH, 2)
                h_in = round(float(ext.height) / _EMU_PER_INCH, 2)
    return pos, w_in, h_in


def _secondary_charts(chart: Any) -> List[Any]:
    """Return attached combo sub-charts excluding openpyxl's self-reference in chart._charts."""
    return [sub for sub in (getattr(chart, "_charts", None) or []) if sub is not chart]


def _infer_chart_type_name(chart: Any) -> str:
    """Infer a canonical chart_type string from an openpyxl chart instance."""
    if isinstance(chart, BarChart):
        orient = "bar" if getattr(chart, "type", "col") == "bar" else "column"
        grp = str(getattr(chart, "grouping", "clustered") or "clustered")
        if grp == "percentStacked":
            base = f"{orient}_stacked_100"
        elif grp == "stacked":
            base = f"{orient}_stacked"
        else:
            base = f"{orient}_clustered"
    elif isinstance(chart, LineChart):
        grp = str(getattr(chart, "grouping", "standard") or "standard")
        base = "line_stacked" if grp == "stacked" else "line"
    elif isinstance(chart, AreaChart):
        grp = str(getattr(chart, "grouping", "standard") or "standard")
        if grp == "percentStacked":
            base = "area_stacked_100"
        elif grp == "stacked":
            base = "area_stacked"
        else:
            base = "area"
    elif isinstance(chart, ScatterChart):
        style = str(getattr(chart, "scatterStyle", "marker") or "marker")
        base = "scatter" if style == "marker" else "scatter_lines"
    elif isinstance(chart, DoughnutChart):
        base = "doughnut"
    elif isinstance(chart, PieChart):
        base = "pie"
    else:
        base = type(chart).__name__.lower()
    if _secondary_charts(chart):
        return f"combo_{base}"
    return base


def _instantiate_openpyxl_chart(chart_type: str) -> Tuple[Any, str]:
    """Create a configured openpyxl chart instance from a normalized chart_type key."""
    chart_key = str(chart_type or "").strip().lower().replace("-", "_").replace(" ", "_")
    if chart_key in {
        "bar", "column", "col", "column_clustered", "clustered_column",
        "bar_clustered", "clustered_bar", "column_stacked", "stacked_column",
        "bar_stacked", "stacked_bar", "column_stacked_100", "bar_stacked_100",
    }:
        chart = BarChart()
        if chart_key in {"bar_clustered", "clustered_bar", "bar_stacked", "stacked_bar", "bar_stacked_100"}:
            chart.type = "bar"
        if "100" in chart_key:
            chart.grouping = "percentStacked"
            chart.overlap = 100
        elif "stacked" in chart_key:
            chart.grouping = "stacked"
            chart.overlap = 100
    elif chart_key in {"line", "line_markers", "line_stacked", "line_smooth"}:
        chart = LineChart()
        if "stacked" in chart_key:
            chart.grouping = "stacked"
    elif chart_key in {"area", "area_stacked", "area_stacked_100"}:
        chart = AreaChart()
        if "100" in chart_key:
            chart.grouping = "percentStacked"
        elif "stacked" in chart_key:
            chart.grouping = "stacked"
    elif chart_key in {"scatter", "scatter_lines"}:
        chart = ScatterChart()
        chart.scatterStyle = "marker" if chart_key == "scatter" else "lineMarker"
    elif chart_key == "doughnut":
        chart = DoughnutChart()
        chart.holeSize = 62
    elif chart_key in {"pie", "pie_3d"}:
        chart = PieChart()
    else:
        raise ValueError(
            f"Unsupported chart type: '{chart_type}'. Use column, bar_clustered, column_stacked, "
            "column_stacked_100, line, line_markers, line_smooth, area, area_stacked, scatter, scatter_lines, pie, or doughnut."
        )
    return chart, chart_key


def _apply_chart_palette(
    chart: Any,
    palette: List[str],
    chart_key: str = "",
    data_row_count: int = 1,
    offset: int = 0,
    secondary_chart_key: Optional[str] = None,
    smooth: Optional[bool] = None,
) -> None:
    """Apply validated 6-char uppercase hex palette to primary (and any combo) chart series."""
    if not palette:
        return
    for s_idx, ser in enumerate(getattr(chart, "series", []) or []):
        hex_c = palette[(offset + s_idx) % len(palette)]
        if isinstance(chart, BarChart):
            ser.invertIfNegative = False
            ser.graphicalProperties.solidFill = hex_c
            ser.graphicalProperties.line.noFill = True
        elif isinstance(chart, ScatterChart):
            ser.marker.symbol = "circle"
            ser.marker.size = 6
            ser.marker.graphicalProperties.solidFill = hex_c
            ser.marker.graphicalProperties.line.solidFill = "FFFFFF"
            if chart_key == "scatter":
                ser.graphicalProperties.line.noFill = True
            else:
                ser.graphicalProperties.line.solidFill = hex_c
                ser.graphicalProperties.line.width = 25400
        elif isinstance(chart, LineChart):
            ser.graphicalProperties.line.solidFill = hex_c
            ser.graphicalProperties.line.width = 25400
            if chart_key == "line_smooth":
                ser.smooth = True if smooth is None else bool(smooth)
            elif chart_key == "line_markers":
                ser.smooth = True if smooth is None else bool(smooth)
                ser.marker.symbol = "circle"
                ser.marker.size = 5
                ser.marker.graphicalProperties.solidFill = hex_c
            elif smooth is not None:
                ser.smooth = bool(smooth)
        elif isinstance(chart, AreaChart):
            ser.graphicalProperties.solidFill = hex_c
        elif isinstance(chart, (PieChart, DoughnutChart)):
            pt_count = max(1, data_row_count, len(getattr(ser, "data_points", []) or []))
            ser.data_points = [
                DataPoint(
                    idx=p_i,
                    spPr=GraphicalProperties(
                        solidFill=palette[(offset + p_i) % len(palette)],
                        ln=LineProperties(solidFill="FFFFFF", w=19050),
                    ),
                )
                for p_i in range(pt_count)
            ]

    next_offset = offset + len(getattr(chart, "series", []) or [])
    for sub in _secondary_charts(chart):
        sub_key = secondary_chart_key or _infer_chart_type_name(sub)
        _apply_chart_palette(
            sub,
            palette,
            chart_key=sub_key,
            data_row_count=data_row_count,
            offset=next_offset,
            smooth=smooth,
        )
        next_offset += len(getattr(sub, "series", []) or [])


def _apply_chart_axes(
    chart: Any,
    *,
    x_axis_title: Optional[str] = None,
    y_axis_title: Optional[str] = None,
    y_axis_format: Optional[str] = None,
    y_axis_min: Optional[float] = None,
    y_axis_max: Optional[float] = None,
    secondary_y_axis_title: Optional[str] = None,
    secondary_y_axis_format: Optional[str] = None,
    secondary_y_axis_min: Optional[float] = None,
    secondary_y_axis_max: Optional[float] = None,
) -> None:
    """Configure primary and optional combo secondary axis titles, number formats, and bounds (with overlay=False)."""
    if hasattr(chart, "x_axis") and chart.x_axis is not None:
        if x_axis_title is not None:
            chart.x_axis.title = x_axis_title if x_axis_title else None
            if chart.x_axis.title is not None and hasattr(chart.x_axis.title, "overlay"):
                chart.x_axis.title.overlay = False
            chart.x_axis.delete = False
    if hasattr(chart, "y_axis") and chart.y_axis is not None:
        if y_axis_title is not None:
            chart.y_axis.title = y_axis_title if y_axis_title else None
            if chart.y_axis.title is not None and hasattr(chart.y_axis.title, "overlay"):
                chart.y_axis.title.overlay = False
            chart.y_axis.delete = False
        if y_axis_format is not None:
            chart.y_axis.number_format = y_axis_format
        if y_axis_min is not None:
            chart.y_axis.scaling.min = float(y_axis_min)
        if y_axis_max is not None:
            chart.y_axis.scaling.max = float(y_axis_max)

    sub_charts = _secondary_charts(chart)
    if sub_charts:
        sec_axis = getattr(sub_charts[0], "y_axis", None)
        if sec_axis is not None:
            if secondary_y_axis_title is not None:
                sec_axis.title = secondary_y_axis_title if secondary_y_axis_title else None
                if sec_axis.title is not None and hasattr(sec_axis.title, "overlay"):
                    sec_axis.title.overlay = False
                sec_axis.delete = False
            if secondary_y_axis_format is not None:
                sec_axis.number_format = secondary_y_axis_format
            if secondary_y_axis_min is not None:
                sec_axis.scaling.min = float(secondary_y_axis_min)
            if secondary_y_axis_max is not None:
                sec_axis.scaling.max = float(secondary_y_axis_max)


def _apply_chart_legend_and_labels(
    chart: Any,
    *,
    legend_position: Optional[str] = None,
    show_data_labels: Optional[bool] = None,
    data_label_format: Optional[str] = None,
) -> None:
    """Configure legend placement and explicit OOXML DataLabelList flags (Mac Excel safe)."""
    if legend_position is not None:
        pos_norm = str(legend_position).strip().lower()
        if pos_norm in ("off", "hide", "false"):
            pos_norm = "none"
        if pos_norm not in _VALID_LEGEND_POSITIONS:
            raise ValueError(
                f"Invalid legend_position '{legend_position}'. Valid values: {sorted(_VALID_LEGEND_POSITIONS)}."
            )
        if pos_norm == "none":
            chart.legend = None
        else:
            if getattr(chart, "legend", None) is None:
                chart.legend = Legend()
            chart.legend.position = pos_norm
            chart.legend.overlay = False

    if show_data_labels is not None:
        targets = [chart] + _secondary_charts(chart)
        for tgt in targets:
            if show_data_labels:
                is_pie = isinstance(tgt, (PieChart, DoughnutChart))
                dl = DataLabelList(
                    showVal=True,
                    showCatName=False,
                    showSerName=False,
                    showPercent=is_pie,
                    showLegendKey=False,
                )
                if data_label_format:
                    dl.numFmt = data_label_format
                tgt.dataLabels = dl
            else:
                tgt.dataLabels = None
    elif data_label_format is not None and getattr(chart, "dataLabels", None) is not None:
        chart.dataLabels.numFmt = data_label_format


def _extract_srgb_hex(fill_obj: Any) -> Optional[str]:
    """Extract '#RRGGBB' from an openpyxl solidFill (str, ColorChoice with str srgbClr, or .val)."""
    if fill_obj is None:
        return None
    if isinstance(fill_obj, str) and fill_obj.strip():
        return f"#{fill_obj.strip().lstrip('#').upper()}"
    srgb = getattr(fill_obj, "srgbClr", None)
    if isinstance(srgb, str) and srgb.strip():
        return f"#{srgb.strip().lstrip('#').upper()}"
    if srgb is not None and getattr(srgb, "val", None):
        return f"#{str(srgb.val).strip().lstrip('#').upper()}"
    return None


def _extract_series_color(ser: Any, chart: Any) -> Optional[str]:
    """Extract the primary 6-char hex color from an openpyxl Series object if present."""
    gp = getattr(ser, "graphicalProperties", None)
    if gp is None:
        return None
    if isinstance(chart, LineChart):
        ln = getattr(gp, "line", None)
        if ln is not None:
            line_hex = _extract_srgb_hex(getattr(ln, "solidFill", None))
            if line_hex:
                return line_hex
    return _extract_srgb_hex(getattr(gp, "solidFill", None))


def _extract_series_info(chart: Any, axis_label: str = "primary") -> List[Dict[str, Any]]:
    """Return structured series metadata (title, values_ref, categories_ref, color, axis)."""
    out: List[Dict[str, Any]] = []
    for idx, ser in enumerate(getattr(chart, "series", None) or [], start=1):
        title_str = ""
        tx = getattr(ser, "tx", None)
        if tx is not None:
            if getattr(tx, "v", None):
                title_str = str(tx.v)
            elif getattr(tx, "strRef", None) and getattr(tx.strRef, "f", None):
                title_str = str(tx.strRef.f)
        val_ref = None
        val_obj = getattr(ser, "val", None) or getattr(ser, "yVal", None)
        if val_obj is not None and getattr(val_obj, "numRef", None) is not None:
            val_ref = getattr(val_obj.numRef, "f", None)
        cat_ref = None
        cat_obj = getattr(ser, "cat", None) or getattr(ser, "xVal", None)
        if cat_obj is not None:
            if getattr(cat_obj, "strRef", None) is not None:
                cat_ref = getattr(cat_obj.strRef, "f", None)
            elif getattr(cat_obj, "numRef", None) is not None:
                cat_ref = getattr(cat_obj.numRef, "f", None)
        out.append({
            "index": idx,
            "title": title_str,
            "values_ref": val_ref,
            "categories_ref": cat_ref,
            "color": _extract_series_color(ser, chart),
            "axis": axis_label,
        })
    return out


def _norm_dv_token(tok: str) -> str:
    return str(tok or "").strip().upper().replace("$", "")


def _prune_dv_tokens(ws: Any, wb: Any, target_tokens: set) -> Tuple[int, Optional[str]]:
    """Remove `target_tokens` from both standard and x14 DV rules on `ws`; returns (removed_rules, matched_x14_uid)."""
    removed = 0
    matched_uid: Optional[str] = None
    kept_std = []
    for dv in list(ws.data_validations.dataValidation):
        ranges = str(dv.sqref).split()
        if any(_norm_dv_token(r) in target_tokens for r in ranges):
            remaining = [r for r in ranges if _norm_dv_token(r) not in target_tokens]
            if remaining:
                dv.sqref = " ".join(remaining)
                kept_std.append(dv)
            removed += 1
        else:
            kept_std.append(dv)
    ws.data_validations.dataValidation = kept_std

    x14_existing = get_sheet_x14_dvs(wb, ws.title)
    if x14_existing:
        kept_x14 = []
        for xrule in x14_existing:
            ranges = str(xrule.get("sqref") or "").split()
            norm_ranges = {_norm_dv_token(r) for r in ranges}
            if norm_ranges & target_tokens:
                if norm_ranges == target_tokens and matched_uid is None:
                    matched_uid = xrule.get("uid")
                remaining = [r for r in ranges if _norm_dv_token(r) not in target_tokens]
                if remaining:
                    xrule["sqref"] = " ".join(remaining)
                    kept_x14.append(xrule)
                removed += 1
            else:
                kept_x14.append(xrule)
        x14_existing[:] = kept_x14
    return removed, matched_uid


class ExcelChartsTablesMixin:
    """Excel Tables (ListObjects), Charts, and Data Validation management."""

    async def add_table(
        self,
        workbook_id: str,
        sheet_name: Optional[str],
        table_name: str,
        data_range: str,
        style_name: str = "TableStyleMedium9",
        show_first_column: bool = False,
        show_last_column: bool = False,
        show_row_stripes: bool = True,
        show_column_stripes: bool = False,
    ) -> Dict[str, Any]:
        """Create a structured Excel Table with explicit TableStyleLight/Medium/Dark and banding."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        clean_ref = validate_range_ref(data_range)
        if ":" not in clean_ref:
            raise ValueError("data_range must be a multi-cell range like 'A1:D10'")

        raw_req = (table_name or "").strip()
        is_default_name = raw_req in ("", "Table1")
        safe_name = "".join(c if (c.isalnum() or c == "_") else "_" for c in (raw_req or "Table1"))
        if not safe_name or not (safe_name[0].isalpha() or safe_name[0] == "_"):
            safe_name = f"Table_{safe_name}"

        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            ws = self._get_sheet(entry, sheet_name)
            existing_names = {
                t_name.lower()
                for s_ws in wb.worksheets
                for t_name in s_ws.tables.keys()
            }
            if safe_name.lower() in existing_names:
                if is_default_name:
                    idx = 2
                    while f"table{idx}" in existing_names:
                        idx += 1
                    safe_name = f"Table{idx}"
                else:
                    raise ValueError(
                        f"Excel Table '{safe_name}' already exists in this workbook; table names must be unique across all sheets."
                    )

            new_c1, new_r1, new_c2, new_r2 = range_boundaries(clean_ref)
            for ex_tbl in ws.tables.values():
                try:
                    ec1, er1, ec2, er2 = range_boundaries(ex_tbl.ref)
                    if not (new_c2 < ec1 or new_c1 > ec2 or new_r2 < er1 or new_r1 > er2):
                        raise ValueError(
                            f"Excel Table range '{clean_ref}' overlaps existing table '{ex_tbl.displayName}' ({ex_tbl.ref}) on '{ws.title}'."
                        )
                except ValueError as ve:
                    if "overlaps existing table" in str(ve):
                        raise

            tbl = Table(displayName=safe_name, ref=clean_ref)
            tbl.tableStyleInfo = TableStyleInfo(
                name=style_name,
                showFirstColumn=bool(show_first_column),
                showLastColumn=bool(show_last_column),
                showRowStripes=bool(show_row_stripes),
                showColumnStripes=bool(show_column_stripes),
            )
            ws.add_table(tbl)
            await self._save_working_copy(entry, sheet_names=ws.title)

        result: Dict[str, Any] = {
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": ws.title,
            "table_name": safe_name,
            "range": clean_ref,
            "style": style_name,
            "show_first_column": bool(show_first_column),
            "show_last_column": bool(show_last_column),
            "show_row_stripes": bool(show_row_stripes),
            "show_column_stripes": bool(show_column_stripes),
        }
        if style_name and not _TABLE_STYLE_RE.match(style_name):
            result["style_note"] = (
                f"'{style_name}' is not a standard TableStyleLight1-21 / TableStyleMedium1-28 / "
                "TableStyleDark1-11 name; Excel will use it if defined in the workbook or fall back to default."
            )
        return sanitize_for_json(result)

    async def update_table_style(
        self,
        workbook_id: str,
        table_name: str,
        sheet_name: Optional[str] = None,
        style_name: Optional[str] = None,
        show_first_column: Optional[bool] = None,
        show_last_column: Optional[bool] = None,
        show_row_stripes: Optional[bool] = None,
        show_column_stripes: Optional[bool] = None,
    ) -> Dict[str, Any]:
        """Update the table style and banded row/column toggles of an existing Excel Table."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            sheets = [self._get_sheet(entry, sheet_name)] if sheet_name else list(wb.worksheets)

            target_ws = None
            target_tbl = None
            for ws in sheets:
                if table_name in ws.tables:
                    target_ws = ws
                    target_tbl = ws.tables[table_name]
                    break
            if target_tbl is None or target_ws is None:
                available = [
                    f"{ws.title}:{name}" for ws in wb.worksheets for name in ws.tables.keys()
                ]
                raise ValueError(
                    f"Excel table '{table_name}' not found. Available tables: {available}"
                )

            info = target_tbl.tableStyleInfo or TableStyleInfo(
                name="TableStyleMedium9",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
            if style_name is not None:
                info.name = style_name
            if show_first_column is not None:
                info.showFirstColumn = bool(show_first_column)
            if show_last_column is not None:
                info.showLastColumn = bool(show_last_column)
            if show_row_stripes is not None:
                info.showRowStripes = bool(show_row_stripes)
            if show_column_stripes is not None:
                info.showColumnStripes = bool(show_column_stripes)
            target_tbl.tableStyleInfo = info

            await self._save_working_copy(entry, sheet_names=target_ws.title)
            out_tbl = {
                "status": "success",
                "workbook_id": workbook_id,
                "sheet_name": target_ws.title,
                "table_name": target_tbl.name,
                "style": info.name,
                "show_first_column": bool(info.showFirstColumn),
                "show_last_column": bool(info.showLastColumn),
                "show_row_stripes": bool(info.showRowStripes),
                "show_column_stripes": bool(info.showColumnStripes),
            }
        return sanitize_for_json(out_tbl)

    def _parse_chart_range(self, entry: Dict[str, Any], default_ws: Any, data_range: str) -> Tuple[Any, str]:
        raw_range = str(data_range or "").strip()
        data_ws = default_ws
        if "!" in raw_range:
            src_sheet_raw, cell_part = raw_range.rsplit("!", 1)
            src_sheet = src_sheet_raw.strip()
            if src_sheet.startswith("'") and src_sheet.endswith("'") and len(src_sheet) >= 2:
                src_sheet = src_sheet[1:-1].replace("''", "'")
            data_ws = self._get_sheet(entry, src_sheet)
            raw_range = cell_part.strip()
        return data_ws, validate_range_ref(raw_range)

    def _parse_categories_ref(
        self, entry: Dict[str, Any], default_ws: Any, categories_range: str
    ) -> Tuple[Any, str, Reference]:
        """Parse and validate a 1D categories_range into (ws, clean_ref, openpyxl Reference)."""
        cat_ws, clean_cat_ref = self._parse_chart_range(entry, default_ws, categories_range)
        c_min_col, c_min_row, c_max_col, c_max_row = range_boundaries(clean_cat_ref)
        if c_min_col != c_max_col and c_min_row != c_max_row:
            raise ValueError(
                f"categories_range '{categories_range}' must be a single column or single row (1D range)."
            )
        cat_ref = Reference(
            cat_ws, min_col=c_min_col, min_row=c_min_row, max_col=c_max_col, max_row=c_max_row
        )
        return cat_ws, clean_cat_ref, cat_ref

    def _make_chart_value_resolver(
        self, entry: Dict[str, Any], data_ws: Any
    ) -> Callable[[int, int], Any]:
        """Return a (row, col) -> effective_value resolver using cached data_only values and direct =CellRef hops."""
        wb = entry["workbook_object"]
        eval_map = self._get_cached_evaluated_sheet_map(entry, data_ws.title)

        def _resolve(row: int, col: int) -> Any:
            cur_ws = data_ws
            cur_row, cur_col = row, col
            seen = {(cur_ws.title, cur_row, cur_col)}
            for hop in range(5):
                cell_obj = cur_ws._cells.get((cur_row, cur_col))
                raw = cell_obj.value if cell_obj is not None else None
                if not (isinstance(raw, str) and raw.strip().startswith("=")):
                    return raw
                if hop == 0 and isinstance(eval_map, dict):
                    cached = eval_map.get((cur_row, cur_col))
                    if cached is not None:
                        return cached
                match = _DIRECT_CELL_REF_RE.match(raw.strip())
                if not match:
                    return None
                quoted_sh, bare_sh, col_letters, row_str = match.groups()
                target_sh = quoted_sh.replace("''", "'") if quoted_sh else (bare_sh.strip() if bare_sh else None)
                if target_sh:
                    if target_sh not in wb.sheetnames:
                        return None
                    cur_ws = wb[target_sh]
                cur_col = column_index_from_string(col_letters.upper())
                cur_row = int(row_str)
                if not (1 <= cur_col <= 16384 and 1 <= cur_row <= 1048576):
                    return None
                key = (cur_ws.title, cur_row, cur_col)
                if key in seen:
                    return None
                seen.add(key)
            return None

        return _resolve

    @staticmethod
    def _attach_range_to_chart(
        chart: Any,
        data_ws: Any,
        clean_ref: str,
        *,
        categories_ref: Optional[Reference] = None,
        value_resolver: Optional[Callable[[int, int], Any]] = None,
    ) -> int:
        """Bind worksheet range to an openpyxl chart with smart header/category detection or explicit categories_ref. Returns data_row_count."""
        min_col, min_row, max_col, max_row = range_boundaries(clean_ref)

        def _is_formula(v: Any) -> bool:
            return isinstance(v, str) and v.strip().startswith("=")

        def _is_num(v: Any) -> bool:
            return isinstance(v, (int, float)) and not isinstance(v, bool)

        def _is_text(v: Any) -> bool:
            return isinstance(v, str) and bool(v.strip()) and not v.strip().startswith("=")

        def _effective_val(r: int, c: int) -> Any:
            if value_resolver is not None:
                return value_resolver(r, c)
            return data_ws.cell(row=r, column=c).value

        data_row_count = max(1, max_row - min_row)
        if categories_ref is not None:
            if isinstance(chart, ScatterChart):
                if max_row <= min_row:
                    raise ValueError(
                        "scatter chart requires at least 2 rows (header + data) when categories_range is provided."
                    )
                for col_i in range(min_col, max_col + 1):
                    yvals = Reference(data_ws, min_col=col_i, min_row=min_row, max_row=max_row)
                    chart.series.append(Series(yvals, categories_ref, title_from_data=True))
                return data_row_count

            first_row_vals = [
                data_ws.cell(row=min_row, column=c).value
                for c in range(min_col, max_col + 1)
            ]
            first_row_all_formulas = all(_is_formula(v) for v in first_row_vals if v is not None) and any(
                v is not None for v in first_row_vals
            )
            if first_row_all_formulas:
                adj_header_ok = (
                    min_row > 1
                    and any(
                        data_ws.cell(row=min_row - 1, column=c).value is not None
                        for c in range(min_col, max_col + 1)
                    )
                    and not all(
                        _is_formula(data_ws.cell(row=min_row - 1, column=c).value)
                        for c in range(min_col, max_col + 1)
                        if data_ws.cell(row=min_row - 1, column=c).value is not None
                    )
                )
                data_min_row = min_row - 1 if adj_header_ok else min_row
                data_row_count = max(1, max_row - min_row + 1)
                data = Reference(
                    data_ws, min_col=min_col, min_row=data_min_row, max_col=max_col, max_row=max_row
                )
                chart.add_data(data, titles_from_data=adj_header_ok)
            else:
                data = Reference(
                    data_ws, min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row
                )
                chart.add_data(data, titles_from_data=True)
            chart.set_categories(categories_ref)
            return data_row_count

        if isinstance(chart, ScatterChart):
            if max_col <= min_col or max_row <= min_row:
                raise ValueError("scatter chart requires at least 2 columns (X, Y) and 2 rows.")
            xvals = Reference(data_ws, min_col=min_col, min_row=min_row + 1, max_row=max_row)
            for col_i in range(min_col + 1, max_col + 1):
                yvals = Reference(data_ws, min_col=col_i, min_row=min_row, max_row=max_row)
                chart.series.append(Series(yvals, xvals, title_from_data=True))
        elif max_col > min_col and max_row > min_row:
            first_row_vals = [
                data_ws.cell(row=min_row, column=c).value
                for c in range(min_col, max_col + 1)
            ]
            first_row_all_formulas = all(_is_formula(v) for v in first_row_vals if v is not None) and any(
                v is not None for v in first_row_vals
            )

            # Case A: Caller passed data-only matrix (e.g. C4:G8 where Row 4 is all formulas).
            if first_row_all_formulas:
                adj_header_ok = (
                    min_row > 1
                    and any(
                        data_ws.cell(row=min_row - 1, column=c).value is not None
                        for c in range(min_col, max_col + 1)
                    )
                    and not all(
                        _is_formula(data_ws.cell(row=min_row - 1, column=c).value)
                        for c in range(min_col, max_col + 1)
                        if data_ws.cell(row=min_row - 1, column=c).value is not None
                    )
                )

                def _is_adj_cat_cell(r: int, c: int) -> bool:
                    raw_c = data_ws.cell(row=r, column=c).value
                    if raw_c is not None and not _is_formula(raw_c):
                        return True
                    if _is_formula(raw_c):
                        return _is_text(_effective_val(r, c))
                    return False

                adj_cat_ok = min_col > 1 and all(
                    _is_adj_cat_cell(r, min_col - 1) for r in range(min_row, max_row + 1)
                )
                data_min_row = min_row - 1 if adj_header_ok else min_row
                data_row_count = max(1, max_row - min_row + 1)
                data = Reference(
                    data_ws, min_col=min_col, min_row=data_min_row, max_col=max_col, max_row=max_row
                )
                chart.add_data(data, titles_from_data=adj_header_ok)
                if adj_cat_ok:
                    cats = Reference(
                        data_ws, min_col=min_col - 1, min_row=min_row, max_row=max_row
                    )
                    chart.set_categories(cats)
            else:
                first_col_raw = [
                    data_ws.cell(row=r, column=min_col).value
                    for r in range(min_row + 1, max_row + 1)
                ]
                first_col_eff = [
                    _effective_val(r, min_col)
                    for r in range(min_row + 1, max_row + 1)
                ]
                body_vals = [
                    data_ws.cell(row=r, column=c).value
                    for r in range(min_row + 1, max_row + 1)
                    for c in range(min_col + 1, max_col + 1)
                ]
                has_text_labels = any(_is_text(v) for v in first_col_eff)
                has_numeric_vals = any(_is_num(v) for v in first_col_eff)
                first_col_is_cat = (has_text_labels and not has_numeric_vals) or (
                    has_numeric_vals
                    and not any(_is_formula(v) for v in first_col_raw)
                    and any(_is_formula(v) for v in body_vals)
                )
                if first_col_is_cat:
                    data = Reference(
                        data_ws, min_col=min_col + 1, min_row=min_row, max_col=max_col, max_row=max_row
                    )
                    cats = Reference(
                        data_ws, min_col=min_col, min_row=min_row + 1, max_row=max_row
                    )
                    chart.add_data(data, titles_from_data=True)
                    chart.set_categories(cats)
                else:
                    data = Reference(
                        data_ws, min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row
                    )
                    chart.add_data(data, titles_from_data=True)
        else:
            data = Reference(
                data_ws, min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row
            )
            chart.add_data(data, titles_from_data=True)
        return data_row_count

    def _build_excel_chart_object(
        self,
        entry: Dict[str, Any],
        ws: Any,
        *,
        chart_type: str,
        data_range: str,
        categories_range: Optional[str] = None,
        smooth: Optional[bool] = None,
        chart_title: str = "",
        theme: Optional[str] = None,
        colors: Optional[List[str]] = None,
        width: Optional[float] = None,
        height: Optional[float] = None,
        x_axis_title: Optional[str] = None,
        y_axis_title: Optional[str] = None,
        y_axis_format: Optional[str] = None,
        y_axis_min: Optional[float] = None,
        y_axis_max: Optional[float] = None,
        legend_position: Optional[str] = None,
        show_data_labels: Optional[bool] = None,
        data_label_format: Optional[str] = None,
        secondary_data_range: Optional[str] = None,
        secondary_chart_type: str = "line_markers",
        secondary_y_axis_title: Optional[str] = None,
        secondary_y_axis_format: Optional[str] = None,
        secondary_y_axis_min: Optional[float] = None,
        secondary_y_axis_max: Optional[float] = None,
    ) -> Tuple[Any, str, Any, str, Any, List[str], float, float, Optional[str]]:
        """Build a Mac-Excel-safe openpyxl chart (including optional combo secondary axis and explicit categories_range)."""
        custom_hexes = validate_custom_colors(colors)
        chart_theme = get_theme(theme, custom_colors=custom_hexes or None)
        w_in_opt, h_in_opt = _validate_chart_dimensions(width, height)
        w_in = w_in_opt if w_in_opt is not None else _DEFAULT_CHART_WIDTH_IN
        h_in = h_in_opt if h_in_opt is not None else _DEFAULT_CHART_HEIGHT_IN

        data_ws, clean_ref = self._parse_chart_range(entry, ws, data_range)
        cat_ref: Optional[Reference] = None
        clean_cat_ref: Optional[str] = None
        if categories_range:
            cat_ws, clean_cat_only, cat_ref = self._parse_categories_ref(entry, data_ws, categories_range)
            clean_cat_ref = (
                f"'{cat_ws.title}'!{clean_cat_only}" if cat_ws.title != ws.title else clean_cat_only
            )

        chart, chart_key = _instantiate_openpyxl_chart(chart_type)

        chart.width = round(w_in * _CM_PER_INCH, 3)
        chart.height = round(h_in * _CM_PER_INCH, 3)
        chart.roundedCorners = False
        chart.graphical_properties = GraphicalProperties(
            solidFill="FFFFFF",
            ln=LineProperties(solidFill=chart_theme.card_border, w=6350),
        )
        if chart_title:
            chart.title = chart_title
            if hasattr(chart.title, "overlay"):
                chart.title.overlay = False
        if hasattr(chart, "legend") and chart.legend is not None:
            chart.legend.position = "b"
            chart.legend.overlay = False
        is_horiz_bar = isinstance(chart, BarChart) and getattr(chart, "type", "col") == "bar"
        if hasattr(chart, "x_axis") and chart.x_axis is not None:
            chart.x_axis.delete = False
            chart.x_axis.axPos = "l" if is_horiz_bar else "b"
            chart.x_axis.tickLblPos = "low"
            chart.x_axis.majorGridlines = None
        if hasattr(chart, "y_axis") and chart.y_axis is not None:
            chart.y_axis.delete = False
            chart.y_axis.axPos = "b" if is_horiz_bar else "l"
            chart.y_axis.crosses = "autoZero"
            if chart.y_axis.majorGridlines is not None:
                chart.y_axis.majorGridlines.spPr = GraphicalProperties(
                    ln=LineProperties(solidFill=chart_theme.gridline, w=6350)
                )

        val_resolver = None if cat_ref is not None else self._make_chart_value_resolver(entry, data_ws)
        data_row_count = self._attach_range_to_chart(
            chart, data_ws, clean_ref, categories_ref=cat_ref, value_resolver=val_resolver
        )

        sec_key_applied: Optional[str] = None
        # Optional combo secondary-axis overlay (strictly Mac Excel OOXML-safe axId/crossAx/axPos)
        if secondary_data_range:
            if not isinstance(chart, (BarChart, LineChart, AreaChart)) or (
                isinstance(chart, BarChart) and getattr(chart, "type", "col") == "bar"
            ):
                raise ValueError(
                    f"secondary_data_range (combo secondary axis) requires a vertical column, line, or area primary chart (got '{chart_key}')."
                )
            sec_ws, sec_ref = self._parse_chart_range(entry, ws, secondary_data_range)
            sec_chart, sec_key = _instantiate_openpyxl_chart(secondary_chart_type or "line_markers")
            sec_key_applied = sec_key
            if not isinstance(sec_chart, (BarChart, LineChart, AreaChart)) or (
                isinstance(sec_chart, BarChart) and getattr(sec_chart, "type", "col") == "bar"
            ):
                raise ValueError(
                    f"secondary_chart_type '{secondary_chart_type}' must be a vertical column, line, or area chart (e.g. 'line_markers', 'line', 'column', 'area')."
                )
            sec_resolver = None if cat_ref is not None else self._make_chart_value_resolver(entry, sec_ws)
            self._attach_range_to_chart(
                sec_chart, sec_ws, sec_ref, categories_ref=cat_ref, value_resolver=sec_resolver
            )
            # Mac Excel OOXML invariant: primary y_axis stays left (axPos="l", crosses="autoZero");
            # secondary y_axis sits right (axId=200, crossAx=primary x_axis.axId, axPos="r", crosses="max").
            chart.y_axis.axPos = "l"
            chart.y_axis.crosses = "autoZero"
            sec_chart.y_axis.axId = 200
            sec_chart.y_axis.crossAx = chart.x_axis.axId
            sec_chart.y_axis.axPos = "r"
            sec_chart.y_axis.crosses = "max"
            sec_chart.y_axis.delete = False
            sec_chart.y_axis.majorGridlines = None
            chart += sec_chart

        palette = list(chart_theme.series)
        _apply_chart_palette(
            chart,
            palette,
            chart_key=chart_key,
            data_row_count=data_row_count,
            offset=0,
            secondary_chart_key=sec_key_applied,
            smooth=smooth,
        )

        # Preserve legend if combo or multi-series unless caller explicitly sets legend_position
        total_series = len(chart.series) + sum(len(sub.series) for sub in _secondary_charts(chart))
        if legend_position is None and total_series == 1 and not isinstance(chart, (PieChart, DoughnutChart)):
            chart.legend = None

        _apply_chart_axes(
            chart,
            x_axis_title=x_axis_title,
            y_axis_title=y_axis_title,
            y_axis_format=y_axis_format,
            y_axis_min=y_axis_min,
            y_axis_max=y_axis_max,
            secondary_y_axis_title=secondary_y_axis_title,
            secondary_y_axis_format=secondary_y_axis_format,
            secondary_y_axis_min=secondary_y_axis_min,
            secondary_y_axis_max=secondary_y_axis_max,
        )
        _apply_chart_legend_and_labels(
            chart,
            legend_position=legend_position,
            show_data_labels=show_data_labels if show_data_labels else None,
            data_label_format=data_label_format,
        )

        return chart, chart_key, data_ws, clean_ref, chart_theme, palette, round(w_in, 2), round(h_in, 2), clean_cat_ref

    def _resolve_excel_chart(
        self,
        entry: Dict[str, Any],
        sheet_name: Optional[str],
        chart_id: Optional[str],
    ) -> Tuple[Any, int, Any, str]:
        """Resolve (ws, zero_based_index, chart_obj, canonical_chart_id) by chart_id, index, title, or auto-resolve."""
        wb = entry["workbook_object"]
        raw_cid = str(chart_id).strip() if chart_id is not None else ""

        # If chart_id contains 'SheetName!chart_N', split sheet prefix automatically
        target_sheet_name = sheet_name
        local_cid = raw_cid
        if "!" in raw_cid and not target_sheet_name:
            sh_part, tail_part = raw_cid.rsplit("!", 1)
            target_sheet_name = sh_part.strip().strip("'")
            local_cid = tail_part.strip()
        elif "!" in raw_cid and target_sheet_name:
            _, tail_part = raw_cid.rsplit("!", 1)
            local_cid = tail_part.strip()

        candidate_sheets = [self._get_sheet(entry, target_sheet_name)] if target_sheet_name else list(wb.worksheets)
        matches: List[Tuple[Any, int, Any, str]] = []
        all_ids: List[str] = []

        for ws in candidate_sheets:
            charts = getattr(ws, "_charts", None) or []
            for idx, ch in enumerate(charts):
                canon_id = f"{ws.title}!chart_{idx + 1}"
                all_ids.append(canon_id)
                if not raw_cid:
                    matches.append((ws, idx, ch, canon_id))
                    continue
                if raw_cid.lower() == canon_id.lower() or local_cid.lower() == f"chart_{idx + 1}":
                    return ws, idx, ch, canon_id
                if local_cid.isdigit() and int(local_cid) == idx + 1:
                    matches.append((ws, idx, ch, canon_id))
                    continue
                title_txt = _extract_chart_title(ch)
                if title_txt and title_txt.lower() == raw_cid.lower():
                    matches.append((ws, idx, ch, canon_id))

        if len(matches) == 1:
            return matches[0]
        if not all_ids:
            scope = f"sheet '{target_sheet_name}'" if target_sheet_name else "workbook"
            raise ValueError(f"No charts found in {scope}.")
        if not matches:
            raise ValueError(
                f"Chart '{chart_id}' not found. Available charts: {', '.join(all_ids)}. "
                "Call excel_chart_list to see all chart_ids."
            )
        matched_ids = ", ".join(m[3] for m in matches)
        raise ValueError(
            f"Ambiguous chart selector ({chart_id!r}); matches: {matched_ids}. "
            "Pass an explicit chart_id (e.g. 'Summary!chart_1') or specify sheet_name."
        )

    async def create_chart(
        self,
        workbook_id: str,
        sheet_name: Optional[str],
        chart_type: str,
        data_range: str,
        chart_title: str = "",
        position: str = "E5",
        theme: Optional[str] = None,
        colors: Optional[List[str]] = None,
        width: Optional[float] = None,
        height: Optional[float] = None,
        x_axis_title: Optional[str] = None,
        y_axis_title: Optional[str] = None,
        y_axis_format: Optional[str] = None,
        y_axis_min: Optional[float] = None,
        y_axis_max: Optional[float] = None,
        legend_position: Optional[str] = None,
        show_data_labels: bool = False,
        data_label_format: Optional[str] = None,
        secondary_data_range: Optional[str] = None,
        secondary_chart_type: str = "line_markers",
        secondary_y_axis_title: Optional[str] = None,
        secondary_y_axis_format: Optional[str] = None,
        secondary_y_axis_min: Optional[float] = None,
        secondary_y_axis_max: Optional[float] = None,
        categories_range: Optional[str] = None,
        smooth: Optional[bool] = None,
    ) -> Dict[str, Any]:
        """Create an executive-styled Excel chart with optional explicit categories_range, line smoothing control, custom hex palette, inch sizing, axis labels/bounds/formats, data labels, and combo secondary axis."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        clean_pos = validate_cell_ref(position)

        async with self._get_wb_lock(workbook_id):
            ws = self._get_sheet(entry, sheet_name)
            chart, chart_key, data_ws, clean_ref, chart_theme, palette, w_in, h_in, clean_cat_ref = self._build_excel_chart_object(
                entry,
                ws,
                chart_type=chart_type,
                data_range=data_range,
                categories_range=categories_range,
                smooth=smooth,
                chart_title=chart_title,
                theme=theme,
                colors=colors,
                width=width,
                height=height,
                x_axis_title=x_axis_title,
                y_axis_title=y_axis_title,
                y_axis_format=y_axis_format,
                y_axis_min=y_axis_min,
                y_axis_max=y_axis_max,
                legend_position=legend_position,
                show_data_labels=show_data_labels,
                data_label_format=data_label_format,
                secondary_data_range=secondary_data_range,
                secondary_chart_type=secondary_chart_type,
                secondary_y_axis_title=secondary_y_axis_title,
                secondary_y_axis_format=secondary_y_axis_format,
                secondary_y_axis_min=secondary_y_axis_min,
                secondary_y_axis_max=secondary_y_axis_max,
            )

            ws.add_chart(chart, clean_pos)
            chart_idx = len(getattr(ws, "_charts", []))
            chart_id = f"{ws.title}!chart_{chart_idx}"

            await self._save_working_copy(entry, sheet_names=ws.title)
            sheet_title = ws.title
            src_title = data_ws.title
            has_secondary = bool(_secondary_charts(chart))

        out = {
            "status": "success",
            "workbook_id": workbook_id,
            "chart_id": chart_id,
            "sheet_name": sheet_title,
            "source_sheet": src_title,
            "chart_type": f"combo_{chart_key}" if has_secondary else chart_key,
            "theme": chart_theme.name,
            "colors": [f"#{c}" for c in palette],
            "position": clean_pos,
            "width_in": w_in,
            "height_in": h_in,
            "data_range": clean_ref,
            "has_secondary_axis": has_secondary,
        }
        if clean_cat_ref:
            out["categories_range"] = clean_cat_ref
        return sanitize_for_json(out)

    async def list_charts(
        self,
        workbook_id: str,
        sheet_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        """List all charts in an active workbook (or a single sheet) with chart_id, type, title, position, size, and series count."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            sheets = [self._get_sheet(entry, sheet_name)] if sheet_name else list(wb.worksheets)
            items: List[Dict[str, Any]] = []
            for ws in sheets:
                for idx, ch in enumerate(getattr(ws, "_charts", None) or [], start=1):
                    pos, w_in, h_in = _extract_chart_anchor_and_size(ch)
                    sub_charts = _secondary_charts(ch)
                    ser_count = len(getattr(ch, "series", None) or []) + sum(
                        len(getattr(sc, "series", None) or []) for sc in sub_charts
                    )
                    items.append({
                        "chart_id": f"{ws.title}!chart_{idx}",
                        "sheet_name": ws.title,
                        "chart_index": idx,
                        "chart_type": _infer_chart_type_name(ch),
                        "title": _extract_chart_title(ch),
                        "position": pos,
                        "width_in": w_in,
                        "height_in": h_in,
                        "series_count": ser_count,
                        "has_secondary_axis": bool(sub_charts),
                    })
        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": sheet_name,
            "chart_count": len(items),
            "charts": items,
        })

    async def inspect_chart(
        self,
        workbook_id: str,
        sheet_name: Optional[str] = None,
        chart_id: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Inspect full details of a single Excel chart: series refs/colors, axes, bounds, legend, data labels, position, and size."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            ws, idx, ch, canon_id = self._resolve_excel_chart(entry, sheet_name, chart_id)
            pos, w_in, h_in = _extract_chart_anchor_and_size(ch)
            series_list = _extract_series_info(ch, axis_label="primary")
            sub_charts = _secondary_charts(ch)
            for sc in sub_charts:
                series_list.extend(_extract_series_info(sc, axis_label="secondary"))

            x_ax = getattr(ch, "x_axis", None)
            y_ax = getattr(ch, "y_axis", None)
            sec_y_ax = getattr(sub_charts[0], "y_axis", None) if sub_charts else None
            legend_obj = getattr(ch, "legend", None)
            dl_obj = getattr(ch, "dataLabels", None)

            def _extract_num_fmt(raw_nf: Any) -> Optional[str]:
                if raw_nf is None:
                    return None
                fc = getattr(raw_nf, "formatCode", None)
                return str(fc) if fc is not None else str(raw_nf)

            def _axis_summary(ax: Any) -> Optional[Dict[str, Any]]:
                if ax is None:
                    return None
                sc = getattr(ax, "scaling", None)
                return {
                    "title": _extract_axis_title(ax),
                    "number_format": _extract_num_fmt(getattr(ax, "number_format", None)),
                    "min": getattr(sc, "min", None) if sc is not None else None,
                    "max": getattr(sc, "max", None) if sc is not None else None,
                    "ax_pos": getattr(ax, "axPos", None),
                }

            detail = {
                "status": "success",
                "workbook_id": workbook_id,
                "chart_id": canon_id,
                "sheet_name": ws.title,
                "chart_index": idx + 1,
                "chart_type": _infer_chart_type_name(ch),
                "title": _extract_chart_title(ch),
                "position": pos,
                "width_in": w_in,
                "height_in": h_in,
                "legend_position": getattr(legend_obj, "position", "none") if legend_obj is not None else "none",
                "show_data_labels": bool(dl_obj is not None and (getattr(dl_obj, "showVal", False) or getattr(dl_obj, "showPercent", False))),
                "data_label_format": _extract_num_fmt(getattr(dl_obj, "numFmt", None)) if dl_obj is not None else None,
                "x_axis": _axis_summary(x_ax),
                "y_axis": _axis_summary(y_ax),
                "secondary_y_axis": _axis_summary(sec_y_ax),
                "has_secondary_axis": bool(sub_charts),
                "series": series_list,
            }
        return sanitize_for_json(detail)

    async def update_chart(
        self,
        workbook_id: str,
        sheet_name: Optional[str] = None,
        chart_id: Optional[str] = None,
        chart_type: Optional[str] = None,
        data_range: Optional[str] = None,
        chart_title: Optional[str] = None,
        position: Optional[str] = None,
        width: Optional[float] = None,
        height: Optional[float] = None,
        theme: Optional[str] = None,
        colors: Optional[List[str]] = None,
        x_axis_title: Optional[str] = None,
        y_axis_title: Optional[str] = None,
        y_axis_format: Optional[str] = None,
        y_axis_min: Optional[float] = None,
        y_axis_max: Optional[float] = None,
        legend_position: Optional[str] = None,
        show_data_labels: Optional[bool] = None,
        data_label_format: Optional[str] = None,
        secondary_data_range: Optional[str] = None,
        secondary_chart_type: Optional[str] = None,
        secondary_y_axis_title: Optional[str] = None,
        secondary_y_axis_format: Optional[str] = None,
        secondary_y_axis_min: Optional[float] = None,
        secondary_y_axis_max: Optional[float] = None,
        categories_range: Optional[str] = None,
        smooth: Optional[bool] = None,
    ) -> Dict[str, Any]:
        """Update an existing Excel chart in place (title, categories_range, smooth, palette/theme, size, position, axes, legend, data labels, or rebuild with new type/range)."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        w_in_opt, h_in_opt = _validate_chart_dimensions(width, height)
        custom_hexes = validate_custom_colors(colors)
        clean_pos_opt = validate_cell_ref(position) if position is not None else None

        async with self._get_wb_lock(workbook_id):
            ws, idx, ch, canon_id = self._resolve_excel_chart(entry, sheet_name, chart_id)
            cur_pos, cur_w_in, cur_h_in = _extract_chart_anchor_and_size(ch)

            eff_pos = clean_pos_opt or cur_pos
            eff_w_in = w_in_opt if w_in_opt is not None else cur_w_in
            eff_h_in = h_in_opt if h_in_opt is not None else cur_h_in
            clean_cat_ref: Optional[str] = None

            # Rebuild chart in the same slot if caller changes chart_type, data_range, or secondary_data_range
            if chart_type is not None or data_range is not None or secondary_data_range is not None:
                if data_range is None:
                    raise ValueError(
                        "Changing chart_type or adding secondary_data_range requires data_range to bind the rebuilt chart."
                    )
                eff_type = chart_type or _infer_chart_type_name(ch).removeprefix("combo_")
                eff_title = chart_title if chart_title is not None else _extract_chart_title(ch)
                new_ch, _, _, _, _, applied_palette, eff_w_in, eff_h_in, clean_cat_ref = self._build_excel_chart_object(
                    entry,
                    ws,
                    chart_type=eff_type,
                    data_range=data_range,
                    categories_range=categories_range,
                    smooth=smooth,
                    chart_title=eff_title,
                    theme=theme,
                    colors=colors,
                    width=eff_w_in,
                    height=eff_h_in,
                    x_axis_title=x_axis_title if x_axis_title is not None else _extract_axis_title(getattr(ch, "x_axis", None)) or None,
                    y_axis_title=y_axis_title if y_axis_title is not None else _extract_axis_title(getattr(ch, "y_axis", None)) or None,
                    y_axis_format=y_axis_format,
                    y_axis_min=y_axis_min,
                    y_axis_max=y_axis_max,
                    legend_position=legend_position,
                    show_data_labels=show_data_labels,
                    data_label_format=data_label_format,
                    secondary_data_range=secondary_data_range,
                    secondary_chart_type=secondary_chart_type or "line_markers",
                    secondary_y_axis_title=secondary_y_axis_title,
                    secondary_y_axis_format=secondary_y_axis_format,
                    secondary_y_axis_min=secondary_y_axis_min,
                    secondary_y_axis_max=secondary_y_axis_max,
                )
                new_ch.anchor = eff_pos
                ws._charts[idx] = new_ch
                ch = new_ch
            else:
                # In-place mutation preserving existing series references and anchor when untouched
                if categories_range is not None:
                    cat_ws, clean_cat_only, cat_ref = self._parse_categories_ref(entry, ws, categories_range)
                    clean_cat_ref = (
                        f"'{cat_ws.title}'!{clean_cat_only}" if cat_ws.title != ws.title else clean_cat_only
                    )
                    if isinstance(ch, ScatterChart):
                        for ser in getattr(ch, "series", None) or []:
                            ser.xVal = AxDataSource(numRef=NumRef(f=str(cat_ref)))
                    else:
                        ch.set_categories(cat_ref)
                        for sub in _secondary_charts(ch):
                            sub.set_categories(cat_ref)

                if chart_title is not None:
                    ch.title = chart_title if chart_title else None
                    if ch.title is not None and hasattr(ch.title, "overlay"):
                        ch.title.overlay = False

                # Critical Mac Excel safety: openpyxl._check_anchor ignores chart.width/height when
                # chart.anchor is already an _AnchorBase (OneCellAnchor/TwoCellAnchor) from load_workbook.
                # Resetting anchor to the validated cell coordinate string forces a clean OneCellAnchor.
                if clean_pos_opt is not None or w_in_opt is not None or h_in_opt is not None:
                    ch.width = round(eff_w_in * _CM_PER_INCH, 3)
                    ch.height = round(eff_h_in * _CM_PER_INCH, 3)
                    ch.anchor = eff_pos

                applied_palette: List[str] = []
                if theme is not None or custom_hexes:
                    chart_theme = get_theme(theme, custom_colors=custom_hexes or None)
                    applied_palette = list(chart_theme.series)
                    ch.graphical_properties = GraphicalProperties(
                        solidFill="FFFFFF",
                        ln=LineProperties(solidFill=chart_theme.card_border, w=6350),
                    )
                    if hasattr(ch, "y_axis") and ch.y_axis is not None and ch.y_axis.majorGridlines is not None:
                        ch.y_axis.majorGridlines.spPr = GraphicalProperties(
                            ln=LineProperties(solidFill=chart_theme.gridline, w=6350)
                        )
                    _apply_chart_palette(ch, applied_palette, chart_key=_infer_chart_type_name(ch), smooth=smooth)
                elif smooth is not None:
                    for tgt in [ch] + _secondary_charts(ch):
                        if isinstance(tgt, LineChart):
                            for ser in getattr(tgt, "series", None) or []:
                                ser.smooth = bool(smooth)

                _apply_chart_axes(
                    ch,
                    x_axis_title=x_axis_title,
                    y_axis_title=y_axis_title,
                    y_axis_format=y_axis_format,
                    y_axis_min=y_axis_min,
                    y_axis_max=y_axis_max,
                    secondary_y_axis_title=secondary_y_axis_title,
                    secondary_y_axis_format=secondary_y_axis_format,
                    secondary_y_axis_min=secondary_y_axis_min,
                    secondary_y_axis_max=secondary_y_axis_max,
                )
                _apply_chart_legend_and_labels(
                    ch,
                    legend_position=legend_position,
                    show_data_labels=show_data_labels,
                    data_label_format=data_label_format,
                )

            await self._save_working_copy(entry, sheet_names=ws.title)
            final_pos, final_w, final_h = _extract_chart_anchor_and_size(ch)
            out = {
                "status": "success",
                "workbook_id": workbook_id,
                "chart_id": canon_id,
                "sheet_name": ws.title,
                "chart_type": _infer_chart_type_name(ch),
                "title": _extract_chart_title(ch),
                "position": final_pos,
                "width_in": final_w,
                "height_in": final_h,
                "has_secondary_axis": bool(_secondary_charts(ch)),
            }
            if applied_palette:
                out["colors"] = [f"#{c}" for c in applied_palette]
            if clean_cat_ref:
                out["categories_range"] = clean_cat_ref
        return sanitize_for_json(out)

    async def delete_chart(
        self,
        workbook_id: str,
        sheet_name: Optional[str] = None,
        chart_id: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Delete an existing chart from an active Excel workbook."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            ws, idx, _, canon_id = self._resolve_excel_chart(entry, sheet_name, chart_id)
            ws._charts.pop(idx)
            remaining = len(getattr(ws, "_charts", None) or [])
            await self._save_working_copy(entry, sheet_names=ws.title)
        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "deleted_chart_id": canon_id,
            "sheet_name": ws.title,
            "remaining_charts_on_sheet": remaining,
        })

    async def add_data_validation(
        self,
        workbook_id: str,
        sheet_name: Optional[str],
        cell_range: str,
        validation_type: str,
        formula1: Any = None,
        formula2: Any = None,
        operator: Optional[str] = None,
        allow_blank: bool = True,
        prompt_title: Optional[str] = None,
        prompt: Optional[str] = None,
        error_title: Optional[str] = None,
        error: Optional[str] = None,
        error_style: str = "stop",
        show_dropdown: bool = True,
    ) -> Dict[str, Any]:
        """Add an Excel data validation rule (list, whole, decimal, date, time, textLength, custom)."""
        valid_types = {"list", "whole", "decimal", "date", "time", "textLength", "custom"}
        vtype = str(validation_type).strip()
        if vtype not in valid_types:
            raise ValueError(
                f"Unsupported validation_type '{validation_type}'. Use one of {sorted(valid_types)}."
            )

        valid_operators = {
            "between", "notBetween", "equal", "notEqual",
            "lessThan", "lessThanOrEqual", "greaterThan", "greaterThanOrEqual",
        }
        if operator is not None and operator not in valid_operators:
            raise ValueError(
                f"Unsupported operator '{operator}'. Use one of {sorted(valid_operators)}."
            )

        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            ws = self._get_sheet(entry, sheet_name)
            raw_tokens = [tok for tok in re.split(r"[\s,]+", str(cell_range or "").strip()) if tok]
            if not raw_tokens:
                raise ValueError("cell_range must be a non-empty cell or range reference (e.g. 'E226' or 'K197:K201 K206:K222').")
            normalized_tokens: List[str] = []
            for tok in raw_tokens:
                _, _, _, _, norm_tok = self._resolve_format_bounds(ws, tok)
                if norm_tok not in normalized_tokens:
                    normalized_tokens.append(norm_tok)
            normalized_ref = " ".join(normalized_tokens)

            # Format formula1 cleanly for 'list' validations (both Python lists and comma-separated strings)
            f1_str: Optional[str] = None
            if formula1 is not None:
                if vtype == "list" and isinstance(formula1, (list, tuple)):
                    joined = ",".join(str(item).replace('"', "") for item in formula1)
                    f1_str = f'"{joined}"'
                else:
                    f1_str = str(formula1).strip()
                    if f1_str.startswith("="):
                        f1_str = self._normalize_formula_sheet_refs(wb, f1_str)
                    elif vtype == "list" and f1_str and not (f1_str.startswith('"') and f1_str.endswith('"')):
                        # Excel OOXML requires literal dropdown lists to be double-quoted ("Base,Upside,Downside");
                        # leave range references (e.g. "Sheet1!A1:A3" or "$A$1:$A$3") unquoted, while still quoting
                        # comma-separated literals containing '!' (e.g. "Yes!,No!").
                        is_sheet_ref = bool(_SHEET_REF_FORMULA_RE.match(f1_str))
                        looks_like_range = is_sheet_ref or (":" in f1_str and "," not in f1_str)
                        if not looks_like_range:
                            f1_str = f'"{f1_str.replace(chr(34), "")}"'
                        elif is_sheet_ref:
                            f1_str = self._normalize_formula_sheet_refs(wb, "=" + f1_str)[1:]
                    elif f1_str and has_cross_sheet_ref(f1_str):
                        f1_str = self._normalize_formula_sheet_refs(wb, "=" + f1_str)[1:]

            f2_str: Optional[str] = str(formula2).strip() if formula2 is not None else None
            if f2_str and f2_str.startswith("="):
                f2_str = self._normalize_formula_sheet_refs(wb, f2_str)
            elif f2_str and has_cross_sheet_ref(f2_str):
                f2_str = self._normalize_formula_sheet_refs(wb, "=" + f2_str)[1:]

            is_cross_sheet = has_cross_sheet_ref(f1_str) or has_cross_sheet_ref(f2_str)
            safe_error_style = error_style if error_style in ("stop", "warning", "information") else "stop"

            # Prune matching range tokens from both standard and x14 stores to prevent duplicate/conflicting rules
            target_token_set = {_norm_dv_token(t) for t in normalized_tokens}
            _, prev_uid = _prune_dv_tokens(ws, wb, target_token_set)

            if is_cross_sheet:
                ext_entry = ensure_sheet_ext_entry(wb, ws.title)
                x14_list: List[Dict[str, Any]] = ext_entry["x14_dvs"]
                clean_f1 = f1_str[1:] if (f1_str and f1_str.startswith("=")) else f1_str
                clean_f2 = f2_str[1:] if (f2_str and f2_str.startswith("=")) else f2_str
                new_rule: Dict[str, Any] = {
                    "type": vtype,
                    "operator": operator,
                    "allow_blank": bool(allow_blank),
                    "show_dropdown": bool(show_dropdown) if vtype == "list" else True,
                    "show_input_message": bool(prompt_title or prompt),
                    "show_error_message": True,
                    "error_style": safe_error_style,
                    "prompt_title": str(prompt_title) if prompt_title is not None else None,
                    "prompt": str(prompt) if prompt is not None else None,
                    "error_title": str(error_title) if error_title is not None else None,
                    "error": str(error) if error is not None else None,
                    "formula1": clean_f1,
                    "formula2": clean_f2,
                    "sqref": normalized_ref,
                    "uid": prev_uid or _new_guid(),
                }
                x14_list.append(new_rule)
                f1_str = clean_f1
                f2_str = clean_f2
            else:
                # Note: openpyxl's showDropDown is inverted in OOXML (False shows the dropdown arrow!)
                dv = DataValidation(
                    type=vtype,
                    operator=operator,
                    formula1=f1_str,
                    formula2=f2_str,
                    allow_blank=bool(allow_blank),
                    showDropDown=(not bool(show_dropdown)) if vtype == "list" else None,
                    errorStyle=safe_error_style,
                )
                if prompt_title or prompt:
                    dv.showInputMessage = True
                    if prompt_title:
                        dv.promptTitle = str(prompt_title)
                    if prompt:
                        dv.prompt = str(prompt)
                if error_title or error:
                    dv.showErrorMessage = True
                    if error_title:
                        dv.errorTitle = str(error_title)
                    if error:
                        dv.error = str(error)

                ws.add_data_validation(dv)
                for tok in normalized_tokens:
                    dv.add(tok)

            await self._save_working_copy(entry, sheet_names=ws.title)
            sheet_title = ws.title
            total_dvs = len(ws.data_validations.dataValidation) + len(get_sheet_x14_dvs(wb, ws.title))

        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": sheet_title,
            "range": normalized_ref,
            "validation_type": vtype,
            "operator": operator,
            "formula1": f1_str,
            "formula2": f2_str,
            "allow_blank": bool(allow_blank),
            "extension": is_cross_sheet,
            "total_validations_on_sheet": total_dvs,
        })

    async def list_data_validations(
        self,
        workbook_id: str,
        sheet_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        """List all data validation rules (standard and x14 cross-sheet) defined on a worksheet."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]

        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            ws = self._get_sheet(entry, sheet_name)
            sheet_title = ws.title
            rules = []
            for idx, dv in enumerate(ws.data_validations.dataValidation):
                rules.append({
                    "index": idx,
                    "type": dv.type,
                    "operator": dv.operator,
                    "formula1": dv.formula1,
                    "formula2": dv.formula2,
                    "ranges": str(dv.sqref),
                    "allow_blank": bool(dv.allow_blank),
                    "prompt_title": dv.promptTitle,
                    "prompt": dv.prompt,
                    "error_title": dv.errorTitle,
                    "error": dv.error,
                    "error_style": dv.errorStyle,
                })
            for xrule in get_sheet_x14_dvs(wb, sheet_title):
                rules.append({
                    "index": len(rules),
                    "type": xrule.get("type"),
                    "operator": xrule.get("operator"),
                    "formula1": xrule.get("formula1"),
                    "formula2": xrule.get("formula2"),
                    "ranges": xrule.get("sqref"),
                    "allow_blank": bool(xrule.get("allow_blank")),
                    "prompt_title": xrule.get("prompt_title"),
                    "prompt": xrule.get("prompt"),
                    "error_title": xrule.get("error_title"),
                    "error": xrule.get("error"),
                    "error_style": xrule.get("error_style"),
                    "extension": True,
                })

        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": sheet_title,
            "count": len(rules),
            "validations": rules,
        })

    async def clear_data_validations(
        self,
        workbook_id: str,
        sheet_name: Optional[str] = None,
        cell_range: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Clear all data validations (standard and x14) on a sheet, or only rules matching a specific range."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            ws = self._get_sheet(entry, sheet_name)
            existing = list(ws.data_validations.dataValidation)
            x14_existing = get_sheet_x14_dvs(wb, ws.title)
            clean_range = str(cell_range or "").strip()

            if not clean_range:
                removed = len(existing) + len(x14_existing)
                ws.data_validations.dataValidation = []
                if x14_existing:
                    x14_existing.clear()
            else:
                raw_tokens = [tok for tok in re.split(r"[\s,]+", clean_range) if tok]
                if not raw_tokens:
                    raise ValueError("cell_range must contain at least one valid cell or range reference.")
                target_tokens = set()
                for tok in raw_tokens:
                    _, _, _, _, norm_tok = self._resolve_format_bounds(ws, tok)
                    target_tokens.add(_norm_dv_token(norm_tok))
                removed, _ = _prune_dv_tokens(ws, wb, target_tokens)

            await self._save_working_copy(entry, sheet_names=ws.title)
            sheet_title = ws.title
            rem_count = len(ws.data_validations.dataValidation) + len(get_sheet_x14_dvs(wb, ws.title))
        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": sheet_title,
            "removed_count": removed,
            "remaining_count": rem_count,
        })
