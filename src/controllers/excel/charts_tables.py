"""Excel Tables (ListObjects), Charts, and Data Validation management."""

import re
from typing import Any, Dict, List, Optional, Tuple

from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, PieChart, Reference, ScatterChart, Series
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties

from charts.design_system import get_theme
from openpyxl.utils import range_boundaries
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

    async def create_chart(
        self,
        workbook_id: str,
        sheet_name: Optional[str],
        chart_type: str,
        data_range: str,
        chart_title: str = "",
        position: str = "E5",
        theme: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Create an executive-styled Excel chart (bar/column/stacked/100%, line/markers/smooth, area/stacked, scatter/scatter_lines, pie, doughnut) from a worksheet range. Default theme='executive_petrol'."""
        chart_theme = get_theme(theme)
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            ws = self._get_sheet(entry, sheet_name)
            raw_range = str(data_range or "").strip()
            data_ws = ws
            if "!" in raw_range:
                src_sheet_raw, cell_part = raw_range.rsplit("!", 1)
                src_sheet = src_sheet_raw.strip()
                if src_sheet.startswith("'") and src_sheet.endswith("'") and len(src_sheet) >= 2:
                    src_sheet = src_sheet[1:-1].replace("''", "'")
                data_ws = self._get_sheet(entry, src_sheet)
                raw_range = cell_part.strip()
            clean_ref = validate_range_ref(raw_range)
            clean_pos = validate_cell_ref(position)

            min_col, min_row, max_col, max_row = range_boundaries(clean_ref)

            chart_key = chart_type.strip().lower().replace("-", "_").replace(" ", "_")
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
                    f"Unsupported chart type: '{chart_type}'. Use bar, column, bar_clustered, column_stacked, line, area, scatter, pie, or doughnut."
                )

            chart.width = 20
            chart.height = 12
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
            if hasattr(chart, "x_axis") and chart.x_axis is not None:
                chart.x_axis.delete = False
                chart.x_axis.tickLblPos = "low"
                chart.x_axis.majorGridlines = None
            if hasattr(chart, "y_axis") and chart.y_axis is not None:
                chart.y_axis.delete = False
                if chart.y_axis.majorGridlines is not None:
                    chart.y_axis.majorGridlines.spPr = GraphicalProperties(
                        ln=LineProperties(solidFill=chart_theme.gridline, w=6350)
                    )

            def _is_formula(v: Any) -> bool:
                return isinstance(v, str) and v.strip().startswith("=")

            def _is_num(v: Any) -> bool:
                return isinstance(v, (int, float)) and not isinstance(v, bool)

            def _is_text(v: Any) -> bool:
                return isinstance(v, str) and bool(v.strip()) and not v.strip().startswith("=")

            data_row_count = max(1, max_row - min_row)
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
                # Auto-detect adjacent header row (Row 3) and category column (Col B) so Excel never
                # eats numeric data row 1 as legend labels like '-6961603.893'.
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
                    adj_cat_ok = (
                        min_col > 1
                        and all(
                            data_ws.cell(row=r, column=min_col - 1).value is not None
                            and not _is_formula(data_ws.cell(row=r, column=min_col - 1).value)
                            for r in range(min_row, max_row + 1)
                        )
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
                    first_col_vals = [
                        data_ws.cell(row=r, column=min_col).value
                        for r in range(min_row + 1, max_row + 1)
                    ]
                    body_vals = [
                        data_ws.cell(row=r, column=c).value
                        for r in range(min_row + 1, max_row + 1)
                        for c in range(min_col + 1, max_col + 1)
                    ]
                    has_text_labels = any(_is_text(v) for v in first_col_vals)
                    has_numeric_vals = any(_is_num(v) for v in first_col_vals)
                    # Also recognize numeric category column (e.g. CF Scale 0.8..1.2 or Years 2020..2026)
                    # when first column is non-formula inputs while the chart body is formulas.
                    first_col_is_cat = (has_text_labels and not has_numeric_vals) or (
                        has_numeric_vals
                        and not any(_is_formula(v) for v in first_col_vals)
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

            # Apply active executive theme palette, hide redundant single-series legend, and prevent hollow negative bars on Mac
            exec_palette = chart_theme.series
            for s_idx, ser in enumerate(chart.series):
                hex_c = exec_palette[s_idx % len(exec_palette)]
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
                        ser.smooth = True
                    elif chart_key == "line_markers":
                        ser.marker.symbol = "circle"
                        ser.marker.size = 5
                        ser.marker.graphicalProperties.solidFill = hex_c
                elif isinstance(chart, AreaChart):
                    ser.graphicalProperties.solidFill = hex_c
                elif isinstance(chart, (PieChart, DoughnutChart)):
                    ser.data_points = [
                        DataPoint(
                            idx=p_i,
                            spPr=GraphicalProperties(
                                solidFill=exec_palette[p_i % len(exec_palette)],
                                ln=LineProperties(solidFill="FFFFFF", w=19050),
                            ),
                        )
                        for p_i in range(data_row_count)
                    ]
            if len(chart.series) == 1 and not isinstance(chart, (PieChart, DoughnutChart)):
                chart.legend = None

            ws.add_chart(chart, clean_pos)

            await self._save_working_copy(entry, sheet_names=ws.title)
            sheet_title = ws.title
            src_title = data_ws.title

        return {
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": sheet_title,
            "source_sheet": src_title,
            "chart_type": chart_key,
            "theme": chart_theme.name,
            "position": clean_pos,
            "data_range": clean_ref,
        }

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
