"""Wall Street auto-coloring, cell/worksheet/batch formatting, named styles, and auto-fit widths."""

import asyncio
import hashlib
import io
import re
from copy import copy, deepcopy
from typing import Any, Dict, List, Optional, Tuple, Union

from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.drawing.spreadsheet_drawing import (
    AbsoluteAnchor,
    AnchorMarker,
    OneCellAnchor,
    TwoCellAnchor,
)
from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, NamedStyle, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.utils.cell import coordinate_from_string
from openpyxl.utils.units import pixels_to_EMU

from controllers.excel.comments_ooxml import apply_comment_operations
from controllers.excel.scenarios_ooxml import apply_scenario_operations
from controllers.excel.constants import _NAMED_CELL_STYLE_PRESETS
from utils.logger import setup_logger
from utils.sheet_layout import (
    FACTOR_KEYWORDS,
    INT_COUNT_KEYWORDS,
    MULT_KEYWORDS,
    PAYBACK_KEYWORDS,
    TEXT_STATUS_KEYWORDS,
    analyze_worksheet_layout,
    build_magnitude_spec,
    collect_data_validation_cells,
    is_pct_label,
    is_per_unit_label,
    resolve_workbook_magnitude,
)
from utils.validators import (
    match_sheet_name,
    resolve_sheet_name,
    sanitize_for_json,
    validate_cell_ref,
    validate_range_ref,
)

logger = setup_logger(__name__)


class ExcelFormatterMixin:
    """Wall Street auto-coloring, cell/worksheet/batch formatting, named styles, and auto-fit widths."""

    @staticmethod
    def _clone_col_dim_attrs(src_cd: Any, dst_cd: Any) -> None:
        """Copy ColumnDimension attributes from src_cd onto dst_cd."""
        for attr in (
            "width",
            "bestFit",
            "collapsed",
            "hidden",
            "outlineLevel",
            "auto_size",
        ):
            val = getattr(src_cd, attr, None)
            if val is not None:
                setattr(dst_cd, attr, val)
        if getattr(src_cd, "_style", None) is not None:
            dst_cd._style = copy(src_cd._style)

    @staticmethod
    def _col_dim_bounds(key: Any, cd: Any) -> Optional[Tuple[int, int]]:
        """Return (min_idx, max_idx) for a ColumnDimension entry, inferring from key when None."""
        c_min = getattr(cd, "min", None)
        c_max = getattr(cd, "max", None)
        if c_min is None and c_max is None:
            try:
                k_idx = column_index_from_string(str(key).upper())
            except Exception:
                return None
            return k_idx, k_idx
        if c_min is None:
            c_min = c_max
        if c_max is None:
            c_max = c_min
        return int(c_min), int(c_max)

    @classmethod
    def _place_col_remainder(
        cls, col_dims: Any, orig_cd: Any, lo: int, hi: int
    ) -> None:
        """Place a non-overlapping [lo..hi] remainder into col_dims without clobbering existing entries."""
        if lo > hi:
            return
        occupied: List[Tuple[int, int]] = []
        for k, existing_cd in list(col_dims.items()):
            bounds = cls._col_dim_bounds(k, existing_cd)
            if bounds is None:
                continue
            e_min, e_max = bounds
            if e_max >= lo and e_min <= hi:
                occupied.append((max(lo, e_min), min(hi, e_max)))
                # Heal any missing width on pre-existing overlapping single-column entries
                if existing_cd.width is None and orig_cd.width is not None:
                    existing_cd.width = orig_cd.width
        if not occupied:
            rem_key = get_column_letter(lo)
            rem_cd = col_dims[rem_key]
            cls._clone_col_dim_attrs(orig_cd, rem_cd)
            rem_cd.min = lo
            rem_cd.max = hi
            return

        occupied.sort()
        cursor = lo
        for occ_lo, occ_hi in occupied:
            if cursor < occ_lo:
                gap_key = get_column_letter(cursor)
                gap_cd = col_dims[gap_key]
                cls._clone_col_dim_attrs(orig_cd, gap_cd)
                gap_cd.min = cursor
                gap_cd.max = occ_lo - 1
            cursor = max(cursor, occ_hi + 1)
        if cursor <= hi:
            tail_key = get_column_letter(cursor)
            tail_cd = col_dims[tail_key]
            cls._clone_col_dim_attrs(orig_cd, tail_cd)
            tail_cd.min = cursor
            tail_cd.max = hi

    @classmethod
    def _ensure_single_column_dimension(cls, ws: Any, col_letter: str) -> Any:
        """Return a non-overlapping single-column ColumnDimension (min == max == idx) for col_letter.

        Splits any multi-column ColumnDimension covering idx into non-overlapping left, target,
        and right segments so openpyxl never emits overlapping <col> elements that Excel drops.
        """
        idx = column_index_from_string(str(col_letter).upper())
        target_key = get_column_letter(idx)
        col_dims = ws.column_dimensions

        overlapping: List[Tuple[Any, Any, int, int]] = []
        for k, cd in list(col_dims.items()):
            bounds = cls._col_dim_bounds(k, cd)
            if bounds is None:
                continue
            c_min, c_max = bounds
            if c_min <= idx <= c_max and c_min < c_max:
                overlapping.append((k, cd, c_min, c_max))

        for k, orig_cd, c_min, c_max in overlapping:
            del col_dims[k]
            if c_min < idx:
                cls._place_col_remainder(col_dims, orig_cd, c_min, idx - 1)
            if target_key in col_dims:
                tgt_cd = col_dims[target_key]
                if tgt_cd.width is None and orig_cd.width is not None:
                    tgt_cd.width = orig_cd.width
                if not getattr(tgt_cd, "outlineLevel", 0) and getattr(orig_cd, "outlineLevel", 0):
                    tgt_cd.outlineLevel = orig_cd.outlineLevel
            else:
                tgt_cd = col_dims[target_key]
                cls._clone_col_dim_attrs(orig_cd, tgt_cd)
            tgt_cd.min = idx
            tgt_cd.max = idx
            if idx < c_max:
                cls._place_col_remainder(col_dims, orig_cd, idx + 1, c_max)

        cd = col_dims[target_key]
        cd.min = idx
        cd.max = idx
        return cd

    @classmethod
    def _sort_column_dimensions(cls, ws: Any) -> None:
        """Keep ws.column_dimensions sorted by ascending (min, max) for valid SpreadsheetML <cols> XML."""
        col_dims = ws.column_dimensions
        if len(col_dims) <= 1:
            return
        sortable: List[Tuple[int, int, Any, Any]] = []
        for k, cd in list(col_dims.items()):
            bounds = cls._col_dim_bounds(k, cd)
            if bounds is None:
                sortable.append((10**9, 10**9, k, cd))
            else:
                c_min, c_max = bounds
                cd.min = c_min
                cd.max = c_max
                sortable.append((c_min, c_max, k, cd))
        sortable.sort(key=lambda item: (item[0], item[1]))
        col_dims.clear()
        for _, _, k, cd in sortable:
            col_dims[k] = cd

    @staticmethod
    def _extract_rgb6(color_obj: Any) -> Optional[str]:
        """Return uppercase 6-char RGB hex for an explicit RGB color (ignoring theme/indexed/auto)."""
        if color_obj is None:
            return None
        if getattr(color_obj, "type", None) != "rgb":
            return None
        raw = getattr(color_obj, "rgb", None)
        if not isinstance(raw, str):
            return None
        cleaned = raw.strip().lstrip("#").upper()
        if len(cleaned) == 8:
            if cleaned == "00000000":
                return None
            return cleaned[2:]
        if len(cleaned) == 6:
            return cleaned
        return None

    @classmethod
    def _apply_replace_colors(cls, ws: Any, raw_rules: Any) -> Dict[str, int]:
        """Swap matching explicit hex fill, font, border, tab, and CF colors across styled cells on ws."""
        rule_list = raw_rules if isinstance(raw_rules, list) else [raw_rules]
        if not rule_list:
            raise ValueError("replace_colors must be a non-empty dict or list of color-swap dicts")

        fill_map: Dict[str, Optional[str]] = {}
        font_map: Dict[str, str] = {}
        border_map: Dict[str, str] = {}
        tab_map: Dict[str, Optional[str]] = {}
        pair_rules: List[Dict[str, Optional[str]]] = []
        include_cf = True

        def _norm_rgb6(val: Any) -> Optional[str]:
            norm = cls._normalize_hex_color(val)
            if not norm:
                return None
            return norm[2:] if len(norm) == 8 else norm

        def _norm_target_fill(val: Any) -> Optional[str]:
            if val is None:
                return None
            s = str(val).strip()
            if s == "" or s.lower() == "none":
                return "NONE"
            norm = _norm_rgb6(s)
            if not norm:
                raise ValueError(f"Invalid target fill hex color: '{val}'")
            return norm

        for r in rule_list:
            if not isinstance(r, dict):
                raise ValueError("Each replace_colors entry must be a dict")
            if r.get("include_conditional_formatting") is False:
                include_cf = False
            ff = _norm_rgb6(r.get("from_fill") or r.get("from_bg") or r.get("from_fill_color"))
            tf = _norm_target_fill(r.get("to_fill", r.get("to_bg", r.get("to_fill_color"))))
            fn_from = _norm_rgb6(r.get("from_font") or r.get("from_font_color"))
            fn_to = _norm_rgb6(r.get("to_font") or r.get("to_font_color"))
            bd_from = _norm_rgb6(r.get("from_border") or r.get("from_border_color"))
            bd_to = _norm_rgb6(r.get("to_border") or r.get("to_border_color"))
            tb_from = _norm_rgb6(r.get("from_tab_color"))
            tb_to = _norm_target_fill(r.get("to_tab_color"))

            matched_any_pair = False
            if bool(r.get("require_both")) and ff and tf is not None and fn_from and fn_to:
                pair_rules.append({"ff": ff, "tf": tf, "fn_from": fn_from, "fn_to": fn_to})
                matched_any_pair = True
            else:
                if ff and tf is not None:
                    fill_map[ff] = tf
                    matched_any_pair = True
                    if bool(r.get("include_tab_color")):
                        tab_map[ff] = tf
                if fn_from and fn_to:
                    font_map[fn_from] = fn_to
                    matched_any_pair = True
            if bd_from and bd_to:
                border_map[bd_from] = bd_to
                matched_any_pair = True
            if tb_from and tb_to is not None:
                tab_map[tb_from] = tb_to
                matched_any_pair = True
            if not matched_any_pair:
                raise ValueError(
                    "replace_colors entry requires at least one valid pair: "
                    "(from_fill/to_fill), (from_font/to_font), (from_border/to_border), or (from_tab_color/to_tab_color)"
                )

        fills_swapped = 0
        fonts_swapped = 0
        borders_swapped = 0
        cells_touched = 0
        cf_swapped = 0
        tab_swapped = 0

        for cell in ws._cells.values():
            if not getattr(cell, "has_style", False):
                continue
            cell_changed = False

            cur_fill = cell.fill
            cur_fill_hex: Optional[str] = None
            if cur_fill is not None and getattr(cur_fill, "fill_type", None):
                cur_fill_hex = cls._extract_rgb6(cur_fill.start_color) or cls._extract_rgb6(cur_fill.fgColor)

            cur_font = cell.font
            cur_font_hex = cls._extract_rgb6(cur_font.color) if cur_font is not None else None

            if pair_rules:
                for pr in pair_rules:
                    if cur_fill_hex == pr["ff"] and cur_font_hex == pr["fn_from"]:
                        if pr["tf"] == "NONE":
                            cell.fill = PatternFill(fill_type=None)
                        else:
                            cell.fill = PatternFill(
                                fill_type=cur_fill.fill_type,
                                start_color=pr["tf"],
                                end_color=pr["tf"],
                            )
                        nf = copy(cur_font)
                        nf.color = pr["fn_to"]
                        cell.font = nf
                        fills_swapped += 1
                        fonts_swapped += 1
                        cell_changed = True
                        cur_fill_hex = None if pr["tf"] == "NONE" else pr["tf"]
                        cur_font_hex = pr["fn_to"]
                        break

            if fill_map and cur_fill_hex in fill_map:
                new_fill_hex = fill_map[cur_fill_hex]
                if new_fill_hex == "NONE":
                    cell.fill = PatternFill(fill_type=None)
                else:
                    cell.fill = PatternFill(
                        fill_type=cur_fill.fill_type,
                        start_color=new_fill_hex,
                        end_color=new_fill_hex,
                    )
                fills_swapped += 1
                cell_changed = True

            if font_map and cur_font_hex in font_map:
                nf = copy(cell.font)
                nf.color = font_map[cur_font_hex]
                cell.font = nf
                fonts_swapped += 1
                cell_changed = True

            if border_map and cell.border is not None:
                b = cell.border
                new_sides: Dict[str, Any] = {}
                b_changed = False
                for side_name in ("left", "right", "top", "bottom"):
                    side = getattr(b, side_name, None)
                    if side is not None and getattr(side, "style", None):
                        s_hex = cls._extract_rgb6(side.color)
                        if s_hex in border_map:
                            new_side = copy(side)
                            new_side.color = border_map[s_hex]
                            new_sides[side_name] = new_side
                            b_changed = True
                            borders_swapped += 1
                        else:
                            new_sides[side_name] = side
                    else:
                        new_sides[side_name] = side
                if b_changed:
                    cell.border = Border(
                        left=new_sides["left"],
                        right=new_sides["right"],
                        top=new_sides["top"],
                        bottom=new_sides["bottom"],
                        diagonal=b.diagonal,
                        diagonalUp=b.diagonalUp,
                        diagonalDown=b.diagonalDown,
                    )
                    cell_changed = True

            if cell_changed:
                cells_touched += 1

        if tab_map:
            cur_tab_hex = cls._extract_rgb6(getattr(ws.sheet_properties, "tabColor", None))
            if cur_tab_hex in tab_map:
                new_tc = tab_map[cur_tab_hex]
                ws.sheet_properties.tabColor = None if new_tc == "NONE" else new_tc
                tab_swapped = 1

        if include_cf and (fill_map or font_map):
            for cf_block in ws.conditional_formatting:
                for rule_obj in getattr(cf_block, "rules", []) or []:
                    dxf = getattr(rule_obj, "dxf", None)
                    if dxf is None:
                        continue
                    r_changed = False
                    if fill_map and getattr(dxf, "fill", None) is not None:
                        df = dxf.fill
                        df_hex = cls._extract_rgb6(getattr(df, "bgColor", None)) or cls._extract_rgb6(
                            getattr(df, "start_color", None)
                        )
                        if df_hex in fill_map and fill_map[df_hex] != "NONE":
                            new_c = fill_map[df_hex]
                            dxf.fill = PatternFill(
                                fill_type=getattr(df, "fill_type", None) or "solid",
                                start_color=new_c,
                                end_color=new_c,
                                bgColor=new_c,
                            )
                            r_changed = True
                    if font_map and getattr(dxf, "font", None) is not None:
                        dfn_hex = cls._extract_rgb6(getattr(dxf.font, "color", None))
                        if dfn_hex in font_map:
                            nf = copy(dxf.font)
                            nf.color = font_map[dfn_hex]
                            dxf.font = nf
                            r_changed = True
                    if r_changed:
                        cf_swapped += 1

        return {
            "cells_touched": cells_touched,
            "fills_swapped": fills_swapped,
            "fonts_swapped": fonts_swapped,
            "borders_swapped": borders_swapped,
            "cf_rules_swapped": cf_swapped,
            "tab_color_swapped": tab_swapped,
        }

    async def set_column_widths(
        self,
        workbook_id: str,
        sheet_name: Optional[str] = None,
        widths: Optional[Dict[str, float]] = None,
        auto_fit: bool = False,
        min_width: float = 10.0,
        max_width: float = 60.0,
        padding: float = 4.0,
    ) -> Dict[str, Any]:
        """Set explicit column widths (e.g. {'A': 42, 'B:G': 15}) and/or auto-fit columns."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            ws = self._get_sheet(entry, sheet_name)

            applied: Dict[str, float] = {}
            if auto_fit:
                fitted = self._compute_auto_fit_widths(
                    ws, min_width=min_width, max_width=max_width, padding=padding
                )
                for col_letter, width in fitted.items():
                    self._ensure_single_column_dimension(ws, col_letter).width = width
                    applied[col_letter] = width

            if widths:
                for col_spec, raw_width in widths.items():
                    width_val = float(raw_width)
                    if width_val <= 0:
                        raise ValueError(f"Column width for '{col_spec}' must be positive")
                    for col_letter in self._expand_column_spec(col_spec):
                        self._ensure_single_column_dimension(ws, col_letter).width = width_val
                        applied[col_letter] = width_val

            if applied:
                self._sort_column_dimensions(ws)

            await self._save_working_copy(entry, sheet_names=ws.title)
            sheet_title = ws.title
        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": sheet_title,
            "auto_fit": auto_fit,
            "column_widths": applied,
        })

    async def format_range(
        self,
        workbook_id: str,
        sheet_name: Optional[str],
        cell_range: str,
        formatting: Optional[Dict[str, Any]] = None,
        number_format: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Apply font, fill, border, alignment, and/or number_format to an existing range."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            ws = self._get_sheet(entry, sheet_name)
            bounds_list = self._resolve_multi_format_bounds(ws, cell_range)

            cells_formatted = 0
            norm_refs: List[str] = []
            for min_col, min_row, max_col, max_row, norm_ref in bounds_list:
                norm_refs.append(norm_ref)
                for r in range(min_row, max_row + 1):
                    for c in range(min_col, max_col + 1):
                        cell_obj = ws.cell(row=r, column=c)
                        if number_format:
                            cell_obj.number_format = str(number_format)
                        if formatting:
                            self._apply_cell_formatting(cell_obj, formatting)
                        cells_formatted += 1

            await self._save_working_copy(entry, sheet_names=ws.title)
            sheet_title = ws.title
        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": sheet_title,
            "range": ", ".join(norm_refs),
            "cells_formatted": cells_formatted,
        })

    async def format_worksheet(
        self,
        workbook_id: str,
        sheet_name: Optional[str] = None,
        column_widths: Optional[Dict[str, float]] = None,
        row_heights: Optional[Dict[str, float]] = None,
        freeze_panes: Optional[str] = None,
        auto_fit_columns: bool = False,
        min_col_width: float = 10.0,
        max_col_width: float = 60.0,
        col_padding: float = 4.0,
        styles: Optional[List[Dict[str, Any]]] = None,
        merge_ranges: Optional[List[str]] = None,
        show_gridlines: Optional[bool] = None,
        auto_color_financial_model: bool = False,
    ) -> Dict[str, Any]:
        """Batch-format a worksheet in a single call (styles, widths, heights, freeze panes, merges)."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            ws = self._get_sheet(entry, sheet_name)

            styled_ranges = 0
            cells_formatted = 0
            if auto_color_financial_model:
                cells_formatted += self._auto_color_financial_sheet(ws)
            if styles:
                for rule in styles:
                    ref, style_name, num_fmt, fmt = self._extract_style_rule(rule)
                    for min_col, min_row, max_col, max_row, _ in self._resolve_multi_format_bounds(ws, ref):
                        for r in range(min_row, max_row + 1):
                            for c in range(min_col, max_col + 1):
                                cell_obj = ws.cell(row=r, column=c)
                                if style_name:
                                    self._apply_named_style_to_cell(entry["workbook_object"], cell_obj, style_name)
                                if num_fmt:
                                    cell_obj.number_format = str(num_fmt)
                                if fmt:
                                    self._apply_cell_formatting(cell_obj, fmt)
                                cells_formatted += 1
                    styled_ranges += 1

            applied_widths: Dict[str, float] = {}
            if auto_fit_columns:
                fitted = self._compute_auto_fit_widths(
                    ws, min_width=min_col_width, max_width=max_col_width, padding=col_padding
                )
                for col_letter, width in fitted.items():
                    self._ensure_single_column_dimension(ws, col_letter).width = width
                    applied_widths[col_letter] = width

            if column_widths:
                for col_spec, raw_width in column_widths.items():
                    width_val = float(raw_width)
                    if width_val <= 0:
                        raise ValueError(f"Column width for '{col_spec}' must be positive")
                    for col_letter in self._expand_column_spec(col_spec):
                        self._ensure_single_column_dimension(ws, col_letter).width = width_val
                        applied_widths[col_letter] = width_val

            if applied_widths:
                self._sort_column_dimensions(ws)

            applied_heights: Dict[str, float] = {}
            if row_heights:
                for row_spec, raw_height in row_heights.items():
                    height_val = float(raw_height)
                    if height_val <= 0:
                        raise ValueError(f"Row height for '{row_spec}' must be positive")
                    for row_idx in self._expand_row_spec(row_spec):
                        ws.row_dimensions[row_idx].height = height_val
                        applied_heights[str(row_idx)] = height_val

            if freeze_panes is not None:
                if freeze_panes == "":
                    ws.freeze_panes = None
                else:
                    ws.freeze_panes = validate_cell_ref(freeze_panes)

            merged: List[str] = []
            if merge_ranges:
                for mref in merge_ranges:
                    clean_mref = validate_range_ref(mref)
                    if ":" not in clean_mref:
                        raise ValueError(f"Merge range '{mref}' must be a multi-cell range like 'A1:G1'")
                    ws.merge_cells(clean_mref)
                    merged.append(clean_mref)

            if show_gridlines is not None:
                ws.views.sheetView[0].showGridLines = bool(show_gridlines)

            await self._save_working_copy(entry, sheet_names=ws.title)
            sheet_title = ws.title
            final_freeze = ws.freeze_panes
            final_grid = ws.views.sheetView[0].showGridLines
        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": sheet_title,
            "styled_ranges": styled_ranges,
            "cells_formatted": cells_formatted,
            "column_widths": applied_widths,
            "row_heights": applied_heights,
            "freeze_panes": final_freeze,
            "merged_ranges": merged,
            "show_gridlines": final_grid,
        })

    @classmethod
    def _apply_sheet_order(
        cls,
        wb: Any,
        sheet_order: Optional[List[str]] = None,
        active_sheet: Optional[str] = None,
    ) -> Tuple[List[str], str]:
        """Losslessly reorder wb._sheets, sync wb.active + wb.views[0].activeTab, and clear multi-tab selection."""
        sheet_map = {ws.title: ws for ws in wb._sheets}
        current_names = list(sheet_map.keys())

        if sheet_order is not None:
            if not isinstance(sheet_order, list) or not sheet_order:
                raise ValueError("sheet_order must be a non-empty list of worksheet names")
            ordered = []
            seen = set()
            for raw_name in sheet_order:
                resolved = resolve_sheet_name(raw_name, current_names)
                if resolved not in seen:
                    ordered.append(sheet_map[resolved])
                    seen.add(resolved)
            for ws in wb._sheets:
                if ws.title not in seen:
                    ordered.append(ws)
            wb._sheets = ordered

        new_names = [ws.title for ws in wb._sheets]
        target_idx = 0
        if active_sheet is not None:
            resolved_active = resolve_sheet_name(active_sheet, new_names)
            target_idx = new_names.index(resolved_active)

        wb.active = target_idx
        if getattr(wb, "views", None):
            wb.views[0].activeTab = target_idx
        for idx, ws in enumerate(wb._sheets):
            if getattr(ws, "views", None) and getattr(ws.views, "sheetView", None):
                ws.views.sheetView[0].tabSelected = (idx == target_idx)

        active_title = wb._sheets[target_idx].title if wb._sheets else ""
        return new_names, active_title

    async def batch_format_workbook(
        self,
        workbook_id: Optional[str] = None,
        operations: Optional[List[Dict[str, Any]]] = None,
        verbose: Optional[bool] = None,
    ) -> Dict[str, Any]:
        """Batch-format multiple worksheets in a single call and save once.

        Each item in operations may contain:
          sheet_name, column_widths, row_heights, freeze_panes, auto_fit_columns,
          min_col_width, max_col_width, col_padding, styles (with range or ranges),
          merge_ranges/merge_cells, unmerge_ranges/unmerge_cells, hidden_rows,
          unhide_rows, hidden_columns, unhide_columns, row_groups, column_groups,
          replace_groups/replace_row_groups/replace_column_groups,
          outline_summary_below, outline_summary_right, clone_images_from,
          show_gridlines, tab_color, auto_filter, zoom, page_setup,
          conditional_formatting, replace_colors, or workbook-level
          sheet_order / active_sheet (no sheet_name required).
        """
        if not operations:
            raise ValueError("operations must be a non-empty list of worksheet format specs")

        workbook_id = self._resolve_workbook_id(workbook_id)
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            out, sheets_modified = await asyncio.to_thread(
                self._batch_format_workbook_sync, entry, workbook_id, operations, verbose
            )
            await self._save_working_copy(entry, sheet_names=sheets_modified)
            return out

    def _batch_format_workbook_sync(
        self,
        entry: Dict[str, Any],
        workbook_id: str,
        operations: List[Dict[str, Any]],
        verbose: Optional[bool] = None,
    ) -> Tuple[Dict[str, Any], List[str]]:
        sheet_summaries: List[Dict[str, Any]] = []
        op_warnings: List[str] = []
        total_cells = 0
        total_colors_replaced = 0

        known_op_keys = {
            "sheet_name", "sheet", "worksheet", "worksheet_name", "tab",
            "column_widths", "column_width", "row_heights", "freeze_panes",
            "auto_fit_columns", "min_col_width", "max_col_width", "col_padding",
            "auto_color_financial_model", "merge_ranges", "merge_cells",
            "unmerge_ranges", "unmerge_cells", "show_gridlines",
            "hidden_rows", "unhide_rows", "hidden_columns", "hidden_cols",
            "unhide_columns", "unhide_cols",
            "row_groups", "outline_rows", "column_groups", "col_groups",
            "outline_columns", "outline_cols",
            "replace_groups", "replace_row_groups", "replace_column_groups", "replace_col_groups",
            "outline_summary_below", "outline_summary_right",
            "clone_images_from", "copy_images_from",
            "copy_style_from", "tab_color", "auto_filter",
            "zoom", "zoom_scale", "page_setup", "conditional_formatting",
            "replace_colors",
            "comments", "notes",
            "scenarios", "copy_scenarios_from", "apply_scenario",
            "sheet_order", "active_sheet",
            "styles", "rules", "cell_styles", "formats", "range_styles",
            "style_rules", "cell_formats", "formatting_rules", "number_formats",
            "fonts", "fills", "borders", "alignment", "alignments",
        }
        style_list_keys = (
            "styles", "rules", "cell_styles", "formats",
            "range_styles", "style_rules", "cell_formats", "formatting_rules",
        )
        wb_obj = entry["workbook_object"]
        all_sheet_names = list(wb_obj.sheetnames)

        sheet_level_flags = (
            "auto_color_financial_model", "auto_fit_columns", "freeze_panes",
            "show_gridlines", "outline_summary_below", "outline_summary_right",
            "replace_groups", "replace_row_groups", "replace_column_groups", "replace_col_groups",
            "replace_colors",
            "clone_images_from", "copy_images_from",
            "tab_color", "zoom", "zoom_scale", "page_setup",
        )
        range_specific_keys = (
            "range", "ranges", "cells", "cell_range", "range_ref",
            "column_widths", "column_width", "row_heights",
            "merge_ranges", "merge_cells", "unmerge_ranges", "unmerge_cells",
            "hidden_rows", "unhide_rows", "hidden_columns", "hidden_cols",
            "unhide_columns", "unhide_cols",
            "row_groups", "outline_rows", "column_groups", "col_groups",
            "outline_columns", "outline_cols",
            "copy_style_from", "auto_filter", "conditional_formatting",
            "number_formats", "fonts", "fills", "borders", "alignment", "alignments",
            "comments", "notes",
            "scenarios", "copy_scenarios_from", "apply_scenario",
        ) + style_list_keys

        # Pre-normalize universal aliases (e.g. {"operation": "auto_color_financial_model", "sheet_name": None})
        # and expand workbook-wide operations (sheet_name=None/"*"/"all") across all worksheets.
        expanded_ops: List[Dict[str, Any]] = []
        pending_sheet_orders: List[Tuple[Any, Any]] = []
        applied_sheet_order: Optional[List[str]] = None
        applied_active_sheet: Optional[str] = None
        for raw_op in operations:
            if not isinstance(raw_op, dict):
                raise ValueError("Each item in operations must be a JSON object/dict")
            op = dict(raw_op)

            # Universal alias: {"operation": "auto_color_financial_model" | "auto_fit_columns" | "freeze_panes", ...}
            op_alias = op.pop("operation", None) or op.pop("action", None)
            if isinstance(op_alias, str) and op_alias.strip():
                alias_key = op_alias.strip().lower().replace("-", "_").replace(" ", "_")
                if alias_key in ("auto_color_financial_model", "auto_color", "wall_street_format"):
                    op["auto_color_financial_model"] = True
                elif alias_key in ("auto_fit_columns", "autofit", "auto_fit"):
                    op["auto_fit_columns"] = True
                elif alias_key in ("sheet_order", "reorder_sheets", "reorder_worksheets"):
                    if "order" in op and "sheet_order" not in op:
                        op["sheet_order"] = op.pop("order")
                elif alias_key in ("freeze_panes", "freeze"):
                    raw_sn = op.get("sheet_name")
                    if (
                        isinstance(raw_sn, str)
                        and raw_sn not in all_sheet_names
                        and re.match(r"^[A-Za-z]{1,3}\d+$", raw_sn.strip())
                    ):
                        op["freeze_panes"] = raw_sn.strip()
                        op["sheet_name"] = None
                    else:
                        op["freeze_panes"] = str(op.pop("cell", None) or op.pop("value", None) or "auto")
                else:
                    op["operation"] = op_alias  # keep unknown alias so warning surfaces cleanly

            # Workbook-level tab ordering / active-sheet sync (defer mutation until all ops validate)
            if op.get("sheet_order") is not None or op.get("active_sheet") is not None:
                wb_sheet_order = op.pop("sheet_order", None)
                wb_active_sheet = op.pop("active_sheet", None)
                pending_sheet_orders.append((wb_sheet_order, wb_active_sheet))
                has_other_work = (
                    any(op.get(k) is not None for k in range_specific_keys)
                    or any(op.get(k) is not None for k in sheet_level_flags)
                )
                if not has_other_work:
                    unknown_wb_keys = sorted(k for k in op.keys() if k not in known_op_keys)
                    if unknown_wb_keys:
                        op_warnings.append(
                            f"Workbook sheet_order op: ignored unrecognized keys {unknown_wb_keys}"
                        )
                    continue

            req_sheet = self._extract_batch_sheet_name(op)
            # Extract sheet prefix from embedded 'Sheet!A1:B2' range if sheet_name was omitted
            if not req_sheet:
                for rk in ("range", "cells", "cell_range", "range_ref"):
                    rv = op.get(rk)
                    if isinstance(rv, str) and "!" in rv and "," not in rv:
                        sp_raw, cell_part = rv.rsplit("!", 1)
                        sp = sp_raw
                        if sp.strip().startswith("'") and sp.strip().endswith("'") and len(sp.strip()) >= 2:
                            sp_q = sp.strip()
                            sp = sp_q[1:-1].replace("''", "'")
                        resolved_sp = match_sheet_name(sp, all_sheet_names)
                        if resolved_sp:
                            req_sheet = resolved_sp
                            op["sheet_name"] = resolved_sp
                            op[rk] = cell_part.strip()
                            break

            has_range_specific = any(op.get(k) is not None for k in range_specific_keys)
            has_sheet_flags = any(op.get(k) is not None for k in sheet_level_flags)

            if req_sheet in (None, "", "*", "all", "ALL"):
                if has_range_specific and len(all_sheet_names) > 1:
                    raise ValueError(
                        f"Multi-sheet workbook requires explicit 'sheet_name' on range formatting ops "
                        f"(available sheets: {all_sheet_names}). Omit 'sheet_name' ONLY for workbook-wide "
                        f"flags like {{'auto_color_financial_model': true, 'auto_fit_columns': true}}."
                    )
                if has_sheet_flags and not has_range_specific:
                    for sname in all_sheet_names:
                        sub = dict(op)
                        sub["sheet_name"] = sname
                        expanded_ops.append(sub)
                    continue
                if len(all_sheet_names) > 1:
                    raise ValueError(
                        f"batch_format_workbook: operation requires explicit 'sheet_name' in multi-sheet workbook "
                        f"(available sheets: {all_sheet_names}). Omit 'sheet_name' ONLY for workbook-wide "
                        f"flags like {{'auto_color_financial_model': true, 'auto_fit_columns': true, 'freeze_panes': 'auto'}}."
                    )
            expanded_ops.append(op)

        for wb_sheet_order, wb_active_sheet in pending_sheet_orders:
            applied_sheet_order, applied_active_sheet = self._apply_sheet_order(
                wb_obj,
                sheet_order=wb_sheet_order,
                active_sheet=wb_active_sheet,
            )
            self._sync_metadata(entry)
            all_sheet_names = list(wb_obj.sheetnames)

        cached_layouts: Optional[Dict[str, Any]] = None
        cached_mag_spec: Optional[Any] = None

        def _ensure_layouts() -> Dict[str, Any]:
            nonlocal cached_layouts, cached_mag_spec
            if cached_layouts is None:
                cached_layouts = {s.title: analyze_worksheet_layout(s) for s in wb_obj.worksheets}
                header_meta = getattr(wb_obj, "_m365_header_metadata", None)
                cached_mag_spec = resolve_workbook_magnitude(
                    wb_obj, layouts=cached_layouts, header_metadata=header_meta
                )
            return cached_layouts

        for op in expanded_ops:
            ws = self._get_sheet(entry, self._extract_batch_sheet_name(op))
            styled_ranges = 0
            cells_formatted = 0
            col_dims_touched = False

            is_flat_range_op = any(
                k in op for k in ("range", "ranges", "cells", "cell_range", "range_ref")
            )
            if not is_flat_range_op:
                unknown_keys = sorted(set(op.keys()) - known_op_keys)
                if unknown_keys:
                    op_warnings.append(
                        f"Sheet '{ws.title}' ignored unrecognized keys {unknown_keys}; "
                        f"use 'styles': [{{'range': 'A1:G1', 'formatting': {{...}}}}]."
                    )

            if op.get("auto_color_financial_model"):
                lays = _ensure_layouts()
                cells_formatted += self._auto_color_financial_sheet(
                    ws, all_layouts=lays, mag_spec=cached_mag_spec
                )

            combined_rules: List[Dict[str, Any]] = []
            if is_flat_range_op:
                # Fallback: accept flat per-range op like {'sheet_name': 'IS', 'range': 'A1:G1', 'bold': True}
                flat_rule = {k: v for k, v in op.items() if k not in known_op_keys}
                if any(k not in ("range", "ranges", "cells", "cell_range", "range_ref") for k in flat_rule):
                    combined_rules.append(flat_rule)
            for skey in style_list_keys:
                val = op.get(skey)
                if isinstance(val, list):
                    combined_rules.extend(val)
            num_fmts_map = op.get("number_formats")
            if isinstance(num_fmts_map, dict):
                for nf_range, nf_code in num_fmts_map.items():
                    combined_rules.append({"range": str(nf_range), "number_format": str(nf_code)})

            # Normalize top-level shorthand keys (fonts, fills, borders, alignment/alignments) into style rules
            shorthand_style_map = (
                ("fonts", "font"),
                ("fills", "fill"),
                ("borders", "border"),
                ("alignment", "alignment"),
                ("alignments", "alignment"),
            )
            range_key_names = ("range", "ranges", "cells", "cell_range", "range_ref")
            for top_key, target_field in shorthand_style_map:
                raw_sh = op.get(top_key)
                if raw_sh is None:
                    continue
                if isinstance(raw_sh, str) and is_flat_range_op:
                    rk = next((k for k in range_key_names if op.get(k) is not None), None)
                    if rk is not None:
                        if target_field == "fill":
                            combined_rules.append({rk: op[rk], "bg_color": raw_sh})
                        elif target_field == "alignment":
                            combined_rules.append({rk: op[rk], "horizontal": raw_sh})
                        elif target_field == "border":
                            combined_rules.append({rk: op[rk], "border": raw_sh})
                elif isinstance(raw_sh, list):
                    for item in raw_sh:
                        if not isinstance(item, dict):
                            continue
                        rk = next((k for k in range_key_names if k in item), None)
                        if rk is None:
                            continue
                        if target_field in item or "formatting" in item:
                            combined_rules.append(dict(item))
                        else:
                            nested_spec = {k: v for k, v in item.items() if k not in range_key_names}
                            if nested_spec:
                                combined_rules.append({rk: item[rk], target_field: nested_spec})
                elif isinstance(raw_sh, dict):
                    if is_flat_range_op and not any(
                        re.match(r"^\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$", str(k).strip())
                        for k in raw_sh.keys()
                    ):
                        rk = next((k for k in range_key_names if op.get(k) is not None), None)
                        if rk is not None:
                            combined_rules.append({rk: op[rk], target_field: raw_sh})
                    else:
                        for rng_k, spec_v in raw_sh.items():
                            rng_s = str(rng_k).strip()
                            if not rng_s:
                                continue
                            if target_field == "fill" and isinstance(spec_v, str):
                                combined_rules.append({"range": rng_s, "bg_color": spec_v})
                            elif target_field == "alignment" and isinstance(spec_v, str):
                                combined_rules.append({"range": rng_s, "horizontal": spec_v})
                            elif target_field == "border" and isinstance(spec_v, str):
                                combined_rules.append({"range": rng_s, "border": spec_v})
                            elif isinstance(spec_v, dict):
                                combined_rules.append({"range": rng_s, target_field: spec_v})

            # Copy native range styles directly from another sheet/range BEFORE applying local overrides
            styles_copied_cells = 0
            raw_copy_style = op.get("copy_style_from")
            if raw_copy_style is not None:
                known_cs_keys = {
                    "source_sheet", "sheet_name", "sheet",
                    "source_range", "range",
                    "target_range", "dest_range", "destination",
                    "target_cell", "target",
                    "copy_widths", "copy_heights",
                }
                cs_specs = raw_copy_style if isinstance(raw_copy_style, list) else [raw_copy_style]
                for cspec in cs_specs:
                    if not isinstance(cspec, dict):
                        raise ValueError(
                            "copy_style_from must be a dict like {'source_sheet': 'Income Statement', 'source_range': 'A1:AY10', 'target_range': 'A12:AY21'}"
                        )
                    unknown_cs = sorted(set(cspec.keys()) - known_cs_keys)
                    if unknown_cs:
                        warn_msg = (
                            f"Sheet '{ws.title}' copy_style_from ignored unrecognized keys {unknown_cs}; "
                            "supported keys: source_sheet, source_range, target_range, target_cell, copy_widths, copy_heights."
                        )
                        if warn_msg not in op_warnings:
                            op_warnings.append(warn_msg)
                    src_name = cspec.get("source_sheet") or cspec.get("sheet_name") or cspec.get("sheet") or ws.title
                    src_rng = cspec.get("source_range") or cspec.get("range")
                    if not src_rng:
                        raise ValueError("copy_style_from requires 'source_range' (and optional 'source_sheet')")
                    src_ws = self._get_sheet(entry, str(src_name))
                    s_c1, s_r1, s_c2, s_r2 = range_boundaries(validate_range_ref(str(src_rng)))
                    src_rows = s_r2 - s_r1 + 1
                    src_cols = s_c2 - s_c1 + 1

                    raw_tgt_spec = (
                        cspec.get("target_range")
                        or cspec.get("dest_range")
                        or cspec.get("destination")
                        or cspec.get("target_cell")
                        or cspec.get("target")
                    )
                    if raw_tgt_spec is not None and str(raw_tgt_spec).strip():
                        tgt_str = str(raw_tgt_spec).strip()
                        if ":" in tgt_str:
                            t_c1, t_r1, t_c2, t_r2 = range_boundaries(validate_range_ref(tgt_str))
                            tgt_rows = t_r2 - t_r1 + 1
                            tgt_cols = t_c2 - t_c1 + 1
                        else:
                            t_col_l, t_r1 = coordinate_from_string(validate_cell_ref(tgt_str))
                            t_c1 = column_index_from_string(t_col_l)
                            tgt_rows, tgt_cols = src_rows, src_cols
                    else:
                        t_c1, t_r1, tgt_rows, tgt_cols = s_c1, s_r1, src_rows, src_cols

                    if (
                        src_ws.title == ws.title
                        and t_c1 == s_c1
                        and t_r1 == s_r1
                        and tgt_rows == src_rows
                        and tgt_cols == src_cols
                    ):
                        warn_msg = (
                            f"Sheet '{ws.title}' copy_style_from resolved to the same range '{src_rng}' on the same sheet (no-op); "
                            "pass 'target_range' or 'target_cell' to copy styles to a different row/range."
                        )
                        if warn_msg not in op_warnings:
                            op_warnings.append(warn_msg)

                    copy_widths = bool(cspec.get("copy_widths", False))
                    copy_heights = bool(cspec.get("copy_heights", False))

                    for dr in range(tgt_rows):
                        sr = s_r1 + (dr % src_rows)
                        tr = t_r1 + dr
                        if copy_heights and sr in src_ws.row_dimensions and src_ws.row_dimensions[sr].height is not None:
                            ws.row_dimensions[tr].height = src_ws.row_dimensions[sr].height
                        for dc in range(tgt_cols):
                            sc = s_c1 + (dc % src_cols)
                            tc = t_c1 + dc
                            s_cell = src_ws.cell(row=sr, column=sc)
                            t_cell = ws.cell(row=tr, column=tc)
                            if s_cell.has_style:
                                t_cell.font = copy(s_cell.font)
                                t_cell.fill = copy(s_cell.fill)
                                t_cell.border = copy(s_cell.border)
                                t_cell.alignment = copy(s_cell.alignment)
                                t_cell.number_format = s_cell.number_format
                                styles_copied_cells += 1
                    if copy_widths:
                        for dc in range(tgt_cols):
                            sc_idx = s_c1 + (dc % src_cols)
                            sc_let = get_column_letter(sc_idx)
                            tc_let = get_column_letter(t_c1 + dc)
                            src_w = None
                            if sc_let in src_ws.column_dimensions and src_ws.column_dimensions[sc_let].width is not None:
                                src_w = src_ws.column_dimensions[sc_let].width
                            else:
                                for sk, scd in src_ws.column_dimensions.items():
                                    sb = self._col_dim_bounds(sk, scd)
                                    if sb is not None and sb[0] <= sc_idx <= sb[1] and scd.width is not None:
                                        src_w = scd.width
                                        break
                            if src_w is not None:
                                self._ensure_single_column_dimension(ws, tc_let).width = src_w
                                col_dims_touched = True
                cells_formatted += styles_copied_cells

            for rule in combined_rules:
                ref, style_name, num_fmt, fmt = self._extract_style_rule(rule, sheet_title=ws.title)
                if isinstance(fmt, dict):
                    unknown_fmt = sorted(set(fmt.keys()) - self._KNOWN_CELL_FORMAT_KEYS)
                    if unknown_fmt:
                        warn_msg = (
                            f"Sheet '{ws.title}' range '{ref}' ignored unrecognized formatting keys "
                            f"{unknown_fmt}; supported keys include bold, italic, font_size, font_name, "
                            f"font_color, bg_color, horizontal/horizontal_alignment, vertical/vertical_alignment, "
                            f"wrap_text, shrink_to_fit, indent, border, box_border, number_format."
                        )
                        if warn_msg not in op_warnings:
                            op_warnings.append(warn_msg)
                box_spec = None
                cell_fmt = fmt
                if isinstance(fmt, dict) and ("box_border" in fmt or "outer_border" in fmt):
                    cell_fmt = dict(fmt)
                    box_spec = cell_fmt.pop("box_border", cell_fmt.pop("outer_border", None))
                box_bcol = (
                    self._normalize_hex_color(
                        (box_spec.get("color") if isinstance(box_spec, dict) else None)
                        or (cell_fmt.get("border_color") if isinstance(cell_fmt, dict) else None)
                    )
                    or "000000"
                )
                box_side = None
                if box_spec is not None:
                    box_side = self._make_side(
                        box_spec.get("style", "thin") if isinstance(box_spec, dict) else box_spec,
                        box_bcol,
                    )

                for min_col, min_row, max_col, max_row, _ in self._resolve_multi_format_bounds(ws, ref):
                    for r in range(min_row, max_row + 1):
                        for c in range(min_col, max_col + 1):
                            cell_obj = ws.cell(row=r, column=c)
                            if style_name:
                                self._apply_named_style_to_cell(entry["workbook_object"], cell_obj, style_name)
                            if num_fmt:
                                cell_obj.number_format = str(num_fmt)
                            if cell_fmt:
                                self._apply_cell_formatting(cell_obj, cell_fmt)
                            if box_side is not None and (
                                r == min_row or r == max_row or c == min_col or c == max_col
                            ):
                                bb = copy(cell_obj.border) if cell_obj.border else Border()
                                cell_obj.border = Border(
                                    left=box_side if c == min_col else bb.left,
                                    right=box_side if c == max_col else bb.right,
                                    top=box_side if r == min_row else bb.top,
                                    bottom=box_side if r == max_row else bb.bottom,
                                )
                            cells_formatted += 1
                styled_ranges += 1

            applied_widths: Dict[str, float] = {}
            raw_col_widths = op.get("column_widths")
            if raw_col_widths is None and op.get("column_width") is not None:
                # Universal alias: singular {"column_width": 15, "range": "B:F"} or {"column_width": 15, "range": "B1:F5"}
                single_w = float(op["column_width"])
                if single_w <= 0:
                    raise ValueError("column_width must be positive")
                range_hint = (
                    op.get("range")
                    or op.get("cells")
                    or op.get("cell_range")
                    or op.get("range_ref")
                )
                if isinstance(range_hint, str) and range_hint.strip():
                    col_spec_clean = re.sub(r"\d+", "", range_hint.split(",")[0].strip())
                    if col_spec_clean:
                        raw_col_widths = {col_spec_clean: single_w}

            # Default auto_fit_columns=True when auto_color_financial_model=True and no explicit column_widths were given
            explicit_auto_fit = op.get("auto_fit_columns")
            should_auto_fit = (
                bool(explicit_auto_fit)
                if explicit_auto_fit is not None
                else bool(op.get("auto_color_financial_model") and raw_col_widths is None)
            )
            if should_auto_fit:
                sh_lay = _ensure_layouts().get(ws.title)
                fitted = self._compute_auto_fit_widths(
                    ws,
                    min_width=float(op.get("min_col_width", 12.0)),
                    max_width=float(op.get("max_col_width", 60.0)),
                    padding=float(op.get("col_padding", 5.0)),
                    layout=sh_lay,
                )
                for col_letter, width in fitted.items():
                    self._ensure_single_column_dimension(ws, col_letter).width = width
                    applied_widths[col_letter] = width
                    col_dims_touched = True

            if isinstance(raw_col_widths, list):
                start_col_idx = 1
                range_hint = (
                    op.get("range")
                    or op.get("cells")
                    or op.get("cell_range")
                    or op.get("range_ref")
                )
                if isinstance(range_hint, str) and range_hint.strip():
                    try:
                        first_ref = range_hint.split(",")[0].strip().split(":")[0].strip()
                        col_l, _ = coordinate_from_string(validate_cell_ref(first_ref))
                        start_col_idx = column_index_from_string(col_l)
                    except Exception:
                        start_col_idx = 1
                raw_col_widths = {
                    get_column_letter(start_col_idx + idx): width
                    for idx, width in enumerate(raw_col_widths)
                    if width is not None
                }
            elif raw_col_widths is not None and not isinstance(raw_col_widths, dict):
                raise ValueError(
                    "column_widths must be a mapping like {'A': 22, 'B:F': 14} "
                    "or a list of positive numbers like [22, 14, 14]."
                )

            for col_spec, raw_width in (raw_col_widths or {}).items():
                width_val = float(raw_width)
                if width_val <= 0:
                    raise ValueError(f"Column width for '{col_spec}' must be positive")
                for col_letter in self._expand_column_spec(col_spec):
                    self._ensure_single_column_dimension(ws, col_letter).width = width_val
                    applied_widths[col_letter] = width_val
                    col_dims_touched = True

            for row_spec, raw_height in (op.get("row_heights") or {}).items():
                height_val = float(raw_height)
                if height_val <= 0:
                    raise ValueError(f"Row height for '{row_spec}' must be positive")
                for row_idx in self._expand_row_spec(row_spec):
                    ws.row_dimensions[row_idx].height = height_val

            if "freeze_panes" in op and op["freeze_panes"] is not None:
                fp = str(op["freeze_panes"]).strip()
                if fp == "":
                    ws.freeze_panes = None
                elif fp.lower() == "auto":
                    lay_fp = (cached_layouts.get(ws.title) if cached_layouts is not None else None) or analyze_worksheet_layout(ws)
                    ws.freeze_panes = lay_fp.recommended_freeze_cell or "B2"
                else:
                    ws.freeze_panes = validate_cell_ref(fp)

            # Unmerge ranges (explicitly requested)
            unmerge_specs = list(op.get("unmerge_ranges") or []) + list(op.get("unmerge_cells") or [])
            for uref in unmerge_specs:
                clean_uref = validate_range_ref(uref)
                for existing_m in list(ws.merged_cells.ranges):
                    if str(existing_m).upper() == clean_uref.upper():
                        ws.unmerge_cells(str(existing_m))

            # Merge ranges (overlap-safe: unmerge any colliding prior merge first to prevent OOXML corruption)
            merges_applied = 0
            merge_specs = list(op.get("merge_ranges") or []) + list(op.get("merge_cells") or [])
            for mref in merge_specs:
                clean_mref = validate_range_ref(mref)
                if ":" not in clean_mref:
                    raise ValueError(f"Merge range '{mref}' must be a multi-cell range")
                m_c1, m_r1, m_c2, m_r2 = range_boundaries(clean_mref)
                for existing_m in list(ws.merged_cells.ranges):
                    if not (
                        existing_m.max_col < m_c1
                        or existing_m.min_col > m_c2
                        or existing_m.max_row < m_r1
                        or existing_m.min_row > m_r2
                    ):
                        ws.unmerge_cells(str(existing_m))
                ws.merge_cells(clean_mref)
                merges_applied += 1

            # Hidden / unhidden rows
            rows_hidden_count = 0
            raw_hidden_rows = op.get("hidden_rows")
            if isinstance(raw_hidden_rows, dict):
                for r_spec, is_hid in raw_hidden_rows.items():
                    for r_idx in self._expand_row_spec(r_spec):
                        ws.row_dimensions[r_idx].hidden = bool(is_hid)
                        rows_hidden_count += 1
            elif isinstance(raw_hidden_rows, (list, tuple)):
                for r_spec in raw_hidden_rows:
                    for r_idx in self._expand_row_spec(r_spec):
                        ws.row_dimensions[r_idx].hidden = True
                        rows_hidden_count += 1
            elif raw_hidden_rows is not None:
                for r_idx in self._expand_row_spec(raw_hidden_rows):
                    ws.row_dimensions[r_idx].hidden = True
                    rows_hidden_count += 1
            for r_spec in (op.get("unhide_rows") or []):
                for r_idx in self._expand_row_spec(r_spec):
                    ws.row_dimensions[r_idx].hidden = False
                    rows_hidden_count += 1

            # Hidden / unhidden columns (non-overlapping single-column entries)
            cols_hidden_count = 0
            raw_hidden_cols = op.get("hidden_columns") if op.get("hidden_columns") is not None else op.get("hidden_cols")
            if isinstance(raw_hidden_cols, dict):
                for c_spec, is_hid in raw_hidden_cols.items():
                    for c_let in self._expand_column_spec(c_spec):
                        self._ensure_single_column_dimension(ws, c_let).hidden = bool(is_hid)
                        cols_hidden_count += 1
                        col_dims_touched = True
            elif isinstance(raw_hidden_cols, (list, tuple)):
                for c_spec in raw_hidden_cols:
                    for c_let in self._expand_column_spec(c_spec):
                        self._ensure_single_column_dimension(ws, c_let).hidden = True
                        cols_hidden_count += 1
                        col_dims_touched = True
            elif raw_hidden_cols is not None:
                for c_let in self._expand_column_spec(raw_hidden_cols):
                    self._ensure_single_column_dimension(ws, c_let).hidden = True
                    cols_hidden_count += 1
                    col_dims_touched = True
            unhide_cols = op.get("unhide_columns") if op.get("unhide_columns") is not None else op.get("unhide_cols")
            for c_spec in (unhide_cols or []):
                for c_let in self._expand_column_spec(c_spec):
                    self._ensure_single_column_dimension(ws, c_let).hidden = False
                    cols_hidden_count += 1
                    col_dims_touched = True

            # Row & column outline collapse groups (1 2 3 buttons) + optional idempotent replace_*_groups
            outline_groups_applied = 0
            row_groups = list(op.get("row_groups") or []) + list(op.get("outline_rows") or [])
            col_groups = (
                list(op.get("column_groups") or [])
                + list(op.get("col_groups") or [])
                + list(op.get("outline_columns") or [])
                + list(op.get("outline_cols") or [])
            )
            replace_all_groups = bool(op.get("replace_groups", False))
            do_replace_rows = bool(op.get("replace_row_groups", False)) or (
                replace_all_groups and (bool(row_groups) or not col_groups)
            )
            do_replace_cols = bool(
                op.get("replace_column_groups", op.get("replace_col_groups", False))
            ) or (replace_all_groups and (bool(col_groups) or not row_groups))

            if do_replace_rows:
                for rd in ws.row_dimensions.values():
                    if getattr(rd, "outlineLevel", 0):
                        rd.outlineLevel = 0
                        rd.hidden = False
                        rd.collapsed = False

            for grp in row_groups:
                if isinstance(grp, str):
                    r_indices = self._expand_row_spec(grp)
                    level, hid = 1, False
                elif isinstance(grp, dict):
                    if grp.get("start") is not None and grp.get("end") is not None:
                        r_indices = self._expand_row_spec(f"{grp['start']}:{grp['end']}")
                    else:
                        spec = grp.get("rows") or grp.get("range")
                        if spec is None:
                            raise ValueError("row_groups entry requires 'start'/'end' or 'rows' (e.g. '87:92')")
                        r_indices = self._expand_row_spec(spec)
                    level = int(grp.get("outline_level", grp.get("level", 1)))
                    if level < 0 or level > 7:
                        raise ValueError(f"outline_level must be between 0 and 7, got {level}")
                    hid = bool(grp.get("hidden", grp.get("collapsed", False)))
                else:
                    raise ValueError("Each row_groups entry must be a dict or row-range string like '87:92'")
                for r_idx in r_indices:
                    ws.row_dimensions[r_idx].outlineLevel = level
                    ws.row_dimensions[r_idx].hidden = hid
                outline_groups_applied += 1

            if do_replace_cols:
                for cd in ws.column_dimensions.values():
                    if getattr(cd, "outlineLevel", 0):
                        cd.outlineLevel = 0
                        cd.hidden = False
                        cd.collapsed = False
                        col_dims_touched = True

            # Column outline collapse groups (non-overlapping single-column <col> entries preserve widths & outlineLevel)
            for grp in col_groups:
                if isinstance(grp, str):
                    c_letters = self._expand_column_spec(grp)
                    level, hid = 1, False
                elif isinstance(grp, dict):
                    if grp.get("start") is not None and grp.get("end") is not None:
                        c_letters = self._expand_column_spec(f"{grp['start']}:{grp['end']}")
                    else:
                        spec = grp.get("columns") or grp.get("cols") or grp.get("range")
                        if spec is None:
                            raise ValueError("column_groups entry requires 'start'/'end' or 'columns' (e.g. 'L:O')")
                        c_letters = self._expand_column_spec(spec)
                    level = int(grp.get("outline_level", grp.get("level", 1)))
                    if level < 0 or level > 7:
                        raise ValueError(f"outline_level must be between 0 and 7, got {level}")
                    hid = bool(grp.get("hidden", grp.get("collapsed", False)))
                else:
                    raise ValueError("Each column_groups entry must be a dict or column-range string like 'L:O'")
                for c_let in c_letters:
                    cd = self._ensure_single_column_dimension(ws, c_let)
                    cd.outlineLevel = level
                    cd.hidden = hid
                    col_dims_touched = True
                outline_groups_applied += 1

            if col_dims_touched:
                self._sort_column_dimensions(ws)

            if outline_groups_applied > 0:
                ws.views.sheetView[0].showOutlineSymbols = True
            if "outline_summary_below" in op and op["outline_summary_below"] is not None:
                ws.sheet_properties.outlinePr.summaryBelow = bool(op["outline_summary_below"])
            if "outline_summary_right" in op and op["outline_summary_right"] is not None:
                ws.sheet_properties.outlinePr.summaryRight = bool(op["outline_summary_right"])

            # Fast hex palette swap across existing styled cells (zero tinting of unstyled cells)
            colors_replaced_stats: Optional[Dict[str, int]] = None
            if op.get("replace_colors") is not None:
                colors_replaced_stats = self._apply_replace_colors(ws, op["replace_colors"])
                cells_formatted += colors_replaced_stats["cells_touched"]
                total_colors_replaced += (
                    colors_replaced_stats["fills_swapped"]
                    + colors_replaced_stats["fonts_swapped"]
                    + colors_replaced_stats["borders_swapped"]
                )

            # Floating worksheet image cloning (fixed-size AbsoluteAnchor by default + SHA-256 deduplication)
            images_cloned = 0
            images_skipped_dups = 0
            raw_clone = op.get("clone_images_from") if op.get("clone_images_from") is not None else op.get("copy_images_from")
            if raw_clone is not None:
                clone_specs = raw_clone if isinstance(raw_clone, list) else [raw_clone]
                for cspec in clone_specs:
                    if isinstance(cspec, str):
                        src_name = cspec
                        img_indices = None
                        anchor_override = None
                        anchor_mode = "absolute"
                        x_px = None
                        y_px = None
                        width_px = None
                        height_px = None
                        replace_existing = False
                        deduplicate = True
                    elif isinstance(cspec, dict):
                        src_name = cspec.get("source_sheet") or cspec.get("sheet_name") or cspec.get("sheet")
                        if not src_name:
                            raise ValueError("clone_images_from dict requires 'source_sheet'")
                        img_indices = cspec.get("image_indices")
                        if img_indices is None and cspec.get("image_index") is not None:
                            img_indices = [int(cspec["image_index"])]
                        anchor_override = cspec.get("anchor") or cspec.get("target_cell")
                        anchor_mode = str(cspec.get("anchor_mode") or ("one_cell" if anchor_override else "absolute")).strip().lower()
                        x_px = cspec.get("x_px")
                        y_px = cspec.get("y_px")
                        width_px = cspec.get("width_px")
                        height_px = cspec.get("height_px")
                        replace_existing = bool(cspec.get("replace_images", cspec.get("replace_existing", False)))
                        deduplicate = bool(cspec.get("deduplicate", True))
                    else:
                        raise ValueError("clone_images_from must be a source sheet name, dict, or list of dicts")

                    src_ws = self._get_sheet(entry, str(src_name))
                    if src_ws is ws:
                        continue
                    src_images = list(getattr(src_ws, "_images", []) or [])
                    if not src_images:
                        op_warnings.append(f"clone_images_from: source sheet '{src_ws.title}' has no images.")
                        continue
                    if replace_existing:
                        ws._images.clear()
                    existing_hashes: set[str] = set()
                    if deduplicate and ws._images:
                        for ex_im in ws._images:
                            existing_hashes.add(hashlib.sha256(self._safe_image_bytes(ex_im)).hexdigest())

                    selected = (
                        [src_images[i] for i in img_indices if 0 <= int(i) < len(src_images)]
                        if img_indices is not None
                        else src_images
                    )
                    for src_img in selected:
                        img_bytes = self._safe_image_bytes(src_img)
                        img_hash = hashlib.sha256(img_bytes).hexdigest()
                        if deduplicate and img_hash in existing_hashes:
                            images_skipped_dups += 1
                            continue

                        x_emu, y_emu, cx_emu, cy_emu = self._compute_image_abs_geometry(src_ws, src_img)
                        nat_w = float(getattr(src_img, "width", 0) or 1)
                        nat_h = float(getattr(src_img, "height", 0) or 1)
                        if width_px is not None and height_px is not None:
                            cx_emu = int(pixels_to_EMU(float(width_px)))
                            cy_emu = int(pixels_to_EMU(float(height_px)))
                        elif width_px is not None:
                            w_f = float(width_px)
                            cx_emu = int(pixels_to_EMU(w_f))
                            cy_emu = int(pixels_to_EMU(w_f * (nat_h / nat_w)))
                        elif height_px is not None:
                            h_f = float(height_px)
                            cy_emu = int(pixels_to_EMU(h_f))
                            cx_emu = int(pixels_to_EMU(h_f * (nat_w / nat_h)))
                        if x_px is not None:
                            x_emu = int(pixels_to_EMU(float(x_px)))
                        if y_px is not None:
                            y_emu = int(pixels_to_EMU(float(y_px)))

                        cloned = OpenpyxlImage(io.BytesIO(img_bytes))
                        cloned.width = src_img.width
                        cloned.height = src_img.height

                        if anchor_mode == "two_cell" and not anchor_override:
                            cloned.anchor = deepcopy(src_img.anchor)
                            ws.add_image(cloned)
                        elif anchor_mode == "one_cell" or anchor_override:
                            if anchor_override:
                                c_let, r_num = coordinate_from_string(validate_cell_ref(str(anchor_override)))
                                marker = AnchorMarker(
                                    col=column_index_from_string(c_let) - 1,
                                    colOff=0,
                                    row=r_num - 1,
                                    rowOff=0,
                                )
                            else:
                                src_frm = getattr(src_img.anchor, "_from", None)
                                marker = deepcopy(src_frm) if src_frm is not None else AnchorMarker(col=0, colOff=0, row=0, rowOff=0)
                            cloned.anchor = OneCellAnchor(
                                _from=marker,
                                ext=XDRPositiveSize2D(cx=max(1, int(cx_emu)), cy=max(1, int(cy_emu))),
                            )
                            ws.add_image(cloned)
                        else:
                            # Default: AbsoluteAnchor locks exact pixel (x, y) & size (cx, cy) independent of column widths
                            cloned.anchor = AbsoluteAnchor(
                                pos=XDRPoint2D(x=max(0, int(x_emu)), y=max(0, int(y_emu))),
                                ext=XDRPositiveSize2D(cx=max(1, int(cx_emu)), cy=max(1, int(cy_emu))),
                            )
                            ws.add_image(cloned)
                        existing_hashes.add(img_hash)
                        images_cloned += 1

            if "show_gridlines" in op and op["show_gridlines"] is not None:
                ws.views.sheetView[0].showGridLines = bool(op["show_gridlines"])

            # Sheet polish: tab_color, auto_filter, zoom, page_setup
            if "tab_color" in op and op["tab_color"] is not None:
                tc_raw = str(op["tab_color"]).strip()
                if tc_raw == "" or tc_raw.lower() == "none":
                    ws.sheet_properties.tabColor = None
                else:
                    norm_tc = self._normalize_hex_color(tc_raw)
                    if not norm_tc:
                        raise ValueError(f"Invalid tab_color '{tc_raw}' (expected hex like '#1F4E79' or 'none')")
                    ws.sheet_properties.tabColor = norm_tc

            if "auto_filter" in op and op["auto_filter"] is not None:
                af_raw = op["auto_filter"]
                if af_raw is False or str(af_raw).strip() == "":
                    ws.auto_filter.ref = None
                else:
                    ws.auto_filter.ref = validate_range_ref(str(af_raw))

            raw_zoom = op.get("zoom") if op.get("zoom") is not None else op.get("zoom_scale")
            if raw_zoom is not None:
                z_int = max(10, min(400, int(raw_zoom)))
                ws.views.sheetView[0].zoomScale = z_int

            raw_ps = op.get("page_setup")
            if isinstance(raw_ps, dict):
                if raw_ps.get("orientation"):
                    ori = str(raw_ps["orientation"]).strip().lower()
                    if ori in ("landscape", "portrait"):
                        ws.page_setup.orientation = (
                            ws.ORIENTATION_LANDSCAPE if ori == "landscape" else ws.ORIENTATION_PORTRAIT
                        )
                if raw_ps.get("fit_to_width") is not None or raw_ps.get("fit_to_height") is not None:
                    ws.sheet_properties.pageSetUpPr.fitToPage = True
                    if raw_ps.get("fit_to_width") is not None:
                        ws.page_setup.fitToWidth = int(raw_ps["fit_to_width"])
                    if raw_ps.get("fit_to_height") is not None:
                        ws.page_setup.fitToHeight = int(raw_ps["fit_to_height"])
                if raw_ps.get("print_area"):
                    ws.print_area = validate_range_ref(str(raw_ps["print_area"]))
                if raw_ps.get("print_title_rows"):
                    ws.print_title_rows = str(raw_ps["print_title_rows"]).strip()
                if raw_ps.get("print_title_cols"):
                    ws.print_title_cols = str(raw_ps["print_title_cols"]).strip()
                if raw_ps.get("center_horizontally") is not None:
                    ws.print_options.horizontalCentered = bool(raw_ps["center_horizontally"])

            # Conditional formatting rules (cell_is, contains_text, formula, color_scale, data_bar)
            cf_applied = 0
            for raw_cf_spec in (op.get("conditional_formatting") or []):
                if not isinstance(raw_cf_spec, dict):
                    raise ValueError("Each conditional_formatting entry must be a dict")
                cf_spec = dict(raw_cf_spec)
                # Normalize nested shorthand specs like {"range": "L94:AY94", "cell_is": {"operator": "notEqual", "formula": 0, ...}}
                for nested_cf_type in ("cell_is", "contains_text", "formula", "color_scale", "data_bar"):
                    if isinstance(cf_spec.get(nested_cf_type), dict):
                        nested_val = cf_spec.pop(nested_cf_type)
                        cf_spec.setdefault("type", nested_cf_type)
                        for nk, nv in nested_val.items():
                            cf_spec.setdefault(nk, nv)
                        break
                cf_range = validate_range_ref(str(cf_spec.get("range") or cf_spec.get("cell_range") or ""))
                cf_type = str(cf_spec.get("type", "cell_is")).strip().lower().replace("-", "_")

                def _build_cf_style(spec: Dict[str, Any]):
                    merged = dict(spec)
                    for sub_k in ("style", "formatting"):
                        if isinstance(spec.get(sub_k), dict):
                            for sk, sv in spec[sub_k].items():
                                merged.setdefault(sk, sv)
                    font_sub = merged.get("font") if isinstance(merged.get("font"), dict) else {}
                    fill_sub = merged.get("fill") if isinstance(merged.get("fill"), dict) else {}
                    f_color = self._normalize_hex_color(
                        merged.get("font_color") or font_sub.get("color") or merged.get("color")
                    )
                    b_color = self._normalize_hex_color(
                        merged.get("bg_color")
                        or merged.get("fill_color")
                        or fill_sub.get("bg_color")
                        or fill_sub.get("fg_color")
                        or fill_sub.get("color")
                        or (merged.get("fill") if isinstance(merged.get("fill"), str) else None)
                    )
                    has_bold = ("bold" in merged) or ("bold" in font_sub)
                    has_italic = ("italic" in merged) or ("italic" in font_sub)
                    bold_v = bool(merged["bold"]) if "bold" in merged else (bool(font_sub["bold"]) if "bold" in font_sub else None)
                    italic_v = bool(merged["italic"]) if "italic" in merged else (bool(font_sub["italic"]) if "italic" in font_sub else None)
                    cf_font = (
                        Font(
                            color=f_color,
                            bold=bold_v,
                            italic=italic_v,
                        )
                        if (f_color or has_bold or has_italic)
                        else None
                    )
                    cf_fill = (
                        PatternFill(start_color=b_color, end_color=b_color, fill_type="solid")
                        if b_color
                        else None
                    )
                    return cf_font, cf_fill

                if cf_type == "color_scale":
                    min_c = self._normalize_hex_color(cf_spec.get("min_color") or "#F8696B") or "F8696B"
                    max_c = self._normalize_hex_color(cf_spec.get("max_color") or "#63BE7B") or "63BE7B"
                    mid_c = self._normalize_hex_color(cf_spec.get("mid_color")) if cf_spec.get("mid_color") else None
                    if mid_c:
                        rule_obj = ColorScaleRule(
                            start_type="min", start_color=min_c,
                            mid_type="percentile", mid_value=50, mid_color=mid_c,
                            end_type="max", end_color=max_c,
                        )
                    else:
                        rule_obj = ColorScaleRule(
                            start_type="min", start_color=min_c,
                            end_type="max", end_color=max_c,
                        )
                elif cf_type == "data_bar":
                    bar_c = self._normalize_hex_color(cf_spec.get("color") or cf_spec.get("bg_color") or "#638EC6") or "638EC6"
                    rule_obj = DataBarRule(start_type="min", end_type="max", color=bar_c)
                elif cf_type in ("contains_text", "text"):
                    needle = str(cf_spec.get("text") or cf_spec.get("value") or "").replace('"', '""')
                    if not needle:
                        raise ValueError("contains_text conditional_formatting requires 'text'")
                    top_left = cf_range.split(":")[0]
                    cf_font, cf_fill = _build_cf_style(cf_spec)
                    rule_obj = FormulaRule(
                        formula=[f'ISNUMBER(SEARCH("{needle}",{top_left}))'],
                        font=cf_font,
                        fill=cf_fill,
                    )
                elif cf_type == "formula":
                    raw_f = cf_spec.get("formula")
                    if not raw_f:
                        raise ValueError("formula conditional_formatting requires 'formula'")
                    f_list = [str(x).lstrip("=") for x in (raw_f if isinstance(raw_f, list) else [raw_f])]
                    cf_font, cf_fill = _build_cf_style(cf_spec)
                    rule_obj = FormulaRule(formula=f_list, font=cf_font, fill=cf_fill)
                else:
                    op_name = str(cf_spec.get("operator") or "lessThan")
                    raw_f = cf_spec.get("formula", cf_spec.get("value"))
                    if raw_f is None:
                        raise ValueError("cell_is conditional_formatting requires 'formula' or 'value'")
                    f_list = [str(x) for x in (raw_f if isinstance(raw_f, list) else [raw_f])]
                    cf_font, cf_fill = _build_cf_style(cf_spec)
                    rule_obj = CellIsRule(operator=op_name, formula=f_list, font=cf_font, fill=cf_fill)

                ws.conditional_formatting.add(cf_range, rule_obj)
                cf_applied += 1

            comments_updated = 0
            comments_deleted = 0
            raw_comments = op.get("comments") if op.get("comments") is not None else op.get("notes")
            if raw_comments is not None:
                tc_map = getattr(wb_obj, "_m365_threaded_comments", None)
                if not isinstance(tc_map, dict):
                    tc_map = {}
                    setattr(wb_obj, "_m365_threaded_comments", tc_map)
                persons_map = getattr(wb_obj, "_m365_comment_persons", None)
                if not isinstance(persons_map, dict):
                    persons_map = {}
                    setattr(wb_obj, "_m365_comment_persons", persons_map)
                c_upd, c_del, c_warns = apply_comment_operations(ws, raw_comments, tc_map, persons_map)
                comments_updated += c_upd
                comments_deleted += c_del
                cells_formatted += c_upd + c_del
                for cw in c_warns:
                    if cw not in op_warnings:
                        op_warnings.append(cw)

            scenarios_updated = 0
            scenarios_deleted = 0
            scenarios_restored = 0
            scenario_applied: Optional[str] = None
            raw_scenarios = op.get("scenarios")
            raw_copy_scenarios = op.get("copy_scenarios_from")
            raw_apply_scenario = op.get("apply_scenario")
            if (
                raw_scenarios is not None
                or raw_copy_scenarios is not None
                or raw_apply_scenario is not None
            ):
                sc_map = getattr(wb_obj, "_m365_scenarios", None)
                if not isinstance(sc_map, dict):
                    sc_map = {}
                    setattr(wb_obj, "_m365_scenarios", sc_map)
                s_upd, s_del, s_rest, s_app, s_warns = apply_scenario_operations(
                    ws,
                    sc_map,
                    scenarios_spec=raw_scenarios,
                    copy_from=raw_copy_scenarios,
                    apply_scenario=str(raw_apply_scenario) if raw_apply_scenario is not None else None,
                )
                scenarios_updated += s_upd
                scenarios_deleted += s_del
                scenarios_restored += s_rest
                if s_app is not None:
                    scenario_applied = s_app
                cells_formatted += s_upd + s_del + s_rest + (1 if s_app else 0)
                for sw in s_warns:
                    if sw not in op_warnings:
                        op_warnings.append(sw)

            total_cells += cells_formatted
            sh_summary: Dict[str, Any] = {
                "sheet_name": ws.title,
                "styled_ranges": styled_ranges,
                "cells_formatted": cells_formatted,
                "column_widths_set": len(applied_widths),
                "freeze_panes": ws.freeze_panes,
            }
            if comments_updated:
                sh_summary["comments_updated"] = comments_updated
            if comments_deleted:
                sh_summary["comments_deleted"] = comments_deleted
            if scenarios_updated:
                sh_summary["scenarios_updated"] = scenarios_updated
            if scenarios_deleted:
                sh_summary["scenarios_deleted"] = scenarios_deleted
            if scenarios_restored:
                sh_summary["scenarios_restored"] = scenarios_restored
            if scenario_applied:
                sh_summary["scenario_applied"] = scenario_applied
            if styles_copied_cells:
                sh_summary["styles_copied_cells"] = styles_copied_cells
            if merges_applied:
                sh_summary["merged_ranges_applied"] = merges_applied
            if rows_hidden_count:
                sh_summary["rows_visibility_updated"] = rows_hidden_count
            if cols_hidden_count:
                sh_summary["columns_visibility_updated"] = cols_hidden_count
            if outline_groups_applied:
                sh_summary["outline_groups_applied"] = outline_groups_applied
            if images_cloned:
                sh_summary["images_cloned"] = images_cloned
            if images_skipped_dups:
                sh_summary["images_skipped_duplicates"] = images_skipped_dups
            if cf_applied:
                sh_summary["conditional_formatting_rules_added"] = cf_applied
            if colors_replaced_stats is not None:
                sh_summary["colors_replaced"] = colors_replaced_stats
            sheet_summaries.append(sh_summary)

        sheets_modified = list(dict.fromkeys(s["sheet_name"] for s in sheet_summaries))
        use_compact = (verbose is False) or (verbose is None and len(sheet_summaries) > 10)
        out: Dict[str, Any] = {
            "status": "success",
            "workbook_id": workbook_id,
            "sheets_formatted": len(sheet_summaries),
            "total_cells_formatted": total_cells,
        }
        if use_compact:
            out["sheets_modified"] = sheets_modified
            out["compact_summary"] = True
        else:
            out["sheets"] = sheet_summaries
        if total_colors_replaced:
            out["total_colors_replaced"] = total_colors_replaced
        if applied_sheet_order is not None:
            out["sheet_order"] = applied_sheet_order
            out["active_sheet"] = applied_active_sheet
        if op_warnings:
            out["warnings"] = op_warnings
        return sanitize_for_json(out), sheets_modified

    async def list_cell_styles(self, workbook_id: str) -> Dict[str, Any]:
        """List workbook named styles and built-in Excel financial-model style presets."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        wb = entry["workbook_object"]
        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "workbook_named_styles": list(wb.named_styles),
            "built_in_presets": list(_NAMED_CELL_STYLE_PRESETS.keys()),
        })

    async def apply_cell_style(
        self,
        workbook_id: str,
        sheet_name: Optional[str],
        cell_range: str,
        style_name: str,
        overrides: Optional[Dict[str, Any]] = None,
        number_format: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Apply a named Excel cell style (e.g. 'Good', 'Input', 'Total', 'Heading 1') to a range."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            ws = self._get_sheet(entry, sheet_name)

            resolved_style = self._ensure_named_style(wb, style_name)
            min_col, min_row, max_col, max_row, normalized_ref = self._resolve_format_bounds(
                ws, cell_range
            )

            cells_styled = 0
            for r in range(min_row, max_row + 1):
                for c in range(min_col, max_col + 1):
                    cell_obj = ws.cell(row=r, column=c)
                    cell_obj.style = resolved_style
                    if number_format:
                        cell_obj.number_format = str(number_format)
                    if overrides:
                        self._apply_cell_formatting(cell_obj, overrides)
                    cells_styled += 1

            await self._save_working_copy(entry, sheet_names=ws.title)
            sheet_title = ws.title
        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": sheet_title,
            "range": normalized_ref,
            "style_name": resolved_style,
            "cells_styled": cells_styled,
        })

    _KNOWN_CELL_FORMAT_KEYS = frozenset({
        "clear_formatting", "cell_style", "style_name",
        "font", "bold", "italic", "underline", "strike", "strikethrough",
        "font_size", "size", "font_color", "color", "font_name", "font_family", "name",
        "bg_color", "background_color", "fill_color", "fill",
        "alignment", "horizontal", "horizontal_alignment", "h_align", "align", "halign",
        "vertical", "vertical_alignment", "v_align", "valign",
        "wrap_text", "wrap", "text_wrap", "shrink_to_fit", "indent", "text_rotation",
        "border", "borders", "border_color",
        "border_top", "border_bottom", "border_left", "border_right",
        "box_border", "outer_border",
        "number_format", "num_format", "num_fmt", "format_code",
    })

    @staticmethod
    def _safe_image_bytes(img: Any) -> bytes:
        """Read image bytes and immediately re-hydrate openpyxl's BytesIO ref (which _data() closes)."""
        raw = img._data()
        img.ref = io.BytesIO(raw)
        return raw

    @staticmethod
    def _compute_image_abs_geometry(src_ws: Any, src_img: Any) -> Tuple[int, int, int, int]:
        """Compute exact rendered (x_emu, y_emu, cx_emu, cy_emu) of a source worksheet image."""
        anc = getattr(src_img, "anchor", None)
        fallback_cx = int(pixels_to_EMU(float(getattr(src_img, "width", 100) or 100)))
        fallback_cy = int(pixels_to_EMU(float(getattr(src_img, "height", 50) or 50)))

        if isinstance(anc, AbsoluteAnchor) and anc.pos is not None and anc.ext is not None:
            return int(anc.pos.x), int(anc.pos.y), int(anc.ext.cx), int(anc.ext.cy)

        def _col_emu(col_0: int) -> int:
            dim = src_ws.column_dimensions.get(get_column_letter(col_0 + 1))
            w = float(dim.width) if (dim is not None and dim.width is not None) else 8.43
            return int(pixels_to_EMU(max(1.0, w * 7.0 + 5.0)))

        def _row_emu(row_0: int) -> int:
            dim = src_ws.row_dimensions.get(row_0 + 1)
            h = float(dim.height) if (dim is not None and dim.height is not None) else 15.0
            return int(round(max(1.0, h) * 12700.0))

        frm = getattr(anc, "_from", None)
        if frm is None:
            return 0, 0, fallback_cx, fallback_cy

        x1 = sum(_col_emu(c) for c in range(int(frm.col))) + int(frm.colOff or 0)
        y1 = sum(_row_emu(r) for r in range(int(frm.row))) + int(frm.rowOff or 0)

        if isinstance(anc, OneCellAnchor) and anc.ext is not None:
            return x1, y1, int(anc.ext.cx), int(anc.ext.cy)

        to = getattr(anc, "to", None)
        if isinstance(anc, TwoCellAnchor) and to is not None:
            x2 = sum(_col_emu(c) for c in range(int(to.col))) + int(to.colOff or 0)
            y2 = sum(_row_emu(r) for r in range(int(to.row))) + int(to.rowOff or 0)
            cx = (x2 - x1) if x2 > x1 else fallback_cx
            cy = (y2 - y1) if y2 > y1 else fallback_cy
            return x1, y1, cx, cy

        return x1, y1, fallback_cx, fallback_cy

    @staticmethod
    def _normalize_hex_color(color: Any) -> Optional[str]:
        """Normalize a hex color string ('#1F4E79', '1f4e79', 'FF1F4E79') for openpyxl."""
        if color is None:
            return None
        raw = str(color).strip().lstrip("#").upper()
        if len(raw) == 3 and all(ch in "0123456789ABCDEF" for ch in raw):
            return "".join(ch * 2 for ch in raw)
        if len(raw) in (6, 8) and all(ch in "0123456789ABCDEF" for ch in raw):
            return raw
        logger.warning(f"Ignoring invalid hex color: '{color}'")
        return None

    @classmethod
    def _make_side(cls, spec: Any, default_color: str = "000000") -> Side:
        """Build an openpyxl Side from a bool, style string, or {'style', 'color'} dict."""
        valid_styles = {
            "thin", "medium", "thick", "double", "dashed", "dotted",
            "hair", "mediumDashed", "dashDot", "mediumDashDot",
            "dashDotDot", "mediumDashDotDot", "slantDashDot",
        }
        if spec is None or spec is False:
            return Side(style=None)
        if spec is True:
            return Side(style="thin", color=default_color)
        if isinstance(spec, str):
            s = spec.strip()
            if not s or s.lower() == "none":
                return Side(style=None)
            style_val = s if s in valid_styles else "thin"
            return Side(style=style_val, color=default_color)
        if isinstance(spec, dict):
            raw_style = str(spec.get("style", "thin")).strip()
            if not raw_style or raw_style.lower() == "none":
                return Side(style=None)
            style_val = raw_style if raw_style in valid_styles else "thin"
            col = cls._normalize_hex_color(spec.get("color")) or default_color
            return Side(style=style_val, color=col)
        return Side(style="thin", color=default_color)

    @staticmethod
    def _expand_column_spec(col_spec: Union[str, int]) -> List[str]:
        """Expand 'A', 'B:G', or 1-based column index into uppercase column letters."""
        if isinstance(col_spec, int):
            if col_spec < 1 or col_spec > 16384:
                raise ValueError(f"Column index must be between 1 and 16384, got {col_spec}")
            return [get_column_letter(col_spec)]
        spec = str(col_spec).strip().strip("\"'").strip().upper().replace("$", "")
        if not spec:
            raise ValueError("Column specification cannot be empty")
        if spec.isdigit():
            idx = int(spec)
            if idx < 1 or idx > 16384:
                raise ValueError(f"Column index must be between 1 and 16384, got {idx}")
            return [get_column_letter(idx)]
        if ":" in spec:
            parts = spec.split(":", 1)
            start_s, end_s = parts[0].strip().strip("\"'").strip(), parts[1].strip().strip("\"'").strip()
            if not (start_s.isalpha() and end_s.isalpha()):
                raise ValueError(f"Invalid column range: '{col_spec}' (expected e.g. 'B:G')")
            start_idx = column_index_from_string(start_s)
            end_idx = column_index_from_string(end_s)
            if start_idx > 16384 or end_idx > 16384:
                raise ValueError(f"Column range out of bounds (max XFD=16384): '{col_spec}'")
            if end_idx < start_idx:
                start_idx, end_idx = end_idx, start_idx
            return [get_column_letter(i) for i in range(start_idx, end_idx + 1)]
        if spec.isalpha():
            col_i = column_index_from_string(spec)
            if col_i > 16384:
                raise ValueError(f"Column '{col_spec}' exceeds max Excel column XFD (16384)")
            return [spec]
        raise ValueError(f"Invalid column specification: '{col_spec}' (expected e.g. 'A' or 'B:G')")

    @staticmethod
    def _expand_row_spec(row_spec: Union[str, int]) -> List[int]:
        """Expand 1, '1', or '2:10' into 1-based row indices."""
        if isinstance(row_spec, int):
            if row_spec < 1 or row_spec > 1048576:
                raise ValueError(f"Row index must be between 1 and 1048576, got {row_spec}")
            return [row_spec]
        spec = str(row_spec).strip().strip("\"'").strip().replace("$", "")
        if ":" in spec:
            start_s, end_s = spec.split(":", 1)
            start_r = int(start_s.strip().strip("\"'").strip())
            end_r = int(end_s.strip().strip("\"'").strip())
            if start_r < 1 or end_r < 1 or start_r > 1048576 or end_r > 1048576:
                raise ValueError(f"Row indices must be between 1 and 1048576: '{row_spec}'")
            if end_r < start_r:
                start_r, end_r = end_r, start_r
            return list(range(start_r, end_r + 1))
        idx = int(spec)
        if idx < 1 or idx > 1048576:
            raise ValueError(f"Row index must be between 1 and 1048576, got {idx}")
        return [idx]

    _MAX_EXPLICIT_FORMAT_CELLS = 100_000

    @classmethod
    def _assert_format_cell_cap(cls, min_col: int, min_row: int, max_col: int, max_row: int, raw_ref: str) -> None:
        cell_count = (max_col - min_col + 1) * (max_row - min_row + 1)
        if cell_count > cls._MAX_EXPLICIT_FORMAT_CELLS:
            raise ValueError(
                f"Formatting range '{raw_ref}' spans {cell_count:,} cells (max {cls._MAX_EXPLICIT_FORMAT_CELLS:,} per rule). "
                "Narrow the range to populated rows/columns, or use column_widths/row_heights for whole-sheet sizing."
            )

    @classmethod
    def _resolve_format_bounds(cls, ws, cell_range: str) -> Tuple[int, int, int, int, str]:
        """Resolve 'A1', 'A1:G10', row range '1:1', or column range 'B:G' to 1-based bounds."""
        raw = str(cell_range).strip().upper().replace("$", "")
        if re.match(r"^[1-9][0-9]*:[1-9][0-9]*$", raw):
            r1, r2 = (int(x) for x in raw.split(":", 1))
            if r1 > 1048576 or r2 > 1048576:
                raise ValueError(f"Row range out of bounds (max 1048576): '{cell_range}'")
            if r2 < r1:
                r1, r2 = r2, r1
            cells_dict = getattr(ws, "_cells", None)
            if isinstance(cells_dict, dict) and cells_dict:
                pop_cols = [
                    c for (_r, c), cobj in cells_dict.items()
                    if cobj is not None and cobj.value is not None
                ]
                max_col = max(pop_cols) if pop_cols else min(max(ws.max_column or 1, 1), 50)
            else:
                max_col = max(ws.max_column or 1, 1)
            cls._assert_format_cell_cap(1, r1, max_col, r2, cell_range)
            return 1, r1, max_col, r2, f"A{r1}:{get_column_letter(max_col)}{r2}"
        if re.match(r"^[A-Z]{1,3}:[A-Z]{1,3}$", raw):
            c1_s, c2_s = raw.split(":", 1)
            c1 = column_index_from_string(c1_s)
            c2 = column_index_from_string(c2_s)
            if c1 > 16384 or c2 > 16384:
                raise ValueError(f"Column range out of bounds (max XFD=16384): '{cell_range}'")
            if c2 < c1:
                c1, c2 = c2, c1
            # Use sparse populated max_row to avoid formatting 1,048,576 empty ghost rows
            cells_dict = getattr(ws, "_cells", None)
            if isinstance(cells_dict, dict) and cells_dict:
                pop_rows = [
                    r for (r, _c), cobj in cells_dict.items()
                    if cobj is not None and cobj.value is not None
                ]
                max_row = max(pop_rows) if pop_rows else min(max(ws.max_row or 1, 1), 100)
            else:
                max_row = max(ws.max_row or 1, 1)
            cls._assert_format_cell_cap(c1, 1, c2, max_row, cell_range)
            return c1, 1, c2, max_row, f"{get_column_letter(c1)}1:{get_column_letter(c2)}{max_row}"

        clean_ref = validate_range_ref(raw)
        if ":" in clean_ref:
            min_col, min_row, max_col, max_row = range_boundaries(clean_ref)
            if min_col > max_col:
                min_col, max_col = max_col, min_col
            if min_row > max_row:
                min_row, max_row = max_row, min_row
            cls._assert_format_cell_cap(min_col, min_row, max_col, max_row, cell_range)
            return min_col, min_row, max_col, max_row, f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"
        col_l, row_i = coordinate_from_string(clean_ref)
        col_i = column_index_from_string(col_l)
        return col_i, row_i, col_i, row_i, clean_ref

    @staticmethod
    def _compute_auto_fit_widths(
        ws,
        min_width: float = 10.0,
        max_width: float = 60.0,
        padding: float = 4.0,
        layout: Optional[Any] = None,
    ) -> Dict[str, float]:
        """Estimate display width per populated column via sparse ws._cells (O(populated), ghost-row safe)."""
        widths: Dict[str, float] = {}
        lay = layout or analyze_worksheet_layout(ws)
        overflow_cells = lay.overflow_banner_cells
        best_by_col: Dict[int, float] = {}

        cells_dict = getattr(ws, "_cells", None)
        if isinstance(cells_dict, dict):
            cell_iter = (
                (r, c, cobj)
                for (r, c), cobj in list(cells_dict.items())
                if cobj is not None and cobj.value is not None
            )
        else:
            max_col = ws.max_column or 0
            max_row = ws.max_row or 0
            cell_iter = (
                (r, c, ws.cell(row=r, column=c))
                for c in range(1, max_col + 1)
                for r in range(1, max_row + 1)
            )

        for row_idx, col_idx, cell in cell_iter:
            if (row_idx, col_idx) in overflow_cells:
                continue
            val = cell.value
            if val is None:
                continue
            if isinstance(val, str) and val.startswith("="):
                # Formulas evaluate to numbers/text; reserve comfortable width for formatted values
                num_fmt = cell.number_format or ""
                est = 15.0 if any(ch in num_fmt for ch in ("$", "€", "£", "#", "0", "%")) else 12.0
            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                num_fmt = cell.number_format or ""
                if "%" in num_fmt:
                    est = float(len(f"{val * 100:.1f}%")) + 1.0
                elif any(ch in num_fmt for ch in ("$", "€", "£", ",")):
                    # Account for Option-A trailing-comma scaling (e.g. $#,##0, divides display by 10^3n)
                    first_sec = num_fmt.split(";")[0]
                    trailing_commas = len(first_sec) - len(first_sec.rstrip(","))
                    disp_val = abs(val) / (1000 ** trailing_commas) if trailing_commas > 0 else abs(val)
                    est = float(len(f"$({disp_val:,.0f})")) if ".00" not in first_sec else float(len(f"$({disp_val:,.2f})"))
                else:
                    est = float(len(str(val)))
            else:
                lines = str(val).splitlines() or [""]
                est = float(max(len(line) for line in lines))
            if cell.font and cell.font.bold:
                est *= 1.1
            if est > best_by_col.get(col_idx, 0.0):
                best_by_col[col_idx] = est

        for col_idx in sorted(best_by_col):
            best = best_by_col[col_idx]
            if best > 0:
                col_letter = get_column_letter(col_idx)
                widths[col_letter] = round(max(min_width, min(max_width, best + padding)), 2)
        return widths

    @classmethod
    def _ensure_named_style(cls, wb, style_name: str) -> str:
        """Ensure a named cell style exists on the workbook, registering built-in presets on demand."""
        if not style_name or not isinstance(style_name, str):
            raise ValueError("style_name must be a non-empty string")
        cleaned = style_name.strip()

        # Exact match in workbook already
        if cleaned in wb.named_styles:
            return cleaned

        # Case-insensitive match against existing workbook styles
        for existing in wb.named_styles:
            if existing.lower() == cleaned.lower():
                return existing

        # Match against built-in presets (case-insensitive)
        preset_key = None
        for key in _NAMED_CELL_STYLE_PRESETS:
            if key.lower() == cleaned.lower():
                preset_key = key
                break

        if preset_key is None:
            raise ValueError(
                f"Named style '{style_name}' not found. "
                f"Available presets: {list(_NAMED_CELL_STYLE_PRESETS.keys())}, "
                f"workbook styles: {list(wb.named_styles)}"
            )

        spec = _NAMED_CELL_STYLE_PRESETS[preset_key]
        ns = NamedStyle(name=preset_key)
        if "font" in spec:
            ns.font = Font(**spec["font"])
        if "fill" in spec:
            hex_bg = cls._normalize_hex_color(spec["fill"])
            if hex_bg:
                ns.fill = PatternFill(start_color=hex_bg, end_color=hex_bg, fill_type="solid")
        if "border" in spec:
            bspec = spec["border"]
            bcol = cls._normalize_hex_color(bspec.get("color")) or "000000"
            if "all" in bspec:
                s = cls._make_side(bspec["all"], bcol)
                ns.border = Border(left=s, right=s, top=s, bottom=s)
            else:
                ns.border = Border(
                    left=cls._make_side(bspec.get("left"), bcol),
                    right=cls._make_side(bspec.get("right"), bcol),
                    top=cls._make_side(bspec.get("top"), bcol),
                    bottom=cls._make_side(bspec.get("bottom"), bcol),
                )
        wb.add_named_style(ns)
        return preset_key

    @classmethod
    def _resolve_multi_format_bounds(
        cls, ws, cell_range: Union[str, List[str]]
    ) -> List[Tuple[int, int, int, int, str]]:
        """Resolve a single range, comma-separated multi-range ('G2:G4, G6:G9, G15'), or list of ranges."""
        parts = (
            [str(p).strip() for p in cell_range if str(p).strip()]
            if isinstance(cell_range, (list, tuple))
            else [p.strip() for p in str(cell_range).split(",") if p.strip()]
        )
        if not parts:
            raise ValueError("Range specification cannot be empty")
        return [cls._resolve_format_bounds(ws, part) for part in parts]

    def _auto_color_financial_sheet(
        self,
        ws,
        all_layouts: Optional[Dict[str, Any]] = None,
        mag_spec: Optional[Any] = None,
    ) -> int:
        """Apply layout-agnostic institutional Wall Street styling across arbitrary multi-table sheets.

        Powered by IMP-003 (`analyze_worksheet_layout`) and IMP-001 (Option-A Smart Magnitude):
          - NEVER assumes headers are on Row 1 or row labels are in Column A.
          - Supports stacked & side-by-side multi-table layouts, indented Wall Street sheets,
            4-line institutional title blocks, section banners, mid-table sub-headers, 2-way
            sensitivity matrices, and multilingual formula-AST + keyword subtotal/grand-total tiers.
          - Applies Option-A trailing-comma currency scaling ($#,##0, / $#,##0,,) ONLY when an
            institutional magnitude header is present (syncing Row 4 automatically so cell display
            and header declaration always match 100%; Assumptions tabs remain in exact base currency
            with transparent Row 4 labeling; per-share/per-unit rows stay in exact $#,##0.00).
        Runs BEFORE explicit caller `styles`, so explicit overrides always win.
        """
        colored = 0
        max_r = ws.max_row or 0
        max_c = ws.max_column or 0
        if max_r == 0 or max_c == 0:
            return 0

        wb = getattr(ws, "parent", None)
        header_meta = getattr(wb, "_m365_header_metadata", None) if wb is not None else None
        if all_layouts is None:
            all_layouts = (
                {s.title: analyze_worksheet_layout(s) for s in wb.worksheets}
                if wb is not None
                else {ws.title: analyze_worksheet_layout(ws)}
            )
        layout = all_layouts.get(ws.title) or analyze_worksheet_layout(ws)
        if mag_spec is None:
            mag_spec = (
                resolve_workbook_magnitude(wb, layouts=all_layouts, header_metadata=header_meta)
                if wb is not None
                else build_magnitude_spec(currency="USD", scale_name="exact", display_scaled=False)
            )

        # Golden Safety Rule: Option-A trailing-comma scaling ($#,##0, / $#,##0,,) is applied ONLY
        # when the workbook/sheet visibly declares that magnitude in its institutional header block
        # (never silently divide numbers on an unheaded legacy 'Line Item ($)' sheet!).
        has_institutional_header = bool(
            header_meta is not None
            or layout.declared_magnitude is not None
            or any(l.declared_magnitude is not None for l in all_layouts.values())
        )
        non_monetary_sheets = set((header_meta or {}).get("non_monetary_sheets") or [])
        is_non_monetary_sheet = (ws.title or "").strip().lower() in non_monetary_sheets
        title_low = (ws.title or "").lower()
        is_assumptions_sheet = any(kw in title_low for kw in ("assumption", "input", "driver"))

        exact_currency_fmt = f'{mag_spec.currency_symbol}#,##0;({mag_spec.currency_symbol}#,##0);"-"'
        stmt_currency_fmt = (
            mag_spec.currency_format
            if (has_institutional_header and not is_non_monetary_sheet)
            else (
                mag_spec.currency_format
                if not mag_spec.display_scaled
                else exact_currency_fmt
            )
        )

        # 1. Style 4-line institutional TITLE_BLOCK (and synchronize Row 4 magnitude label when auto-resolved)
        if layout.title_block is not None:
            tb = layout.title_block
            tcol = tb.min_col
            tb_span_max_col = max(
                [b.max_col for b in layout.data_blocks()] or [max_c]
            )
            tb_rows = list(range(tb.min_row, tb.max_row + 1))

            # Sync Row 4 (magnitude line) automatically when created via header_metadata(magnitude='auto')
            if header_meta is not None and not is_non_monetary_sheet and len(tb_rows) >= 4:
                mag_row = tb.min_row + 3
                if is_assumptions_sheet:
                    ws.cell(row=mag_row, column=tcol).value = (
                        f"Input Basis: Exact {mag_spec.currency_code} {mag_spec.currency_symbol} "
                        f"(Statements Presented {mag_spec.header_label})"
                    )
                else:
                    ws.cell(row=mag_row, column=tcol).value = mag_spec.header_label

            for idx, r in enumerate(tb_rows):
                c_obj = ws.cell(row=r, column=tcol)
                if idx == 0:
                    self._apply_cell_formatting(c_obj, {"bold": True, "font_size": 14, "font_color": "#1F4E79", "horizontal": "left"})
                elif idx == 1:
                    self._apply_cell_formatting(c_obj, {"bold": True, "font_size": 11, "font_color": "#1F2937", "horizontal": "left"})
                elif idx == 2:
                    self._apply_cell_formatting(c_obj, {"italic": True, "font_size": 10, "font_color": "#4B5563", "horizontal": "left"})
                else:
                    self._apply_cell_formatting(c_obj, {"bold": True, "italic": True, "font_size": 10, "font_color": "#1F4E79", "horizontal": "left"})
                colored += 1
            # Clean thin bottom rule beneath the last line of the institutional title block
            last_tb_r = tb_rows[-1]
            for c in range(tcol, tb_span_max_col + 1):
                self._apply_cell_formatting(ws.cell(row=last_tb_r, column=c), {"border": {"bottom": "thin", "color": "#1F4E79"}})
            if last_tb_r + 1 <= max_r and all(ws.cell(row=last_tb_r + 1, column=c).value is None for c in range(1, max_c + 1)):
                ws.row_dimensions[last_tb_r + 1].height = 8

        # 2. Style SECTION_BANNER blocks (e.g. 'Table 2: WACC vs. Exit Multiple')
        for blk in layout.blocks:
            if blk.kind != "SECTION_BANNER":
                continue
            for r in range(blk.min_row, blk.max_row + 1):
                c_obj = ws.cell(row=r, column=blk.min_col)
                self._apply_cell_formatting(c_obj, {"bold": True, "font_size": 11, "font_color": "#1F4E79", "horizontal": "left"})
                colored += 1

        # 3. Style every MATRIX_TABLE (2-way sensitivity tables at ANY row/col on ANY sheet)
        for blk in layout.blocks:
            if blk.kind != "MATRIX_TABLE":
                continue
            hr = blk.matrix_header_row or blk.min_row
            ac = blk.matrix_axis_col or blk.min_col
            corner = ws.cell(row=hr, column=ac)
            if corner.value is not None:
                self._apply_cell_formatting(corner, {"bold": True, "font_color": "#1F4E79", "bg_color": "#F2F4F8"})
                colored += 1
            for c in range(ac + 1, blk.max_col + 1):
                hc = ws.cell(row=hr, column=c)
                if hc.value is None:
                    continue
                self._apply_cell_formatting(hc, {"bold": True, "font_color": "0000FF", "bg_color": "#F2F4F8", "horizontal": "center"})
                cur_nf = (hc.number_format or "").strip()
                if (not cur_nf or cur_nf == "General") and isinstance(hc.value, (int, float)) and not isinstance(hc.value, bool):
                    hc.number_format = "0.0%" if 0 < abs(float(hc.value)) <= 2.5 else '0.0"x"'
                colored += 1
            for r in range(hr + 1, blk.max_row + 1):
                lc = ws.cell(row=r, column=ac)
                if lc.value is not None:
                    self._apply_cell_formatting(lc, {"bold": True, "font_color": "0000FF", "bg_color": "#F2F4F8", "horizontal": "right"})
                    cur_nf = (lc.number_format or "").strip()
                    if (not cur_nf or cur_nf == "General") and isinstance(lc.value, (int, float)) and not isinstance(lc.value, bool):
                        lc.number_format = "0.0%" if 0 < abs(float(lc.value)) <= 2.5 else '0.0"x"'
                    colored += 1
                for c in range(ac + 1, blk.max_col + 1):
                    cell_obj = ws.cell(row=r, column=c)
                    val = cell_obj.value
                    if val is None:
                        continue
                    is_fml = isinstance(val, str) and val.startswith("=")
                    is_num = isinstance(val, (int, float)) and not isinstance(val, bool)
                    if is_fml:
                        self._apply_cell_formatting(cell_obj, {"font_color": "008000" if "!" in val else "000000"})
                        colored += 1
                    elif is_num:
                        self._apply_cell_formatting(cell_obj, {"font_color": "0000FF"})
                        colored += 1
                    cur_nf = (cell_obj.number_format or "").strip()
                    if (is_fml or is_num) and (not cur_nf or cur_nf == "General"):
                        cell_obj.number_format = stmt_currency_fmt

        # 4. Style every DATA_TABLE independently at its own (min_row..max_row, min_col..max_col)
        dv_cells = collect_data_validation_cells(ws)
        for blk in layout.blocks:
            if blk.kind != "DATA_TABLE":
                continue
            hdr_set = set(blk.header_rows)
            blk_currency_fmt = exact_currency_fmt if (blk.is_assumptions_block or is_assumptions_sheet) else stmt_currency_fmt

            # 4a. Style Table Header Row(s) — navy white bold, integer '0' on numeric year/period headers
            for hr in blk.header_rows:
                row_pop = sum(1 for c in range(blk.min_col, blk.max_col + 1) if ws.cell(row=hr, column=c).value is not None)
                for c in range(blk.min_col, blk.max_col + 1):
                    hcell = ws.cell(row=hr, column=c)
                    if row_pop >= 2 and hcell.value is None:
                        continue
                    if not hcell.fill or hcell.fill.fill_type is None:
                        self._apply_cell_formatting(
                            hcell,
                            {
                                "bold": True,
                                "font_color": "#FFFFFF",
                                "bg_color": "#1F4E79",
                                "horizontal": "center" if (row_pop >= 2 and c >= blk.value_start_col) else "left",
                            },
                        )
                        if isinstance(hcell.value, (int, float)) and not isinstance(hcell.value, bool):
                            cur_nf = (hcell.number_format or "").strip()
                            if not cur_nf or cur_nf == "General":
                                hcell.number_format = "0"
                        colored += 1

            # 4b. Style Body Rows (SUBHEADER, DETAIL, SUBTOTAL, GRAND TOTAL)
            for r in range(blk.min_row, blk.max_row + 1):
                if r in hdr_set:
                    continue

                if r in blk.subheader_rows:
                    lbl_cell = ws.cell(row=r, column=blk.label_col)
                    if not lbl_cell.fill or lbl_cell.fill.fill_type is None:
                        self._apply_cell_formatting(
                            lbl_cell,
                            {"bold": True, "font_color": "#1F4E79", "bg_color": "#F2F4F8"},
                        )
                        colored += 1
                    continue

                row_label_raw = str(ws.cell(row=r, column=blk.label_col).value or "").strip()
                row_label = row_label_raw.lower()
                # Strip parenthetical method qualifiers (e.g. 'Enterprise Value (Gordon Growth)', 'Equity Value (Exit Multiple)')
                # for multiple/per-unit checks, while passing raw label to is_pct_label so '(WACC)' and '(% of Revenue)' are preserved.
                row_label_core = re.sub(r"\([^)]*\)", "", row_label).strip() or row_label
                is_pct_row = is_pct_label(row_label_raw)
                is_grand_total = r in blk.total_rows
                is_subtotal = r in blk.subtotal_rows

                # Determine row-level smart number format (with per-share / per-unit exact-currency protection)
                if is_per_unit_label(row_label_core):
                    row_num_fmt: Optional[str] = mag_spec.per_unit_format
                elif is_pct_row:
                    row_num_fmt = "0.0%"
                elif any(kw in row_label_core for kw in MULT_KEYWORDS):
                    row_num_fmt = '0.00"x"'
                elif any(kw in row_label_core for kw in FACTOR_KEYWORDS):
                    row_num_fmt = "0.000"
                elif any(kw in row_label_core for kw in PAYBACK_KEYWORDS):
                    row_num_fmt = "0.00"
                elif any(kw in row_label_core for kw in INT_COUNT_KEYWORDS):
                    row_num_fmt = "#,##0"
                elif any(kw in row_label_core for kw in TEXT_STATUS_KEYWORDS):
                    row_num_fmt = None
                else:
                    row_num_fmt = blk_currency_fmt

                tier_style: Optional[Dict[str, Any]] = None
                if is_grand_total:
                    tier_style = {
                        "bold": True,
                        "bg_color": "#D9E1F2",
                        "border": {"top": "thin", "bottom": "double"},
                    }
                elif is_subtotal:
                    tier_style = {
                        "bold": True,
                        "bg_color": "#EDF2F8",
                        "border": {"top": "thin", "bottom": "thin"},
                    }

                if tier_style is not None:
                    label_tier_style = {**tier_style, "font_color": "#000000"}
                    for lc in range(blk.min_col, blk.label_col + 1):
                        lbl_cell = ws.cell(row=r, column=lc)
                        if not lbl_cell.fill or lbl_cell.fill.fill_type is None:
                            self._apply_cell_formatting(lbl_cell, label_tier_style)

                for c in range(blk.value_start_col, blk.max_col + 1):
                    cell_obj = ws.cell(row=r, column=c)
                    val = cell_obj.value
                    if val is None:
                        continue
                    is_fml = isinstance(val, str) and val.startswith("=")
                    is_num = isinstance(val, (int, float)) and not isinstance(val, bool)

                    if is_fml:
                        color = "008000" if "!" in val else "000000"
                        fmt_dict: Dict[str, Any] = {"font_color": color}
                        if tier_style is not None and (not cell_obj.fill or cell_obj.fill.fill_type is None):
                            fmt_dict.update(tier_style)
                        self._apply_cell_formatting(cell_obj, fmt_dict)
                        colored += 1
                    elif is_num:
                        fmt_dict = {"font_color": "0000FF"}
                        if tier_style is not None and (not cell_obj.fill or cell_obj.fill.fill_type is None):
                            fmt_dict.update(tier_style)
                        self._apply_cell_formatting(cell_obj, fmt_dict)
                        colored += 1
                    elif isinstance(val, str) and (
                        (r, c) in dv_cells
                        or (c == blk.value_start_col and (blk.is_assumptions_block or is_assumptions_sheet))
                    ):
                        fmt_dict = {"font_color": "0000FF"}
                        if (r, c) in dv_cells and (not cell_obj.fill or cell_obj.fill.fill_type is None):
                            fmt_dict.update({"bold": True, "bg_color": "#EEF4FF", "horizontal": "center"})
                        elif tier_style is not None and (not cell_obj.fill or cell_obj.fill.fill_type is None):
                            fmt_dict.update(tier_style)
                        self._apply_cell_formatting(cell_obj, fmt_dict)
                        colored += 1

                    # Apply smart number format ONLY if cell is still unformatted ('General' / empty)
                    cur_nf = (cell_obj.number_format or "").strip()
                    if (is_fml or is_num) and (not cur_nf or cur_nf == "General"):
                        if row_num_fmt:
                            cell_obj.number_format = row_num_fmt

        # Institutional print/PDF setup: fit all columns cleanly to 1 landscape page wide
        try:
            ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0
        except (AttributeError, TypeError):
            pass

        return colored

    @staticmethod
    def _extract_style_rule(
        rule: Dict[str, Any],
        sheet_title: Optional[str] = None,
    ) -> Tuple[Union[str, List[str]], Optional[str], Optional[str], Optional[Dict[str, Any]]]:
        """Accept nested {'range'/'ranges', 'formatting': {...}} and flat {'range'/'ranges', 'bold': True, ...} style rules."""
        ref = (
            rule.get("ranges")
            or rule.get("range")
            or rule.get("cells")
            or rule.get("cell_range")
            or rule.get("range_ref")
        )
        if not ref:
            loc = f" on sheet '{sheet_title}'" if sheet_title else ""
            raise ValueError(f"Each style entry{loc} must include a 'range' or 'ranges' (e.g. 'A1:G1' or ['E12:E22', 'P12:P22'])")
        raw_style_val = rule.get("style")
        style_name = (
            rule.get("cell_style")
            or rule.get("style_name")
            or (raw_style_val if isinstance(raw_style_val, str) else None)
        )
        num_fmt = (
            rule.get("number_format")
            or rule.get("num_format")
            or rule.get("num_fmt")
            or rule.get("format_code")
        )
        reserved = {
            "range", "ranges", "cells", "cell_range", "range_ref",
            "formatting", "style", "format",
            "number_format", "num_format", "num_fmt", "format_code",
            "cell_style", "style_name",
        }
        merged_fmt: Dict[str, Any] = {}
        for k, v in rule.items():
            if k not in reserved:
                merged_fmt[k] = v
        for nested_key in ("style", "format", "formatting"):
            nested_val = rule.get(nested_key)
            if isinstance(nested_val, dict):
                merged_fmt.update(nested_val)
        normalized_ref: Union[str, List[str]] = (
            [str(p).strip() for p in ref if str(p).strip()]
            if isinstance(ref, (list, tuple))
            else str(ref)
        )
        return normalized_ref, style_name, num_fmt, (merged_fmt or None)

    @classmethod
    def _apply_named_style_to_cell(cls, wb, cell, style_name: str) -> None:
        resolved = cls._ensure_named_style(wb, style_name)
        cell.style = resolved

    def _apply_cell_formatting(self, cell, formatting: Dict[str, Any]) -> None:
        """Apply optional clear_formatting, named cell_style, font, fill, alignment, per-side borders, and number_format."""
        if formatting.get("clear_formatting"):
            cell.font = Font()
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()
            cell.alignment = Alignment()

        # 0. Optional named cell style applied first so explicit overrides merge cleanly on top
        raw_style = formatting.get("cell_style", formatting.get("style_name"))
        if raw_style:
            wb = getattr(getattr(cell, "parent", None), "parent", None)
            if wb is not None:
                self._apply_named_style_to_cell(wb, cell, str(raw_style))

        # 1. Font (merge with existing cell.font; supports both flat keys and nested 'font': {...})
        nested_font = formatting.get("font") if isinstance(formatting.get("font"), dict) else {}
        font_src: Dict[str, Any] = {**nested_font, **formatting}
        font_keys = {
            "bold", "italic", "underline", "strike", "strikethrough",
            "font_size", "size", "font_color", "color", "font_name", "font_family", "name",
        }
        if nested_font or any(k in formatting for k in (font_keys - {"size", "name"})):
            base_font = copy(cell.font) if cell.font else Font()
            font_kwargs: Dict[str, Any] = {
                "name": base_font.name,
                "size": base_font.size,
                "bold": base_font.bold,
                "italic": base_font.italic,
                "underline": base_font.underline,
                "strike": base_font.strike,
                "color": base_font.color,
            }
            if "bold" in font_src:
                font_kwargs["bold"] = bool(font_src["bold"])
            if "italic" in font_src:
                font_kwargs["italic"] = bool(font_src["italic"])
            if "underline" in font_src:
                u = font_src["underline"]
                font_kwargs["underline"] = "single" if u is True else (None if not u else str(u))
            if "strike" in font_src or "strikethrough" in font_src:
                font_kwargs["strike"] = bool(font_src.get("strike", font_src.get("strikethrough")))
            raw_sz = formatting.get("font_size", nested_font.get("size", nested_font.get("font_size")))
            if raw_sz is not None:
                font_kwargs["size"] = float(raw_sz)
            raw_fn = formatting.get("font_name") or formatting.get("font_family") or nested_font.get("name") or nested_font.get("font_name")
            if raw_fn:
                font_kwargs["name"] = str(raw_fn)
            raw_fc = formatting.get("font_color", formatting.get("color", nested_font.get("color", nested_font.get("font_color"))))
            if raw_fc is not None:
                norm_fc = self._normalize_hex_color(raw_fc)
                if norm_fc:
                    font_kwargs["color"] = norm_fc
            cell.font = Font(**font_kwargs)

        # 2. Fill (bg_color / background_color / fill_color / fill)
        raw_fill = formatting.get(
            "bg_color",
            formatting.get(
                "background_color",
                formatting.get("fill_color", formatting.get("fill")),
            ),
        )
        if raw_fill is not None:
            fill_type = "solid"
            color_val = raw_fill
            if isinstance(raw_fill, dict):
                fill_type = str(raw_fill.get("fill_type", raw_fill.get("patternType", "solid")))
                color_val = (
                    raw_fill.get("color")
                    or raw_fill.get("bg_color")
                    or raw_fill.get("fill_color")
                    or raw_fill.get("background_color")
                    or raw_fill.get("fg_color")
                    or raw_fill.get("start_color")
                    or raw_fill.get("fgColor")
                    or raw_fill.get("bgColor")
                )
            if color_val is None or str(color_val).lower() == "none":
                cell.fill = PatternFill(fill_type=None)
            else:
                norm_bg = self._normalize_hex_color(color_val)
                if norm_bg:
                    cell.fill = PatternFill(start_color=norm_bg, end_color=norm_bg, fill_type=fill_type)

        # 3. Alignment (merge with existing cell.alignment; supports flat keys, string shorthand 'alignment': 'center', aliases, or nested 'alignment': {...})
        raw_align_obj = formatting.get("alignment")
        nested_align = raw_align_obj if isinstance(raw_align_obj, dict) else {}
        align_str_shorthand = raw_align_obj if isinstance(raw_align_obj, str) and raw_align_obj.strip() else None
        align_src: Dict[str, Any] = {**nested_align, **formatting}
        align_keys = {
            "horizontal", "horizontal_alignment", "h_align", "align", "halign",
            "vertical", "vertical_alignment", "v_align", "valign",
            "wrap_text", "wrap", "text_wrap",
            "shrink_to_fit", "indent", "text_rotation",
        }
        if nested_align or align_str_shorthand or any(k in formatting for k in align_keys):
            base_align = copy(cell.alignment) if cell.alignment else Alignment()
            align_kwargs: Dict[str, Any] = {
                "horizontal": base_align.horizontal,
                "vertical": base_align.vertical,
                "wrap_text": base_align.wrap_text,
                "shrink_to_fit": base_align.shrink_to_fit,
                "indent": base_align.indent,
                "text_rotation": base_align.text_rotation,
            }
            raw_h = align_src.get(
                "horizontal",
                align_src.get(
                    "horizontal_alignment",
                    align_src.get(
                        "h_align",
                        align_src.get("align", align_src.get("halign", align_str_shorthand)),
                    ),
                ),
            )
            if raw_h is not None:
                h_str = str(raw_h).strip()
                align_kwargs["horizontal"] = "center" if h_str.lower() == "middle" else h_str
            raw_v = align_src.get(
                "vertical",
                align_src.get("vertical_alignment", align_src.get("v_align", align_src.get("valign"))),
            )
            if raw_v is not None:
                v_str = str(raw_v).strip()
                # Excel XML vertical alignment uses 'center', not 'middle'
                align_kwargs["vertical"] = "center" if v_str.lower() == "middle" else v_str
            if any(k in align_src for k in ("wrap_text", "wrap", "text_wrap")):
                raw_w = align_src.get("wrap_text", align_src.get("wrap", align_src.get("text_wrap")))
                align_kwargs["wrap_text"] = bool(raw_w)
            if "shrink_to_fit" in align_src:
                align_kwargs["shrink_to_fit"] = bool(align_src["shrink_to_fit"])
            if "indent" in align_src:
                align_kwargs["indent"] = int(align_src["indent"])
            if "text_rotation" in align_src:
                align_kwargs["text_rotation"] = int(align_src["text_rotation"])
            cell.alignment = Alignment(**align_kwargs)

        # 4. Border (supports bool, style string, dict with top/bottom/left/right/all/color, or border_* keys)
        border_spec = formatting.get("border", formatting.get("borders"))
        has_side_keys = any(
            k in formatting for k in ("border_top", "border_bottom", "border_left", "border_right")
        )
        if border_spec is not None or has_side_keys:
            base_border = copy(cell.border) if cell.border else Border()
            left_s = base_border.left
            right_s = base_border.right
            top_s = base_border.top
            bottom_s = base_border.bottom
            default_bcol = self._normalize_hex_color(formatting.get("border_color")) or "000000"

            if isinstance(border_spec, dict):
                default_bcol = self._normalize_hex_color(border_spec.get("color")) or default_bcol
                if "all" in border_spec:
                    all_side = self._make_side(border_spec["all"], default_bcol)
                    left_s = right_s = top_s = bottom_s = all_side
                if "left" in border_spec:
                    left_s = self._make_side(border_spec["left"], default_bcol)
                if "right" in border_spec:
                    right_s = self._make_side(border_spec["right"], default_bcol)
                if "top" in border_spec:
                    top_s = self._make_side(border_spec["top"], default_bcol)
                if "bottom" in border_spec:
                    bottom_s = self._make_side(border_spec["bottom"], default_bcol)
            elif border_spec is not None:
                all_side = self._make_side(border_spec, default_bcol)
                left_s = right_s = top_s = bottom_s = all_side

            if "border_left" in formatting:
                left_s = self._make_side(formatting["border_left"], default_bcol)
            if "border_right" in formatting:
                right_s = self._make_side(formatting["border_right"], default_bcol)
            if "border_top" in formatting:
                top_s = self._make_side(formatting["border_top"], default_bcol)
            if "border_bottom" in formatting:
                bottom_s = self._make_side(formatting["border_bottom"], default_bcol)

            cell.border = Border(left=left_s, right=right_s, top=top_s, bottom=bottom_s)

        # 5. Number format
        raw_nf = formatting.get("number_format") or formatting.get("num_format") or formatting.get("num_fmt") or formatting.get("format_code")
        if raw_nf:
            cell.number_format = str(raw_nf)
