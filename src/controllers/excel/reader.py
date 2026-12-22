"""Cell/range/table readers, workbook inspection, and formula auditing."""

import asyncio
import re
from pathlib import Path
from typing import (
    Any,
    Dict,
    List,
    Optional,
    Tuple,
)

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.utils.cell import coordinate_from_string

from controllers.excel.comments_ooxml import (
    collect_sheet_comments,
    extract_workbook_comments_from_zip,
)
from controllers.excel.extensions_ooxml import get_sheet_x14_dvs
from controllers.excel.scenarios_ooxml import (
    collect_sheet_scenarios,
    extract_workbook_scenarios_from_zip,
    load_workbook_scenario_safe,
)
from utils.config import assert_safe_zip_size
from utils.logger import setup_logger
from utils.sheet_layout import FRAGILE_COLUMN_OFFSET_RE, analyze_worksheet_layout
from utils.validators import (
    has_invalid_excel_formula_quotes,
    resolve_file_path,
    sanitize_for_json,
    validate_cell_ref,
    validate_range_ref,
)

logger = setup_logger(__name__)


class ExcelReaderMixin:
    """Cell/range/table readers, workbook inspection, and formula auditing."""

    def _get_cached_evaluated_sheet_map(
        self, entry: Dict[str, Any], sheet_title: str
    ) -> Optional[Dict[Tuple[int, int], Any]]:
        """Return mtime-cached sparse (row, col) -> evaluated_value dict for clean saved workbooks."""
        if entry.get("dirty"):
            return None
        working_path: Path = entry["working_path"]
        if not working_path.exists() or working_path.suffix.lower() not in (".xlsx", ".xlsm"):
            return None
        try:
            st = working_path.stat()
        except OSError:
            return None
        cache_key = (str(working_path), st.st_mtime_ns, st.st_size)
        cache = entry.get("_eval_cache")
        if not isinstance(cache, dict) or cache.get("key") != cache_key:
            assert_safe_zip_size(working_path)
            wb_eval, _ = load_workbook_scenario_safe(
                working_path, data_only=True, read_only=True, loader=load_workbook
            )
            try:
                sheets_map: Dict[str, Dict[Tuple[int, int], Any]] = {}
                for ws_e in wb_eval.worksheets:
                    s_dict: Dict[Tuple[int, int], Any] = {}
                    for r_i, row_vals in enumerate(ws_e.iter_rows(values_only=True), start=1):
                        for c_i, val in enumerate(row_vals, start=1):
                            if val is not None:
                                s_dict[(r_i, c_i)] = val
                    sheets_map[ws_e.title] = s_dict
            finally:
                wb_eval.close()
            cache = {"key": cache_key, "sheets": sheets_map}
            entry["_eval_cache"] = cache
        return cache["sheets"].get(sheet_title)

    _CROSS_SHEET_REF_STRIP_RE = re.compile(
        r"(?:'(?:''|[^'])+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Za-z]{1,3}\$?[1-9]\d*(?::\$?[A-Za-z]{1,3}\$?[1-9]\d*)?"
    )
    _INVALID_1ARG_NPV_RE = re.compile(r"(?<![A-Za-z0-9_])NPV\s*\(\s*[^,()]+\s*\)", re.IGNORECASE)

    @classmethod
    def _has_same_sheet_self_reference(cls, formula_no_str: str, col_let: str, row_num: int) -> bool:
        """Return True if a formula references its own cell on the same sheet (ignoring cross-sheet ranges)."""
        same_sheet_only = cls._CROSS_SHEET_REF_STRIP_RE.sub(" ", formula_no_str)
        self_pat = rf"(?<![A-Za-z0-9_!'$])\$?{col_let}\$?{row_num}(?![A-Za-z0-9_])"
        return bool(re.search(self_pat, same_sheet_only, re.IGNORECASE))

    @classmethod
    def _has_invalid_1arg_npv(cls, formula_no_str: str) -> bool:
        return bool(cls._INVALID_1ARG_NPV_RE.search(formula_no_str))

    @staticmethod
    def _read_sparse_cell_value(ws: Any, col_str: str, row_str: str) -> Any:
        """Read cell value from ws._cells without mutating ws._cells or crashing on out-of-bounds coords."""
        try:
            col_i = column_index_from_string(col_str.upper())
            row_i = int(row_str)
        except (ValueError, TypeError):
            return None
        if not (1 <= col_i <= 16384 and 1 <= row_i <= 1048576):
            return None
        cells_dict = getattr(ws, "_cells", None)
        if isinstance(cells_dict, dict):
            cobj = cells_dict.get((row_i, col_i))
            return cobj.value if cobj is not None else None
        return ws.cell(row=row_i, column=col_i).value

    async def read_cell(
        self,
        workbook_id: str,
        sheet_name: Optional[str],
        cell: str,
        include_evaluated: bool = True,
    ) -> Dict[str, Any]:
        """Read a single cell's value, formula, cached evaluated value, and number format."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        clean_cell = validate_cell_ref(cell)

        async with self._get_wb_lock(workbook_id):
            ws = self._get_sheet(entry, sheet_name)
            cell_obj = ws[clean_cell]
            raw_val = cell_obj.value
            is_formula = isinstance(raw_val, str) and raw_val.startswith("=")
            num_fmt = cell_obj.number_format
            data_type = cell_obj.data_type
            sheet_title = ws.title

            evaluated_val = raw_val
            if include_evaluated and is_formula:
                col_l, row_i = coordinate_from_string(clean_cell)
                col_i = column_index_from_string(col_l)

                def _fetch_eval():
                    s_map = self._get_cached_evaluated_sheet_map(entry, sheet_title)
                    if s_map is None:
                        return None
                    return s_map.get((row_i, col_i))

                evaluated_val = await asyncio.to_thread(_fetch_eval)

        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": sheet_title,
            "cell": clean_cell,
            "value": raw_val,
            "is_formula": is_formula,
            "formula": raw_val if is_formula else None,
            "evaluated_value": evaluated_val,
            "number_format": num_fmt,
            "data_type": data_type,
        })

    async def read_range(
        self,
        workbook_id: str,
        sheet_name: Optional[str] = None,
        cell_range: Optional[str] = None,
        evaluate_formulas: bool = False,
        max_rows: int = 150,
        max_cols: int = 30,
        include_comments: bool = False,
    ) -> Dict[str, Any]:
        """Read a cell range (or used range) as a JSON-safe 2D matrix."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        ws = self._get_sheet(entry, sheet_name)

        if cell_range:
            clean_ref = validate_range_ref(cell_range)
            if ":" in clean_ref:
                min_col, min_row, max_col, max_row = range_boundaries(clean_ref)
            else:
                col_l, row_i = coordinate_from_string(clean_ref)
                min_col = max_col = column_index_from_string(col_l)
                min_row = max_row = row_i
        else:
            min_col = ws.min_column or 1
            min_row = ws.min_row or 1
            max_col = ws.max_column or 1
            max_row = ws.max_row or 1

        max_rows = max(1, int(max_rows))
        max_cols = max(1, int(max_cols))
        orig_rows = max_row - min_row + 1
        orig_cols = max_col - min_col + 1
        truncated = False
        if orig_rows > max_rows:
            max_row = min_row + max_rows - 1
            truncated = True
        if orig_cols > max_cols:
            max_col = min_col + max_cols - 1
            truncated = True
        req_max_row, req_max_col = max_row, max_col

        def _extract() -> tuple[List[List[Any]], int]:
            uncached_formulas = 0
            if evaluate_formulas:
                s_map = self._get_cached_evaluated_sheet_map(entry, ws.title)
                if s_map is not None:
                    raw_rows = [
                        list(row)
                        for row in ws.iter_rows(
                            min_row=min_row,
                            max_row=max_row,
                            min_col=min_col,
                            max_col=max_col,
                            values_only=True,
                        )
                    ]
                    eval_rows: List[List[Any]] = []
                    for r_off, r_row in enumerate(raw_rows):
                        r_num = min_row + r_off
                        e_row: List[Any] = []
                        for c_off, r_val in enumerate(r_row):
                            c_num = min_col + c_off
                            if isinstance(r_val, str) and r_val.startswith("="):
                                e_val = s_map.get((r_num, c_num))
                                if e_val is None:
                                    uncached_formulas += 1
                                e_row.append(e_val)
                            else:
                                e_row.append(r_val)
                        eval_rows.append(e_row)
                    return eval_rows, uncached_formulas
            raw_rows = [
                list(row)
                for row in ws.iter_rows(
                    min_row=min_row,
                    max_row=max_row,
                    min_col=min_col,
                    max_col=max_col,
                    values_only=True,
                )
            ]
            if evaluate_formulas:
                masked_rows: List[List[Any]] = []
                for r_row in raw_rows:
                    out_r: List[Any] = []
                    for r_val in r_row:
                        if isinstance(r_val, str) and r_val.startswith("="):
                            uncached_formulas += 1
                            out_r.append(None)
                        else:
                            out_r.append(r_val)
                    masked_rows.append(out_r)
                return masked_rows, uncached_formulas
            return raw_rows, 0

        async with self._get_wb_lock(workbook_id):
            rows_data, uncached_formula_count = await asyncio.to_thread(_extract)
        if rows_data:
            rows_data = self._trim_2d_grid(rows_data)
            if rows_data:
                max_row = min_row + len(rows_data) - 1
                max_col = min_col + len(rows_data[0]) - 1
        actual_range = (
            f"{get_column_letter(min_col)}{min_row}:"
            f"{get_column_letter(max_col)}{max_row}"
        )

        payload: Dict[str, Any] = {
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": ws.title,
            "range": actual_range,
            "rows": len(rows_data),
            "columns": len(rows_data[0]) if rows_data else 0,
            "evaluate_formulas": evaluate_formulas,
            "data": rows_data,
        }
        if truncated:
            payload["truncated"] = True
            payload["total_rows"] = orig_rows
            payload["total_columns"] = orig_cols
            next_start = f"{get_column_letter(min_col)}{max_row + 1}"
            payload["pagination_hint"] = (
                f"Range truncated to {actual_range} of {orig_rows}x{orig_cols}. "
                f"Pass cell_range='{next_start}:...' (or higher max_rows/max_cols) to read further slices."
            )
        if uncached_formula_count > 0:
            payload["uncached_formula_count"] = uncached_formula_count
            payload["warning"] = (
                f"{uncached_formula_count} formula cell(s) in this range have no cached value (null). "
                "File-level reads cannot calculate formulas—do NOT retry read_range with other ranges "
                "or estimate values mentally. Save the workbook and read live via excel_live_open + excel_live_batch_read_ranges."
            )
        if include_comments:
            wb_obj = entry["workbook_object"]
            tc_recs = (getattr(wb_obj, "_m365_threaded_comments", None) or {}).get(ws.title)
            persons_map = getattr(wb_obj, "_m365_comment_persons", None)
            all_sh_comments = collect_sheet_comments(ws, tc_recs, persons_map)
            if all_sh_comments:
                in_bounds: Dict[str, Any] = {}
                for c_ref, c_info in all_sh_comments.items():
                    try:
                        c_let, r_num = coordinate_from_string(c_ref)
                        c_idx = column_index_from_string(c_let)
                        if min_row <= r_num <= req_max_row and min_col <= c_idx <= req_max_col:
                            in_bounds[c_ref] = c_info
                    except Exception:
                        continue
                if in_bounds:
                    payload["comments"] = in_bounds
        return sanitize_for_json(payload)

    @staticmethod
    def _ensure_valid_excel_table_headers(wb: Any) -> List[str]:
        """Ensure every Excel Table header cell is non-empty, non-formula, unique, and synced with tableColumns.

        Microsoft Excel refuses to open .xlsx files (Parameter error -50 / repair prompt)
        when an OOXML Table has a blank, formula, or duplicate column header, or when a
        worksheet header cell differs from its corresponding <tableColumn name="..."/>.
        """
        repaired: List[str] = []
        for ws in wb.worksheets:
            for tbl in ws.tables.values():
                if getattr(tbl, "headerRowCount", 1) == 0:
                    continue
                try:
                    min_col, min_row, max_col, _ = range_boundaries(tbl.ref)
                except Exception:
                    continue
                table_cols = list(getattr(tbl, "tableColumns", None) or [])
                seen: set[str] = set()
                for offset, col_idx in enumerate(range(min_col, max_col + 1), start=1):
                    cell = ws.cell(row=min_row, column=col_idx)
                    raw = cell.value
                    if isinstance(raw, str):
                        stripped = raw.strip()
                        if not stripped or stripped.startswith("="):
                            header = f"Column{offset}"
                            cell.value = header
                            repaired.append(f"{ws.title}!{cell.coordinate} -> '{header}'")
                        else:
                            # Keep valid existing strings verbatim (including legacy trailing spaces)
                            # so existing OOXML tableColumn definitions stay in sync.
                            header = raw
                    else:
                        stripped = str(raw).strip() if raw is not None else ""
                        if not stripped or stripped.startswith("="):
                            header = f"Column{offset}"
                            repaired.append(f"{ws.title}!{cell.coordinate} -> '{header}'")
                        else:
                            header = stripped
                        cell.value = header
                    base = header
                    suffix = 2
                    while header.lower() in seen:
                        header = f"{base}_{suffix}"
                        suffix += 1
                    if cell.value != header:
                        cell.value = header
                        repaired.append(f"{ws.title}!{cell.coordinate} -> '{header}'")
                    if offset - 1 < len(table_cols):
                        col_def = table_cols[offset - 1]
                        if getattr(col_def, "name", None) != header:
                            col_def.name = header
                            repaired.append(
                                f"{ws.title}!{tbl.name}[{offset}] tableColumn -> '{header}'"
                            )
                    seen.add(header.lower())
        return repaired

    @staticmethod
    def _trim_2d_grid(rows: List[List[Any]]) -> List[List[Any]]:
        """Trim trailing all-empty (None / '') rows and columns from a 2D cell matrix."""
        def _is_empty(v: Any) -> bool:
            return v is None or v == ""

        end_row = len(rows)
        while end_row > 0 and all(_is_empty(v) for v in rows[end_row - 1]):
            end_row -= 1
        trimmed = rows[:end_row]
        if not trimmed:
            return []

        max_used_col = 0
        for row in trimmed:
            for idx in range(len(row) - 1, -1, -1):
                if not _is_empty(row[idx]):
                    if idx + 1 > max_used_col:
                        max_used_col = idx + 1
                    break
        if max_used_col == 0:
            return []
        return [row[:max_used_col] for row in trimmed]

    async def read_tables(
        self,
        workbook_id: str,
        sheet_name: Optional[str] = None,
        max_rows_per_table: int = 100,
    ) -> Dict[str, Any]:
        """List and read structured Excel Tables in a sheet or entire workbook (capped per table to protect context)."""
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        row_cap = max(1, int(max_rows_per_table))

        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            sheets = [self._get_sheet(entry, sheet_name)] if sheet_name else list(wb.worksheets)

            tables_out: List[Dict[str, Any]] = []
            for ws in sheets:
                for tbl in ws.tables.values():
                    min_col, min_row, max_col, max_row = range_boundaries(tbl.ref)
                    total_body_rows = max(0, max_row - min_row)
                    eff_max_row = min(max_row, min_row + row_cap)
                    rows_data = [
                        list(row)
                        for row in ws.iter_rows(
                            min_row=min_row,
                            max_row=eff_max_row,
                            min_col=min_col,
                            max_col=max_col,
                            values_only=True,
                        )
                    ]
                    headers = rows_data[0] if rows_data else []
                    body = rows_data[1:] if len(rows_data) > 1 else []
                    tbl_info: Dict[str, Any] = {
                        "sheet_name": ws.title,
                        "table_name": tbl.name,
                        "ref": tbl.ref,
                        "headers": headers,
                        "row_count": total_body_rows,
                        "rows": body,
                    }
                    if total_body_rows > row_cap:
                        tbl_info["truncated"] = True
                        tbl_info["returned_rows"] = len(body)
                    tables_out.append(tbl_info)

        return sanitize_for_json({
            "status": "success",
            "workbook_id": workbook_id,
            "table_count": len(tables_out),
            "tables": tables_out,
        })

    @staticmethod
    def _describe_color(color_obj: Any) -> Optional[str]:
        """Return clean '#RRGGBB' hex or 'theme:<idx>(tint=<val>)' descriptor for an openpyxl Color."""
        if color_obj is None:
            return None
        ctype = getattr(color_obj, "type", None)
        if ctype == "rgb":
            rgb = str(getattr(color_obj, "rgb", "") or "")
            if len(rgb) == 8 and rgb != "00000000":
                return f"#{rgb[2:].upper()}"
            if len(rgb) == 6:
                return f"#{rgb.upper()}"
        elif ctype == "theme":
            tint = getattr(color_obj, "tint", 0.0) or 0.0
            return f"theme:{color_obj.theme}(tint={tint:+.2f})" if abs(tint) > 1e-4 else f"theme:{color_obj.theme}"
        elif ctype == "indexed":
            idx = getattr(color_obj, "indexed", None)
            if idx is not None and idx not in (64, 65):
                return f"indexed:{idx}"
        return None

    @classmethod
    def _extract_sheet_style_profile(cls, ws: Any, max_samples: int = 30) -> Dict[str, Any]:
        """Extract compact native visual styling fingerprint for a worksheet (no screenshots needed)."""
        view = ws.views.sheetView[0] if getattr(ws, "views", None) and ws.views.sheetView else None
        outline_pr = getattr(getattr(ws, "sheet_properties", None), "outlinePr", None)
        tab_c = cls._describe_color(getattr(getattr(ws, "sheet_properties", None), "tabColor", None))

        col_widths: Dict[str, float] = {}
        for col_k, dim in list(ws.column_dimensions.items())[:60]:
            if dim.width is not None:
                col_widths[str(col_k)] = round(float(dim.width), 2)

        row_heights: Dict[str, float] = {}
        for row_k, dim in list(ws.row_dimensions.items())[:40]:
            if dim.height is not None:
                row_heights[str(row_k)] = round(float(dim.height), 2)

        # Sample representative non-empty cells (top rows 1..15 + distinct styled cells below)
        sampled_cells: List[Dict[str, Any]] = []
        seen_sigs: set[str] = set()
        max_scan_r = min(ws.max_row or 1, 120)
        max_scan_c = min(ws.max_column or 1, 55)
        cells_dict = getattr(ws, "_cells", None)
        for r in range(1, max_scan_r + 1):
            if len(sampled_cells) >= max_samples:
                break
            for c in range(1, max_scan_c + 1):
                if len(sampled_cells) >= max_samples:
                    break
                cell = cells_dict.get((r, c)) if isinstance(cells_dict, dict) else ws.cell(row=r, column=c)
                if cell is None:
                    continue
                if cell.value is None and not (cell.fill and cell.fill.fill_type):
                    continue
                f = cell.font
                font_d: Dict[str, Any] = {}
                if f:
                    if f.name:
                        font_d["name"] = f.name
                    if f.size is not None:
                        font_d["size"] = f.size
                    if f.bold:
                        font_d["bold"] = True
                    if f.italic:
                        font_d["italic"] = True
                    fc = cls._describe_color(f.color)
                    if fc:
                        font_d["color"] = fc

                fill_d = None
                if cell.fill and cell.fill.fill_type and cell.fill.fill_type != "none":
                    bg = cls._describe_color(cell.fill.start_color)
                    fill_d = bg or cell.fill.fill_type

                border_d: Dict[str, str] = {}
                if cell.border:
                    for side_name in ("top", "bottom", "left", "right"):
                        side_obj = getattr(cell.border, side_name, None)
                        if side_obj and side_obj.style:
                            sc = cls._describe_color(side_obj.color)
                            border_d[side_name] = f"{side_obj.style}({sc})" if sc else str(side_obj.style)

                align_d: Dict[str, Any] = {}
                if cell.alignment:
                    if cell.alignment.horizontal:
                        align_d["horizontal"] = cell.alignment.horizontal
                    if cell.alignment.vertical:
                        align_d["vertical"] = cell.alignment.vertical
                    if cell.alignment.wrap_text:
                        align_d["wrap_text"] = True
                    if cell.alignment.indent:
                        align_d["indent"] = cell.alignment.indent

                nf = cell.number_format if (cell.number_format and cell.number_format != "General") else None
                sig = f"{r <= 10}|{font_d}|{fill_d}|{border_d}|{align_d}|{nf}"
                if sig in seen_sigs:
                    continue
                seen_sigs.add(sig)
                entry: Dict[str, Any] = {"cell": f"{get_column_letter(c)}{r}"}
                if isinstance(cell.value, str) and cell.value.strip():
                    entry["label"] = cell.value.strip()[:40]
                if font_d:
                    entry["font"] = font_d
                if fill_d:
                    entry["fill"] = fill_d
                if border_d:
                    entry["border"] = border_d
                if align_d:
                    entry["alignment"] = align_d
                if nf:
                    entry["number_format"] = nf
                sampled_cells.append(entry)

        profile: Dict[str, Any] = {
            "show_gridlines": bool(view.showGridLines) if (view is not None and view.showGridLines is not None) else True,
            "sampled_cells": sampled_cells,
        }
        if tab_c:
            profile["tab_color"] = tab_c
        if view is not None and view.zoomScale is not None:
            profile["zoom_scale"] = int(view.zoomScale)
        if outline_pr is not None:
            if outline_pr.summaryBelow is not None:
                profile["outline_summary_below"] = bool(outline_pr.summaryBelow)
            if outline_pr.summaryRight is not None:
                profile["outline_summary_right"] = bool(outline_pr.summaryRight)
        if col_widths:
            profile["column_widths"] = col_widths
        if row_heights:
            profile["row_heights"] = row_heights
        return profile

    async def inspect_workbook(
        self,
        workbook_id: Optional[str] = None,
        file_path: Optional[str] = None,
        sheet_names: Optional[List[str]] = None,
        max_rows_per_sheet: int = 50,
        max_cols_per_sheet: int = 20,
        include_formulas: bool = True,
        include_evaluated: bool = True,
        include_styles: bool = False,
        include_comments: bool = False,
        include_scenarios: bool = False,
        sections: Optional[List[str]] = None,
    ) -> Dict[str, Any]:
        """Inspect all (or selected) worksheets (structure, headers, sparse formulas, cached values, tables, comments, scenarios, or selective sections) in ONE read-only call."""
        if not workbook_id and not file_path:
            raise ValueError("Provide either workbook_id or file_path to inspect_workbook")

        _SECTION_ALIASES = {
            "sheet_meta": "sheet_meta",
            "meta": "sheet_meta",
            "metadata": "sheet_meta",
            "styles": "styles",
            "style": "styles",
            "style_profile": "styles",
            "images": "images",
            "image": "images",
            "merges": "merges",
            "merge": "merges",
            "merged_ranges": "merges",
            "tables": "tables",
            "detected_tables": "tables",
            "values": "values",
            "formulas": "formulas",
            "comments": "comments",
            "comment": "comments",
            "notes": "comments",
            "note": "comments",
            "scenarios": "scenarios",
            "scenario": "scenarios",
            "scenario_manager": "scenarios",
        }
        active_sections: Optional[set[str]] = None
        if sections is not None:
            raw_secs = [sections] if isinstance(sections, str) else list(sections)
            parsed_secs: set[str] = set()
            unknown_secs: List[str] = []
            for s_tok in raw_secs:
                key = str(s_tok).strip().lower().replace("-", "_")
                if not key:
                    continue
                if key in _SECTION_ALIASES:
                    parsed_secs.add(_SECTION_ALIASES[key])
                else:
                    unknown_secs.append(str(s_tok))
            if unknown_secs or not parsed_secs:
                raise ValueError(
                    f"Invalid sections {unknown_secs or raw_secs}. "
                    "Allowed sections: sheet_meta, styles, images, merges, tables, values, formulas, comments, scenarios."
                )
            active_sections = parsed_secs

        want_meta = active_sections is None or ("sheet_meta" in active_sections)
        want_tables = active_sections is None or ("tables" in active_sections)
        want_images = active_sections is None or ("images" in active_sections)
        want_merges = active_sections is None or ("merges" in active_sections)
        want_styles = include_styles or (active_sections is not None and "styles" in active_sections)
        want_comments = include_comments or (active_sections is not None and "comments" in active_sections)
        want_scenarios = include_scenarios or (active_sections is not None and "scenarios" in active_sections)
        want_values = active_sections is None or ("values" in active_sections)
        want_formulas = (
            include_formulas if active_sections is None else ("formulas" in active_sections)
        )

        owned_wb = None
        is_dirty = False
        if workbook_id:
            entry = self._get_entry(workbook_id)
            workbook_id = entry["metadata"]["workbook_id"]
            wb = entry["workbook_object"]
            disk_path: Optional[Path] = entry["working_path"]
            is_dirty = bool(entry.get("dirty"))
        else:
            disk_path = resolve_file_path(file_path or "", must_exist=True, extensions=[".xlsx", ".xlsm"])
            assert_safe_zip_size(disk_path)
            wb, _ = await asyncio.to_thread(load_workbook_scenario_safe, disk_path, keep_vba=False)
            owned_wb = wb

        def _scan() -> Dict[str, Any]:
            wb_eval = None
            disk_clean_comments: Optional[Dict[str, Dict[str, Dict[str, Any]]]] = None
            disk_scenarios: Optional[Dict[str, Dict[str, Any]]] = None
            if owned_wb is not None and disk_path is not None and disk_path.exists():
                _, _, disk_clean_comments = extract_workbook_comments_from_zip(disk_path)
                disk_scenarios, _ = extract_workbook_scenarios_from_zip(disk_path)
            if (
                want_values
                and include_evaluated
                and not is_dirty
                and disk_path
                and disk_path.exists()
                and disk_path.suffix.lower() in (".xlsx", ".xlsm")
            ):
                try:
                    wb_eval, _ = load_workbook_scenario_safe(
                        disk_path, data_only=True, read_only=True
                    )
                except Exception:
                    wb_eval = None
            try:
                target_sheets = list(wb.worksheets)
                missing_sheets: List[str] = []
                if sheet_names:
                    requested = [str(s) for s in sheet_names if str(s).strip()]
                    if requested:
                        exact_map = {ws.title: ws for ws in wb.worksheets}
                        trimmed_map = {ws.title.strip(): ws for ws in wb.worksheets}
                        lower_map = {ws.title.strip().lower(): ws for ws in wb.worksheets}
                        matched = []
                        seen_titles: set[str] = set()
                        for req in requested:
                            ws_hit = (
                                exact_map.get(req)
                                or trimmed_map.get(req.strip())
                                or lower_map.get(req.strip().lower())
                            )
                            if ws_hit is None:
                                missing_sheets.append(req)
                            elif ws_hit.title not in seen_titles:
                                matched.append(ws_hit)
                                seen_titles.add(ws_hit.title)
                        if not matched:
                            raise ValueError(
                                f"None of the requested sheet_names {requested} matched. "
                                f"Available sheets: {list(wb.sheetnames)}"
                            )
                        target_sheets = matched

                # Auto-scale preview rows on large (>6 tab) unfiltered workbooks to prevent 65K context overflow
                auto_scaled_preview = (
                    (want_values or want_formulas)
                    and not sheet_names
                    and len(target_sheets) > 6
                    and max_rows_per_sheet == 50
                )
                eff_max_rows_per_sheet = 15 if auto_scaled_preview else max_rows_per_sheet

                sheets_out: List[Dict[str, Any]] = []
                for ws in target_sheets:
                    actual_rows = 0
                    actual_cols = 0
                    truncated_rows = False
                    truncated_cols = False
                    sparse_formulas: Dict[str, str] = {}
                    unified_values: List[List[Any]] = []

                    if want_values or want_formulas:
                        max_r = min(ws.max_row or 0, eff_max_rows_per_sheet)
                        max_c = min(ws.max_column or 0, max_cols_per_sheet)
                        truncated_rows = (ws.max_row or 0) > eff_max_rows_per_sheet
                        truncated_cols = (ws.max_column or 0) > max_cols_per_sheet

                        raw_grid: List[List[Any]] = []
                        if max_r > 0 and max_c > 0:
                            raw_grid = [
                                list(row)
                                for row in ws.iter_rows(
                                    min_row=1, max_row=max_r, min_col=1, max_col=max_c, values_only=True
                                )
                            ]

                        evaluated_grid: Optional[List[List[Any]]] = None
                        if want_values and wb_eval is not None and ws.title in wb_eval.sheetnames and max_r > 0 and max_c > 0:
                            ws_e = wb_eval[ws.title]
                            evaluated_grid = [
                                list(row)
                                for row in ws_e.iter_rows(
                                    min_row=1, max_row=max_r, min_col=1, max_col=max_c, values_only=True
                                )
                            ]

                        # Build ONE unified values grid + sparse A1->formula map (eliminates duplicating 2D matrices)
                        for r_idx, raw_row in enumerate(raw_grid, start=1):
                            eval_row = (
                                evaluated_grid[r_idx - 1]
                                if evaluated_grid is not None and r_idx - 1 < len(evaluated_grid)
                                else None
                            )
                            out_row: List[Any] = []
                            for c_idx, raw_val in enumerate(raw_row, start=1):
                                is_formula = isinstance(raw_val, str) and raw_val.startswith("=")
                                if is_formula:
                                    if want_formulas:
                                        sparse_formulas[f"{get_column_letter(c_idx)}{r_idx}"] = raw_val
                                    if want_values:
                                        eval_val = (
                                            eval_row[c_idx - 1]
                                            if eval_row is not None and c_idx - 1 < len(eval_row)
                                            else None
                                        )
                                        out_row.append(eval_val if include_evaluated else None)
                                elif want_values:
                                    out_row.append(raw_val)
                            if want_values:
                                unified_values.append(out_row)

                        if want_values:
                            unified_values = self._trim_2d_grid(unified_values)
                            actual_rows = len(unified_values)
                            actual_cols = len(unified_values[0]) if unified_values else 0

                    sheet_info: Dict[str, Any] = {"sheet_name": ws.title}
                    if want_meta:
                        sheet_info["total_rows"] = ws.max_row or 0
                        sheet_info["total_columns"] = ws.max_column or 0
                        sheet_info["used_range"] = (
                            f"A1:{get_column_letter(max(actual_cols or ws.max_column or 1, 1))}"
                            f"{max(actual_rows or ws.max_row or 1, 1)}"
                        )
                        if ws.freeze_panes:
                            sheet_info["freeze_panes"] = ws.freeze_panes
                        dv_count = len(ws.data_validations.dataValidation) + len(
                            get_sheet_x14_dvs(wb, ws.title)
                        )
                        if dv_count:
                            sheet_info["data_validation_count"] = dv_count
                    if want_tables:
                        sheet_layout = analyze_worksheet_layout(ws)
                        detected_tables = [b.to_summary_dict() for b in sheet_layout.data_blocks()]
                        if detected_tables:
                            sheet_info["detected_tables"] = detected_tables
                    if want_meta or want_tables:
                        tables_list = [{"name": t.name, "ref": t.ref} for t in ws.tables.values()]
                        if tables_list:
                            sheet_info["tables"] = tables_list
                    if want_images:
                        ws_images = list(getattr(ws, "_images", []) or [])
                        if ws_images:
                            img_meta = []
                            for idx, im in enumerate(ws_images):
                                anc = getattr(im, "anchor", None)
                                frm = getattr(anc, "_from", None)
                                to = getattr(anc, "to", None)
                                item_m: Dict[str, Any] = {
                                    "index": idx,
                                    "format": getattr(im, "format", None),
                                    "width": getattr(im, "width", None),
                                    "height": getattr(im, "height", None),
                                }
                                if frm is not None and hasattr(frm, "col") and hasattr(frm, "row"):
                                    item_m["from_cell"] = f"{get_column_letter(int(frm.col) + 1)}{int(frm.row) + 1}"
                                if to is not None and hasattr(to, "col") and hasattr(to, "row"):
                                    item_m["to_cell"] = f"{get_column_letter(int(to.col) + 1)}{int(to.row) + 1}"
                                img_meta.append(item_m)
                            sheet_info["images"] = img_meta
                    if want_merges:
                        merged_list = [str(r) for r in ws.merged_cells.ranges]
                        if merged_list:
                            sheet_info["merged_ranges_count"] = len(merged_list)
                            sheet_info["merged_ranges_sample"] = merged_list[:20]
                    if want_styles:
                        sheet_info["style_profile"] = self._extract_sheet_style_profile(ws)
                    if disk_clean_comments is not None:
                        sh_comments = disk_clean_comments.get(ws.title) or {}
                    else:
                        sh_comments = collect_sheet_comments(
                            ws,
                            (getattr(wb, "_m365_threaded_comments", None) or {}).get(ws.title),
                            getattr(wb, "_m365_comment_persons", None),
                        )
                    if sh_comments:
                        if want_meta or want_comments:
                            sheet_info["comment_count"] = len(sh_comments)
                        if want_comments:
                            sheet_info["comments"] = sh_comments
                    raw_sc_map = (
                        disk_scenarios
                        if disk_scenarios is not None
                        else getattr(wb, "_m365_scenarios", None)
                    )
                    sh_scenarios = collect_sheet_scenarios(
                        (raw_sc_map or {}).get(ws.title)
                    )
                    if sh_scenarios:
                        if want_meta or want_scenarios:
                            sheet_info["scenario_count"] = sh_scenarios["scenario_count"]
                        if want_scenarios:
                            sheet_info["scenarios"] = sh_scenarios
                    if (want_values or want_formulas) and (truncated_rows or truncated_cols):
                        sheet_info["truncated"] = True
                    if want_values:
                        sheet_info["values"] = unified_values
                    if want_formulas and sparse_formulas:
                        sheet_info["formulas"] = sparse_formulas
                    sheets_out.append(sheet_info)

                out: Dict[str, Any] = {
                    "status": "success",
                    "sheet_count": len(wb.worksheets),
                    "sheet_names": list(wb.sheetnames),
                    "sheets": sheets_out,
                }
                if active_sections is not None:
                    out["sections"] = sorted(active_sections)
                if sheet_names:
                    out["inspected_sheet_count"] = len(sheets_out)
                if missing_sheets:
                    out["missing_sheets"] = missing_sheets
                if auto_scaled_preview:
                    out["preview_note"] = (
                        f"Large workbook ({len(target_sheets)} sheets): auto-capped preview to top {eff_max_rows_per_sheet} rows/sheet "
                        "to protect context window. Pass sheet_names=[...] for deeper inspection of specific tabs."
                    )
                if workbook_id:
                    out["workbook_id"] = workbook_id
                if disk_path:
                    out["file_path"] = str(disk_path)
                ext_links = len(getattr(wb, "_external_links", []) or [])
                if ext_links:
                    out["external_links_count"] = ext_links
                return out
            finally:
                if wb_eval is not None:
                    wb_eval.close()

        try:
            if workbook_id:
                async with self._get_wb_lock(workbook_id):
                    return sanitize_for_json(await asyncio.to_thread(_scan))
            return sanitize_for_json(await asyncio.to_thread(_scan))
        finally:
            if owned_wb is not None:
                owned_wb.close()

    _R1C1_TOKEN_RE = re.compile(
        r'"(?:""|[^"])*"|'
        r"(?<![A-Za-z0-9_.])"
        r"(?P<sheet>(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?"
        r"(?P<col_abs>\$?)(?P<col>[A-Z]{1,3})(?P<row_abs>\$?)(?P<row>[1-9]\d*)(?![A-Za-z0-9_.\(\[])"
    )

    @classmethod
    def _formula_to_r1c1_signature(cls, formula: str, row: int, col: int) -> str:
        """Convert an A1 Excel formula at (row, col) into a normalized R1C1 relative signature."""
        def _repl(match: re.Match) -> str:
            txt = match.group(0)
            if txt.startswith('"'):
                return txt  # preserve string literals untouched
            col_letters = match.group("col")
            try:
                c_num = column_index_from_string(col_letters)
            except Exception:
                return txt
            r_num = int(match.group("row"))
            # Guard against huge invalid column letters (Excel max XFD = 16384)
            if c_num > 16384 or r_num > 1048576:
                return txt
            sheet_raw = match.group("sheet") or ""
            if sheet_raw:
                s_name = sheet_raw[:-1]
                if s_name.startswith("'") and s_name.endswith("'") and len(s_name) >= 2:
                    s_name = s_name[1:-1].replace("''", "'")
                sheet_norm = f"{s_name.upper()}!"
            else:
                sheet_norm = ""
            r_part = f"R{r_num}" if match.group("row_abs") == "$" else (
                "R" if r_num == row else f"R[{r_num - row}]"
            )
            c_part = f"C{c_num}" if match.group("col_abs") == "$" else (
                "C" if c_num == col else f"C[{c_num - col}]"
            )
            return f"{sheet_norm}{r_part}{c_part}"

        # Normalize whitespace outside quoted strings and uppercase non-string tokens
        parts = re.split(r'("(?:""|[^"])*")', formula.strip())
        rebuilt: List[str] = []
        for idx, part in enumerate(parts):
            if idx % 2 == 1:
                rebuilt.append(part)
            else:
                compact = re.sub(r"\s+", "", part).upper()
                rebuilt.append(cls._R1C1_TOKEN_RE.sub(_repl, compact))
        sig = "".join(rebuilt)
        # Canonicalize pure top-level commutative additions (e.g. =RC[-1]+R[-1]C == =R[-1]C+RC[-1])
        # so cumulative rows written in either operand order don't trigger false-positive R1C1 flags.
        if sig.startswith("=") and "+" in sig and not any(ch in sig[1:] for ch in '-*/()^,"&<>='):
            terms = sig[1:].split("+")
            if all(terms):
                sig = "=" + "+".join(sorted(terms))
        return sig

    async def audit_workbook_formulas(
        self,
        workbook_id: Optional[str] = None,
        file_path: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Audit every sheet in a workbook (read-only) for Excel errors, broken links, and suspicious literals."""
        if not workbook_id and not file_path:
            raise ValueError("Provide either workbook_id or file_path to audit_workbook_formulas")

        excel_error_tokens = {"#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"}
        owned_wb = None
        is_dirty = False
        if workbook_id:
            entry = self._get_entry(workbook_id)
            workbook_id = entry["metadata"]["workbook_id"]
            wb = entry["workbook_object"]
            disk_path: Optional[Path] = entry["working_path"]
            is_dirty = bool(entry.get("dirty"))
        else:
            disk_path = resolve_file_path(file_path or "", must_exist=True, extensions=[".xlsx", ".xlsm"])
            assert_safe_zip_size(disk_path)
            wb, _ = await asyncio.to_thread(
                load_workbook_scenario_safe, disk_path, data_only=False
            )
            owned_wb = wb

        def _audit() -> Dict[str, Any]:
            wb_eval = None
            if not is_dirty and disk_path and disk_path.exists() and disk_path.suffix.lower() in (".xlsx", ".xlsm"):
                try:
                    wb_eval, _ = load_workbook_scenario_safe(
                        disk_path, data_only=True, read_only=True
                    )
                except Exception:
                    wb_eval = None
            try:
                error_cells: List[Dict[str, Any]] = []
                sheet_ref_warnings: List[str] = []
                suspicious_literals: List[Dict[str, Any]] = []
                total_formulas = 0

                calc_row_keywords = (
                    "total",
                    "subtotal",
                    "sub-total",
                    "sous-total",
                    "margin",
                    "marge",
                    "margen",
                    "%",
                    "ebitda",
                    "ebit",
                    "net income",
                    "résultat net",
                    "resultat net",
                    "utilidad neta",
                    "gross profit",
                    "marge brute",
                    "utilidad bruta",
                    "operating income",
                    "check",
                    "cagr",
                    "growth",
                    "croissance",
                    "crecimiento",
                    "sum",
                    "fcf",
                    "free cash flow",
                    "npv",
                    "van",
                    "irr",
                    "tir",
                    "mirr",
                    "wacc",
                    "eps",
                    "ratio",
                    "multiple",
                )

                row_inconsistencies: List[Dict[str, Any]] = []
                fragile_column_warnings: List[str] = []
                total_col_keywords = ("total", "sum", "avg", "average", "cagr", "ytd", "full year", "check")

                for ws in wb.worksheets:
                    max_r = ws.max_row or 0
                    max_c = ws.max_column or 0
                    sheet_layout = analyze_worksheet_layout(ws)
                    block_index_map = {id(b): idx for idx, b in enumerate(sheet_layout.blocks)}
                    col_formula_counts: Dict[Tuple[int, int], int] = {}
                    row_formula_counts: Dict[Tuple[int, int], int] = {}
                    row_formula_entries: Dict[Tuple[int, int], List[Tuple[int, str, str, Any, str]]] = {}
                    numeric_literals: List[Tuple[int, int, int, Any, Any]] = []

                    # Sparse cell iteration via ws._cells prevents hanging/OOM on ghost 1,048,576-row sheets
                    cells_dict = getattr(ws, "_cells", None)
                    if isinstance(cells_dict, dict):
                        iter_coords = sorted(
                            (rc for rc, cobj in list(cells_dict.items()) if cobj is not None and cobj.value is not None)
                        )
                    else:
                        iter_coords = [
                            (r, c)
                            for r in range(1, max_r + 1)
                            for c in range(1, max_c + 1)
                            if ws.cell(row=r, column=c).value is not None
                        ]

                    # Sparse evaluated-value lookup (avoids OOM when a stray cell sits at e.g. A500000)
                    ws_e = wb_eval[ws.title] if (wb_eval is not None and ws.title in wb_eval.sheetnames) else None
                    eval_map: Dict[Tuple[int, int], Any] = {}
                    if ws_e is not None and iter_coords:
                        needed_coords = set(iter_coords)
                        max_pop_r = max(r for r, _ in iter_coords)
                        max_pop_c = max(c for _, c in iter_coords)
                        for r_i, e_row in enumerate(
                            ws_e.iter_rows(
                                min_row=1,
                                max_row=max_pop_r,
                                min_col=1,
                                max_col=max_pop_c,
                                values_only=True,
                            ),
                            start=1,
                        ):
                            for c_i, e_val in enumerate(e_row, start=1):
                                if (r_i, c_i) in needed_coords and e_val is not None:
                                    eval_map[(r_i, c_i)] = e_val

                    for r, c in iter_coords:
                            val = ws._cells[(r, c)].value if isinstance(cells_dict, dict) else ws.cell(row=r, column=c).value
                            if val is None:
                                continue
                            blk = sheet_layout.block_at(r, c)
                            blk_id = block_index_map.get(id(blk), -1) if blk is not None else -1
                            lbl_c = blk.label_col if blk is not None else 1
                            lbl_obj = cells_dict.get((r, lbl_c)) if isinstance(cells_dict, dict) else ws.cell(row=r, column=lbl_c)
                            row_label = lbl_obj.value if lbl_obj is not None else None
                            coord = f"{get_column_letter(c)}{r}"
                            cached_val = eval_map.get((r, c))

                            is_fml = isinstance(val, str) and val.startswith("=")
                            if is_fml:
                                total_formulas += 1
                                col_formula_counts[(blk_id, c)] = col_formula_counts.get((blk_id, c), 0) + 1
                                row_formula_counts[(blk_id, r)] = row_formula_counts.get((blk_id, r), 0) + 1
                                r1c1_sig = self._formula_to_r1c1_signature(val, r, c)
                                row_formula_entries.setdefault((blk_id, r), []).append((c, coord, val, cached_val, r1c1_sig))
                                sheet_ref_warnings.extend(
                                    self._inspect_formula_sheet_refs(
                                        wb, val, cell_ref=f"{ws.title}!{coord}"
                                    )
                                )
                                # Catch circular self-references & invalid 1-argument NPV() directly as error_cells
                                s_no_str = re.sub(r'"[^"]*"', '""', val.strip())
                                col_let = get_column_letter(c)
                                if self._has_same_sheet_self_reference(s_no_str, col_let, r):
                                    error_cells.append({
                                        "sheet_name": ws.title,
                                        "cell": coord,
                                        "row_label": row_label,
                                        "error": "#CIRCULAR!",
                                        "formula": val,
                                        "cached_value": cached_val,
                                        "reason": f"Self-referencing circular formula ({coord} references itself)",
                                    })
                                if self._has_invalid_1arg_npv(s_no_str):
                                    error_cells.append({
                                        "sheet_name": ws.title,
                                        "cell": coord,
                                        "row_label": row_label,
                                        "error": "#SYNTAX!",
                                        "formula": val,
                                        "cached_value": cached_val,
                                        "reason": "Invalid 1-argument NPV() — NPV requires at least 2 arguments: NPV(rate, values)",
                                    })
                                if has_invalid_excel_formula_quotes(val):
                                    error_cells.append({
                                        "sheet_name": ws.title,
                                        "cell": coord,
                                        "row_label": row_label,
                                        "error": "#SYNTAX!",
                                        "formula": val,
                                        "cached_value": cached_val,
                                        "reason": "Invalid quote syntax in Excel formula (backslash-escaped \\\" or standalone single-quoted string literal); Excel requires double quotes \"...\"",
                                    })
                                if (blk is None or blk.kind == "DATA_TABLE") and FRAGILE_COLUMN_OFFSET_RE.search(s_no_str):
                                    fragile_column_warnings.append(f"{ws.title}!{coord}")
                            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                                # Layout-agnostic literal filtering: skip TITLE_BLOCK, SECTION_BANNER,
                                # header rows, code/label columns, and MATRIX_TABLE axis headers on ANY row/col!
                                skip_literal = False
                                if blk is not None:
                                    if blk.kind in ("TITLE_BLOCK", "SECTION_BANNER"):
                                        skip_literal = True
                                    elif r in blk.header_rows or r in blk.subheader_rows:
                                        skip_literal = True
                                    elif c <= blk.label_col:
                                        skip_literal = True
                                    elif blk.kind == "MATRIX_TABLE" and (r == blk.matrix_header_row or c == blk.matrix_axis_col):
                                        skip_literal = True
                                elif r <= 1 or c <= 1:
                                    skip_literal = True
                                if not skip_literal:
                                    numeric_literals.append((blk_id, r, c, val, row_label))

                            # Detect Excel error tokens in either formula text or cached value
                            err_hit = None
                            if isinstance(val, str) and val.strip() in excel_error_tokens:
                                err_hit = val.strip()
                            elif isinstance(cached_val, str) and cached_val.strip() in excel_error_tokens:
                                err_hit = cached_val.strip()
                            if err_hit:
                                error_cells.append({
                                    "sheet_name": ws.title,
                                    "cell": coord,
                                    "row_label": row_label,
                                    "error": err_hit,
                                    "formula": val if is_fml else None,
                                    "cached_value": cached_val,
                                })

                            # Flag literal empty quotes ('""') anywhere
                            if isinstance(val, str) and val.strip() == '""':
                                suspicious_literals.append({
                                    "sheet_name": ws.title,
                                    "cell": coord,
                                    "row_label": row_label,
                                    "value": val,
                                    "reason": "Literal quote characters ('\"\"') instead of empty cell or formula",
                                })

                    # High-precision SOX 404 literal check (layout-agnostic across arbitrary tables/rows/cols):
                    yr0_headers = {"0", "0.0", "year 0", "yr 0", "y0", "t0", "t=0", "period 0"}
                    for blk_id, r, c, lit_val, row_label in numeric_literals:
                        blk = sheet_layout.blocks[blk_id] if 0 <= blk_id < len(sheet_layout.blocks) else None
                        # Never flag table/matrix axis header rows (e.g. WACC 0.085..0.165 or years 0..6)
                        if blk is not None and (r in blk.header_rows or r == blk.min_row):
                            continue
                        first_val_col = blk.value_start_col if blk is not None else 2
                        # Standard Period-0 / Year-0 zero (Revenue/Tax=0) or unity discount factor (1.0) is not a SOX override
                        if lit_val in (0, 1) and c == first_val_col:
                            hdr_rows_check = (blk.header_rows if (blk is not None and blk.header_rows) else [1, 2])
                            hdr_texts = {
                                str(ws.cell(row=hr, column=c).value).strip().lower()
                                for hr in hdr_rows_check
                                if hr < r and ws.cell(row=hr, column=c).value is not None
                            }
                            if hdr_texts & yr0_headers:
                                continue
                        row_f = row_formula_counts.get((blk_id, r), 0)
                        col_f = col_formula_counts.get((blk_id, c), 0)
                        label_low = str(row_label or "").strip().lower()
                        is_calc_label = bool(label_low) and any(kw in label_low for kw in calc_row_keywords)
                        if row_f >= 2:
                            coord = f"{get_column_letter(c)}{r}"
                            suspicious_literals.append({
                                "sheet_name": ws.title,
                                "cell": coord,
                                "row_label": row_label,
                                "value": lit_val,
                                "reason": f"Hardcoded number in formula row {r} ({row_f} sibling formulas in row)",
                            })
                        elif col_f >= 3 and is_calc_label:
                            coord = f"{get_column_letter(c)}{r}"
                            suspicious_literals.append({
                                "sheet_name": ws.title,
                                "cell": coord,
                                "row_label": row_label,
                                "value": lit_val,
                                "reason": f"Hardcoded number on calculated row '{row_label}' in formula column {get_column_letter(c)}",
                            })

                    # Deterministic R1C1 financial-logic check — strictly scoped per (TableBlock, row)
                    # so side-by-side tables on the same row never collide and headers come from the block's own header row!
                    for (blk_id, r), entries in row_formula_entries.items():
                        if len(entries) < 3:
                            continue
                        blk = sheet_layout.blocks[blk_id] if 0 <= blk_id < len(sheet_layout.blocks) else None
                        sig_counts: Dict[str, int] = {}
                        sig_example: Dict[str, Tuple[str, str]] = {}
                        for _, coord, fml, _, sig in entries:
                            sig_counts[sig] = sig_counts.get(sig, 0) + 1
                            sig_example.setdefault(sig, (coord, fml))
                        dominant_sig, dominant_cnt = max(sig_counts.items(), key=lambda kv: kv[1])
                        if dominant_cnt < 2 or (dominant_cnt / len(entries)) < 0.6:
                            continue
                        row_label = (
                            ws.cell(row=r, column=blk.label_col).value
                            if blk is not None
                            else ws.cell(row=r, column=1).value
                        )
                        min_c_row = entries[0][0]
                        max_c_row = entries[-1][0]
                        dom_coord, dom_fml = sig_example[dominant_sig]
                        dom_is_agg = dominant_sig.startswith(("=SUM(", "=AVERAGE(", "=NPV(", "=IRR("))
                        blk_hdr_rows = (
                            blk.header_rows
                            if (blk is not None and blk.header_rows)
                            else ([blk.matrix_header_row] if (blk is not None and blk.matrix_header_row) else [1, 2])
                        )

                        for c, coord, fml, cached_val, sig in entries:
                            if sig == dominant_sig:
                                continue
                            # Skip legitimate Period-1 seed formula on the leftmost column of the table
                            if c == min_c_row:
                                continue
                            # Skip legitimate rightmost Total/Summary column (e.g., =SUM(B2:M2))
                            col_hdr = " ".join(
                                str(ws.cell(row=hr, column=c).value or "").strip().lower()
                                for hr in blk_hdr_rows
                                if hr < r
                            )
                            row_lbl_low = str(row_label or "").strip().lower()
                            if c == max_c_row and (
                                any(kw in col_hdr for kw in total_col_keywords)
                                or (not dom_is_agg and sig.startswith(("=SUM(", "=AVERAGE(", "=NPV(", "=IRR(")))
                                or (
                                    any(kw in row_lbl_low for kw in ("nwc", "working capital"))
                                    and (sig.startswith("=-SUM(") or ("C[-1]" in sig and "C-" not in sig))
                                )
                            ):
                                continue
                            expected_fml: Optional[str] = None
                            try:
                                expected_fml = Translator(dom_fml, origin=dom_coord).translate_formula(coord)
                            except Exception:
                                expected_fml = None
                            col_hdr_display = None
                            for hr in reversed(blk_hdr_rows):
                                if hr < r and ws.cell(row=hr, column=c).value is not None:
                                    col_hdr_display = ws.cell(row=hr, column=c).value
                                    break
                            item: Dict[str, Any] = {
                                "sheet_name": ws.title,
                                "cell": coord,
                                "row_label": row_label,
                                "col_header": col_hdr_display,
                                "formula": fml,
                                "r1c1_signature": sig,
                                "dominant_r1c1_pattern": dominant_sig,
                                "sibling_matches": dominant_cnt,
                                "cached_value": cached_val,
                                "reason": (
                                    f"Financial-logic inconsistency on row '{row_label or r}': "
                                    f"R1C1 signature '{sig}' breaks dominant row pattern '{dominant_sig}' "
                                    f"({dominant_cnt}/{len(entries)} sibling cells) — possible wrong-month / wrong-period reference."
                                ),
                            }
                            if expected_fml:
                                item["expected_formula"] = expected_fml
                            row_inconsistencies.append(item)

                ext_count = len(getattr(wb, "_external_links", []) or [])
                audit_out: Dict[str, Any] = {
                    "status": "success",
                    "sheet_count": len(wb.worksheets),
                    "sheet_names": list(wb.sheetnames),
                    "total_formulas": total_formulas,
                    "external_links_count": ext_count,
                    "error_count": len(error_cells),
                    "sheet_ref_warning_count": len(sheet_ref_warnings),
                    "suspicious_literal_count": len(suspicious_literals),
                    "row_inconsistency_count": len(row_inconsistencies),
                    "clean": (
                        len(error_cells) == 0
                        and len(sheet_ref_warnings) == 0
                        and len(row_inconsistencies) == 0
                        and ext_count == 0
                    ),
                }
                if workbook_id:
                    audit_out["workbook_id"] = workbook_id
                if disk_path:
                    audit_out["file_path"] = str(disk_path)
                if error_cells:
                    audit_out["error_cells"] = error_cells[:50]
                    if len(error_cells) > 50:
                        audit_out["error_cells_truncated"] = True
                if sheet_ref_warnings:
                    audit_out["sheet_ref_warnings"] = sheet_ref_warnings[:50]
                    if len(sheet_ref_warnings) > 50:
                        audit_out["sheet_ref_warnings_truncated"] = True
                if suspicious_literals:
                    audit_out["suspicious_literals"] = suspicious_literals[:50]
                if row_inconsistencies:
                    audit_out["row_inconsistencies"] = row_inconsistencies[:50]
                if fragile_column_warnings:
                    audit_out["warnings"] = [
                        f"Position-fragile COLUMN()-offset formula(s) detected ({', '.join(fragile_column_warnings[:6])}): "
                        "bare COLUMN()-offset breaks when a margin column is inserted; reference the numeric period header cell (e.g. C$6) or shift-safe COLUMNS($C$6:C$6) instead."
                    ]
                return audit_out
            finally:
                if wb_eval is not None:
                    wb_eval.close()

        try:
            if workbook_id:
                async with self._get_wb_lock(workbook_id):
                    return sanitize_for_json(await asyncio.to_thread(_audit))
            return sanitize_for_json(await asyncio.to_thread(_audit))
        finally:
            if owned_wb is not None:
                owned_wb.close()
