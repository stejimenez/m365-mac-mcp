"""Excel-first data extractor, embedded mini-workbook builder, and Dual-Layer link metadata."""

from __future__ import annotations

import asyncio
import io
import json
import math
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

from charts.design_system import assert_no_formula_strings
from utils.config import DEFAULT_CONFIG
from utils.logger import setup_logger
from utils.validators import resolve_file_path

logger = setup_logger(__name__)

META_EXT_URI = "{7D4F5B21-8C13-4E9A-9A0B-A36500000001}"
META_NS = "urn:m365-mac-mcp:chart-meta:v1"


_EXCEL_ERROR_TOKENS = frozenset({"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"})


def _to_number_or_none(val: Any) -> Optional[float]:
    if val is None or val == "":
        return None
    if isinstance(val, bool):
        return float(int(val))
    if isinstance(val, (int, float)):
        fval = float(val)
        return fval if math.isfinite(fval) else None
    raw = str(val).strip()
    if raw.upper() in _EXCEL_ERROR_TOKENS:
        raise ValueError(
            f"Source Excel range contains formula error '{raw}'. Fix the Excel formula before building or refreshing charts."
        )
    neg = False
    if raw.startswith("(") and raw.endswith(")"):
        neg = True
        raw = raw[1:-1].strip()
    s = raw.replace(",", "").replace("$", "").replace("%", "")
    try:
        fval = float(s)
        if not math.isfinite(fval):
            return None
        return -abs(fval) if neg else fval
    except ValueError:
        return None


def _parse_grid_to_series(
    rows: List[List[Any]],
    formats: List[List[Optional[str]]],
    orientation: str = "columns",
    has_headers: bool = True,
) -> Tuple[List[str], List[Dict[str, Any]], Optional[str]]:
    """Convert a 2D Excel value grid into (categories, series, dominant_number_format)."""
    if not rows:
        raise ValueError("Source Excel range is empty.")

    # Normalize rectangular shape
    max_cols = max(len(r) for r in rows)
    grid = [list(r) + [None] * (max_cols - len(r)) for r in rows]
    fmt_grid = [list(f) + [None] * (max_cols - len(f)) for f in formats]

    if orientation == "rows":
        grid = [list(col) for col in zip(*grid)]
        fmt_grid = [list(col) for col in zip(*fmt_grid)]

    num_rows = len(grid)
    num_cols = len(grid[0]) if num_rows else 0
    if num_cols < 2:
        # Single-column values: generate sequential categories
        start_r = 1 if (has_headers and num_rows > 1 and _to_number_or_none(grid[0][0]) is None) else 0
        s_name = str(grid[0][0]) if start_r == 1 else "Series 1"
        vals = [_to_number_or_none(grid[r][0]) for r in range(start_r, num_rows)]
        cats = [f"Item {i + 1}" for i in range(len(vals))]
        dom_fmt = next((fmt_grid[r][0] for r in range(start_r, num_rows) if fmt_grid[r][0] and fmt_grid[r][0] != "General"), None)
        return cats, [{"name": s_name, "values": vals, "number_format": dom_fmt}], dom_fmt

    start_r = 1 if (has_headers and num_rows > 1) else 0
    categories = [str(grid[r][0]) if grid[r][0] is not None else f"Item {r - start_r + 1}" for r in range(start_r, num_rows)]
    series: List[Dict[str, Any]] = []
    dominant_fmt: Optional[str] = None
    for c in range(1, num_cols):
        name = str(grid[0][c]) if (start_r == 1 and grid[0][c] is not None) else f"Series {c}"
        vals = [_to_number_or_none(grid[r][c]) for r in range(start_r, num_rows)]
        s_fmt = next((fmt_grid[r][c] for r in range(start_r, num_rows) if fmt_grid[r][c] and fmt_grid[r][c] != "General"), None)
        if dominant_fmt is None and s_fmt:
            dominant_fmt = s_fmt
        series.append({"name": name, "values": vals, "number_format": s_fmt})

    return categories, series, dominant_fmt


def _read_excel_range_sync(
    resolved_path: Path,
    sheet_name: Optional[str],
    cell_range: str,
) -> Tuple[str, List[List[Any]], List[List[Optional[str]]], List[str]]:
    """Read values, number formats, and uncached formula addresses using memory-lean read_only streaming."""
    wb_val = openpyxl.load_workbook(str(resolved_path), data_only=True, read_only=True)
    wb_frm = openpyxl.load_workbook(str(resolved_path), data_only=False, read_only=True)
    try:
        target_sheet = sheet_name or wb_val.sheetnames[0]
        if target_sheet not in wb_val.sheetnames:
            raise ValueError(
                f"Worksheet '{target_sheet}' not found in '{resolved_path.name}'. Available: {wb_val.sheetnames}"
            )
        clean_range = cell_range.strip()
        if "!" in clean_range:
            sh_part, clean_range = clean_range.rsplit("!", 1)
            sh_part = sh_part.strip().strip("'")
            if sh_part in wb_val.sheetnames:
                target_sheet = sh_part

        ws_val = wb_val[target_sheet]
        ws_frm = wb_frm[target_sheet]
        min_col, min_row, max_col, max_row = range_boundaries(clean_range)

        val_iter = list(ws_val.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col))
        frm_iter = list(ws_frm.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col))
        exp_rows = max_row - min_row + 1
        exp_cols = max_col - min_col + 1

        rows: List[List[Any]] = []
        formats: List[List[Optional[str]]] = []
        uncached: List[str] = []
        for r_off in range(exp_rows):
            v_row = val_iter[r_off] if r_off < len(val_iter) else ()
            f_row = frm_iter[r_off] if r_off < len(frm_iter) else ()
            r_vals: List[Any] = []
            r_fmts: List[Optional[str]] = []
            for c_off in range(exp_cols):
                cv = v_row[c_off] if c_off < len(v_row) else None
                cf = f_row[c_off] if c_off < len(f_row) else None
                val = cv.value if cv is not None else None
                raw_f = cf.value if cf is not None else None
                if val is None and isinstance(raw_f, str) and raw_f.startswith("="):
                    uncached.append(f"{get_column_letter(min_col + c_off)}{min_row + r_off}")
                r_vals.append(val)
                r_fmts.append(cv.number_format if cv is not None else None)
            rows.append(r_vals)
            formats.append(r_fmts)
        return target_sheet, rows, formats, uncached
    finally:
        wb_val.close()
        wb_frm.close()


async def extract_excel_range_data(
    workbook_path: str,
    cell_range: str,
    sheet_name: Optional[str] = None,
    orientation: str = "columns",
    has_headers: bool = True,
    auto_recalc: bool = True,
    applescript: Any = None,
) -> Dict[str, Any]:
    """Extract evaluated chart data + number formats from an Excel workbook, recalculating via live Excel if uncached."""
    if not workbook_path or not cell_range:
        raise ValueError("linked_excel mode requires both workbook_path and cell_range (e.g., 'A1:D6').")

    resolved = resolve_file_path(workbook_path, must_exist=True, extensions=[".xlsx", ".xlsm"])
    resolved_sheet, rows, formats, uncached = await asyncio.to_thread(
        _read_excel_range_sync, resolved, sheet_name, cell_range
    )

    recalculated_live = False
    if uncached:
        if not auto_recalc or applescript is None or not DEFAULT_CONFIG.get("enable_applescript", True):
            raise RuntimeError(
                f"Source Excel workbook '{resolved.name}' has {len(uncached)} uncached formula cell(s) "
                f"in {resolved_sheet}!{cell_range} (e.g., {', '.join(uncached[:5])}). "
                "Open and save/recalculate the workbook in Microsoft Excel first so evaluated values exist."
            )
        # Focus-safe live Excel read without modifying user's file on disk
        existing = await applescript.find_open_excel_workbook_by_path(str(resolved))
        opened_here = False
        wb_name = str(existing.get("name") or resolved.name) if existing else resolved.name
        if existing is None:
            open_res = await applescript.open_excel_file(str(resolved), read_only=True, activate=False)
            wb_name = str(open_res.get("workbook_name") or resolved.name)
            opened_here = True
        try:
            clean_ref = cell_range.rsplit("!", 1)[-1].strip()
            live = await applescript.read_live_excel_range(
                range_ref=clean_ref,
                sheet_name=resolved_sheet,
                workbook_name=wb_name,
                include_formulas=False,
                include_display_values=False,
            )
            live_vals = live.get("values")
            if isinstance(live_vals, list) and live_vals:
                if not isinstance(live_vals[0], list):
                    live_vals = [live_vals]
                rows = live_vals
                recalculated_live = True
        finally:
            if opened_here:
                try:
                    await applescript.close_excel_workbook(wb_name, save_changes="no")
                except Exception as exc:
                    logger.debug(f"Best-effort close of temporary read-only Excel workbook failed: {exc}")

        if not recalculated_live:
            raise RuntimeError(
                f"Live Microsoft Excel recalculation returned no evaluated values for '{resolved.name}' "
                f"({resolved_sheet}!{cell_range}). Open and save the workbook in Excel before linking charts."
            )

    categories, series, dominant_fmt = _parse_grid_to_series(
        rows, formats, orientation=orientation, has_headers=has_headers
    )
    stat_mtime = resolved.stat().st_mtime
    return {
        "workbook_path": str(resolved),
        "sheet_name": resolved_sheet,
        "cell_range": cell_range.rsplit("!", 1)[-1].strip(),
        "orientation": orientation,
        "has_headers": has_headers,
        "categories": categories,
        "series": series,
        "number_format": dominant_fmt,
        "recalculated_live": recalculated_live,
        "source_mtime": stat_mtime,
        "last_refreshed_utc": datetime.now(timezone.utc).isoformat(),
    }


def build_embedded_xlsx(
    categories: Sequence[Any],
    series: Sequence[Dict[str, Any]],
    *,
    sheet_name: str = "Sheet1",
    number_format: Optional[str] = None,
    xy_mode: bool = False,
    bubble_mode: bool = False,
    hierarchy_levels: Optional[Sequence[Sequence[str]]] = None,
) -> Tuple[bytes, Dict[str, Any]]:
    """Build an OOXML-compliant embedded mini-workbook (.xlsx bytes) and cell coordinate map."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name

    coord_map: Dict[str, Any] = {"sheet_name": sheet_name, "series": []}

    if xy_mode or bubble_mode:
        col_cursor = 1
        for idx, s in enumerate(series):
            s_name = str(s.get("name") or f"Series {idx + 1}")
            x_vals = list(s.get("x_values") or list(range(1, len(s.get("values") or s.get("y_values") or []) + 1)))
            y_vals = list(s.get("y_values") if s.get("y_values") is not None else (s.get("values") or []))
            sizes = list(s.get("sizes") or []) if bubble_mode else []
            assert_no_formula_strings(x_vals, f"series[{idx}].x_values")
            assert_no_formula_strings(y_vals, f"series[{idx}].y_values")
            n = min(len(x_vals), len(y_vals))
            x_col = get_column_letter(col_cursor)
            y_col = get_column_letter(col_cursor + 1)
            ws.cell(1, col_cursor, f"{s_name} X")
            ws.cell(1, col_cursor + 1, s_name)
            if bubble_mode:
                sz_col = get_column_letter(col_cursor + 2)
                ws.cell(1, col_cursor + 2, f"{s_name} Size")
            for r_i in range(n):
                ws.cell(r_i + 2, col_cursor, float(x_vals[r_i]) if x_vals[r_i] is not None else None)
                cy = ws.cell(r_i + 2, col_cursor + 1, float(y_vals[r_i]) if y_vals[r_i] is not None else None)
                fmt = s.get("number_format") or number_format
                if fmt:
                    cy.number_format = str(fmt)
                if bubble_mode:
                    sv = sizes[r_i] if r_i < len(sizes) else 1.0
                    ws.cell(r_i + 2, col_cursor + 2, float(sv) if sv is not None else 1.0)
            entry = {
                "name_ref": f"{sheet_name}!${y_col}$1",
                "x_ref": f"{sheet_name}!${x_col}$2:${x_col}${n + 1}",
                "y_ref": f"{sheet_name}!${y_col}$2:${y_col}${n + 1}",
            }
            if bubble_mode:
                entry["size_ref"] = f"{sheet_name}!${sz_col}$2:${sz_col}${n + 1}"
            coord_map["series"].append(entry)
            col_cursor += 3 if bubble_mode else 2
    else:
        cat_cols = len(hierarchy_levels) if hierarchy_levels else 1
        n_cats = len(categories) if categories else (len(series[0].get("values") or []) if series else 0)
        if hierarchy_levels:
            for lvl_idx, lvl_vals in enumerate(hierarchy_levels):
                ws.cell(1, lvl_idx + 1, f"Level {lvl_idx + 1}")
                for r_i in range(n_cats):
                    ws.cell(r_i + 2, lvl_idx + 1, str(lvl_vals[r_i]) if r_i < len(lvl_vals) else "")
            last_cat_col = get_column_letter(cat_cols)
            coord_map["cat_ref"] = f"{sheet_name}!$A$2:${last_cat_col}${n_cats + 1}"
        else:
            ws.cell(1, 1, "Category")
            for r_i in range(n_cats):
                cat_lbl = str(categories[r_i]) if r_i < len(categories) else f"Item {r_i + 1}"
                ws.cell(r_i + 2, 1, cat_lbl)
            coord_map["cat_ref"] = f"{sheet_name}!$A$2:$A${n_cats + 1}"

        for s_idx, s in enumerate(series):
            col_idx = cat_cols + 1 + s_idx
            col_ltr = get_column_letter(col_idx)
            s_name = str(s.get("name") or f"Series {s_idx + 1}")
            vals = list(s.get("values") or [])
            assert_no_formula_strings(vals, f"series[{s_idx}].values")
            ws.cell(1, col_idx, s_name)
            fmt = s.get("number_format") or number_format
            for r_i in range(n_cats):
                v = vals[r_i] if r_i < len(vals) else None
                cell = ws.cell(r_i + 2, col_idx, float(v) if v is not None else None)
                if fmt:
                    cell.number_format = str(fmt)
            coord_map["series"].append(
                {
                    "name_ref": f"{sheet_name}!${col_ltr}$1",
                    "val_ref": f"{sheet_name}!${col_ltr}$2:${col_ltr}${n_cats + 1}",
                }
            )

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue(), coord_map


def read_embedded_xlsx(xlsx_bytes: bytes) -> Dict[str, Any]:
    """Read back categories and series from an embedded chart .xlsx package."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    try:
        ws = wb.active
        rows = [[cell.value for cell in row] for row in ws.iter_rows()]
        fmts = [[cell.number_format for cell in row] for row in ws.iter_rows()]
        if not rows:
            return {"categories": [], "series": [], "number_format": None}
        cats, ser, dom_fmt = _parse_grid_to_series(rows, fmts, orientation="columns", has_headers=True)
        return {"categories": cats, "series": ser, "number_format": dom_fmt}
    finally:
        wb.close()


def transpose_categories_and_series(
    categories: Sequence[str],
    series: Sequence[Dict[str, Any]],
) -> Tuple[List[str], List[Dict[str, Any]]]:
    """Switch Row/Column orientation cleanly without losing names or values."""
    if not series:
        return list(categories), []
    new_cats = [str(s.get("name") or f"Series {i + 1}") for i, s in enumerate(series)]
    n_old_cats = len(categories) if categories else max((len(s.get("values") or []) for s in series), default=0)
    new_series: List[Dict[str, Any]] = []
    for c_idx in range(n_old_cats):
        c_name = str(categories[c_idx]) if c_idx < len(categories) else f"Category {c_idx + 1}"
        vals = []
        for s in series:
            sv = s.get("values") or []
            vals.append(sv[c_idx] if c_idx < len(sv) else None)
        new_series.append({"name": c_name, "values": vals})
    return new_cats, new_series


def encode_chart_metadata(meta: Dict[str, Any]) -> str:
    """Serialize compact chart metadata JSON for OOXML extension storage."""
    return json.dumps(meta, separators=(",", ":"), ensure_ascii=False, default=str)


def decode_chart_metadata(raw: Optional[str]) -> Dict[str, Any]:
    if not raw:
        return {}
    try:
        parsed = json.loads(raw)
        return parsed if isinstance(parsed, dict) else {}
    except json.JSONDecodeError:
        return {}
