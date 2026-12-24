"""
High-throughput Frontier Mode Excel analyzer for 15 to 45 worksheet (150 x 55, up to 40K formulas/sheet) workbooks.

Provides 6 read-only analytical operations:
  1. map_workbook       - Compact TOC + per-sheet structure/value hashes + cross-sheet dependency graph
  2. read_sheets        - Multi-sheet 160x60 coordinate-keyed sparse reader + opt-in live fallback
  3. search_workbook    - Cross-sheet value/formula/regex search with row/col context
  4. trace_dependencies - Multi-hop cross-sheet precedent & dependent tracer
  5. audit_workbook     - Full or partial-sheet formula, R1C1, broken-link, circular, and hardcode audit
  6. diff_workbooks     - 1-call incremental diff separating direct user edits from cascading recalculations
"""

from __future__ import annotations

import asyncio
import math
import re
import threading
from collections import Counter
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string

from controllers.excel.reader import ExcelReaderMixin
from frontier.dependency_graph import (
    _row_label,
    build_dependency_graph,
    trace_cell_dependencies,
)
from frontier.snapshot_cache import FrontierSnapshotCache, SheetSnapshot, WorkbookSnapshot
from integrations.applescript.base import FocusCollisionError
from utils.config import DEFAULT_CONFIG
from utils.logger import setup_logger
from utils.validators import match_sheet_name, sanitize_for_json

logger = setup_logger(__name__)

_MAX_FRONTIER_REGEX_LEN = 256
_FRONTIER_SEARCH_TIMEOUT_SEC = 30.0
_FRONTIER_AUDIT_TIMEOUT_SEC = 60.0
_MAP_COMPACT_SHEET_THRESHOLD = 25
_LIVE_FALLBACK_MAX_BAND_CELLS = 3000


def _is_unsafe_regex(pattern: str) -> bool:
    """Linear-time ReDoS check: reject nested quantified groups (e.g. ((a+))+) and quantified alternations (a|aa)+."""
    stack: List[List[bool]] = []
    in_char_class = False
    i = 0
    n = len(pattern)
    while i < n:
        ch = pattern[i]
        if ch == "\\":
            i += 2
            continue
        if in_char_class:
            if ch == "]":
                in_char_class = False
            i += 1
            continue
        if ch == "[":
            in_char_class = True
            i += 1
            continue
        if ch == "(":
            stack.append([False, False])
            i += 1
            continue
        if ch == "|" and stack:
            stack[-1][1] = True
            i += 1
            continue
        if ch == ")" and stack:
            has_q, has_alt = stack.pop()
            j = i + 1
            while j < n and pattern[j].isspace():
                j += 1
            is_quantified = j < n and (
                pattern[j] in ("+", "*")
                or (pattern[j] == "{" and bool(re.match(r"\{\d+,?\d*\}", pattern[j:])))
            )
            if is_quantified and (has_q or has_alt):
                return True
            if stack and (has_q or is_quantified):
                stack[-1][0] = True
            if stack and has_alt:
                stack[-1][1] = True
            i += 1
            continue
        if ch in ("+", "*") or (ch == "{" and bool(re.match(r"\{\d+,?\d*\}", pattern[i:]))):
            if stack:
                stack[-1][0] = True
        i += 1
    return False

_EXCEL_ERROR_TOKENS = {
    "#REF!",
    "#NAME?",
    "#VALUE!",
    "#DIV/0!",
    "#N/A",
    "#NUM!",
    "#NULL!",
    "#SPILL!",
    "#CALC!",
}

_TOTAL_COL_KEYWORDS = (
    "total",
    "sum",
    "avg",
    "average",
    "cagr",
    "ytd",
    "full year",
    "check",
)

_CALC_ROW_KEYWORDS = (
    "total",
    "subtotal",
    "sub-total",
    "margin",
    "%",
    "ebitda",
    "ebit",
    "net income",
    "gross profit",
    "operating income",
    "check",
    "cagr",
    "growth",
    "sum",
    "fcf",
    "free cash flow",
    "npv",
    "irr",
    "wacc",
    "eps",
    "ratio",
    "multiple",
)


def _resolve_target_sheets(
    snapshot: WorkbookSnapshot, sheet_names: Optional[Sequence[str]]
) -> Tuple[List[SheetSnapshot], List[str]]:
    """Match requested sheet_names (exact-first, then trimmed, then case-insensitive) preserving order."""
    if not sheet_names:
        return [snapshot.sheets[s] for s in snapshot.sheet_order], []

    matched: List[SheetSnapshot] = []
    missing: List[str] = []
    seen: set[str] = set()
    for raw in sheet_names:
        raw_str = str(raw)
        if not raw_str.strip():
            continue
        hit_name = match_sheet_name(raw_str, snapshot.sheet_order)
        if hit_name is None:
            missing.append(raw_str.strip())
        elif hit_name not in seen:
            matched.append(snapshot.sheets[hit_name])
            seen.add(hit_name)
    if not matched:
        raise ValueError(
            f"None of the requested sheet_names {list(sheet_names)} matched. "
            f"Available sheets: {snapshot.sheet_order}"
        )
    return matched, missing


def _parse_row_bounds(
    row_range: Optional[Union[str, Sequence[int]]], default_max: int
) -> Tuple[int, int]:
    if row_range is None:
        return 1, default_max
    if isinstance(row_range, (list, tuple)) and len(row_range) == 2:
        r1, r2 = int(row_range[0]), int(row_range[1])
        return max(1, min(r1, r2)), max(1, max(r1, r2))
    txt = str(row_range).strip()
    if ":" in txt:
        a, b = txt.split(":", 1)
        r1, r2 = int(a.strip()), int(b.strip())
        return max(1, min(r1, r2)), max(1, max(r1, r2))
    val = int(txt)
    return max(1, val), max(1, val)


def _parse_col_token(tok: str) -> int:
    t = tok.strip().upper()
    if t.isdigit():
        return max(1, int(t))
    return max(1, column_index_from_string(t))


def _parse_col_bounds(
    col_range: Optional[Union[str, Sequence[Union[int, str]]]], default_max: int
) -> Tuple[int, int]:
    if col_range is None:
        return 1, default_max
    if isinstance(col_range, (list, tuple)) and len(col_range) == 2:
        c1 = _parse_col_token(str(col_range[0]))
        c2 = _parse_col_token(str(col_range[1]))
        return min(c1, c2), max(c1, c2)
    txt = str(col_range).strip()
    if ":" in txt:
        a, b = txt.split(":", 1)
        c1, c2 = _parse_col_token(a), _parse_col_token(b)
        return min(c1, c2), max(c1, c2)
    c1 = _parse_col_token(txt)
    return c1, c1


def _detect_header_preview(sh: SheetSnapshot, max_items: int = 12) -> Optional[Dict[str, Any]]:
    """Find the first header-like row (earliest row in 1..12 with >=3 populated cells)."""
    row_counts: Dict[int, List[Tuple[int, Any]]] = {}
    for (r, c), val in sh.values.items():
        if r <= 12 and val is not None and str(val).strip() != "":
            row_counts.setdefault(r, []).append((c, val))
    for r in sorted(row_counts):
        items = sorted(row_counts[r], key=lambda x: x[0])
        if len(items) >= 3:
            preview = {get_column_letter(c): v for c, v in items[:max_items]}
            return {"row": r, "columns": preview, "total_headers": len(items)}
    if row_counts:
        first_r = min(row_counts)
        items = sorted(row_counts[first_r], key=lambda x: x[0])
        return {
            "row": first_r,
            "columns": {get_column_letter(c): v for c, v in items[:max_items]},
            "total_headers": len(items),
        }
    return None


def _col_header_label(sh: SheetSnapshot, col: int) -> Optional[str]:
    for r in range(1, 10):
        v = sh.values.get((r, col))
        if isinstance(v, str) and v.strip():
            return v.strip()[:60]
        if isinstance(v, (int, float)) and 1990 <= v <= 2100:
            return str(int(v))
    return None


class FrontierExcelAnalyzer:
    """Isolated Frontier Mode analyzer backed by FrontierSnapshotCache."""

    def __init__(self, excel_controller: Any, applescript_bridge: Any) -> None:
        self.excel = excel_controller
        self.applescript = applescript_bridge
        self.cache = FrontierSnapshotCache(max_entries=3)

    async def map_workbook(
        self,
        file_path: Optional[str] = None,
        workbook_id: Optional[str] = None,
        include_dependency_graph: bool = True,
    ) -> Dict[str, Any]:
        """Return a compact 1-call TOC and cross-sheet dependency graph for all sheets."""
        snap, cache_hit = await self.cache.get_snapshot(
            self.excel, file_path=file_path, workbook_id=workbook_id
        )
        graph = (
            await asyncio.to_thread(build_dependency_graph, snap)
            if include_dependency_graph
            else None
        )

        sheets_summary: List[Dict[str, Any]] = []
        total_formulas = 0
        total_uncached = 0
        compact_map = len(snap.sheet_order) > _MAP_COMPACT_SHEET_THRESHOLD
        header_cap = 6 if compact_map else 12

        for sname in snap.sheet_order:
            sh = snap.sheets[sname]
            fml_cnt = len(sh.formulas)
            unc_cnt = len(sh.uncached_formulas)
            total_formulas += fml_cnt
            total_uncached += unc_cnt
            item: Dict[str, Any] = {
                "sheet_name": sh.name,
                "rows": sh.max_row,
                "cols": sh.max_col,
                "used_range": (
                    f"A1:{get_column_letter(max(sh.max_col, 1))}{max(sh.max_row, 1)}"
                    if sh.max_row > 0 and sh.max_col > 0
                    else "empty"
                ),
                "non_empty_cells": len(set(sh.values.keys()) | set(sh.formulas.keys())),
                "formula_count": fml_cnt,
                "structure_hash": sh.structure_hash,
                "value_hash": sh.value_hash,
            }
            if sh.hidden:
                item["hidden"] = True
            if unc_cnt:
                item["uncached_formula_count"] = unc_cnt
            if sh.tables:
                item["tables"] = sh.tables
            if sh.comments:
                item["comment_count"] = len(sh.comments)
            if sh.scenarios and sh.scenarios.get("scenario_count"):
                item["scenario_count"] = sh.scenarios["scenario_count"]
            hdr = _detect_header_preview(sh, max_items=header_cap)
            if hdr:
                item["header_preview"] = hdr
            if not compact_map and graph is not None and sname in graph.sheet_edges:
                item["references_sheets"] = graph.sheet_edges[sname]
            sheets_summary.append(item)

        out: Dict[str, Any] = {
            "status": "success",
            "mode": "frontier",
            "engine": snap.engine,
            "cache_hit": cache_hit,
            "sheet_count": len(snap.sheet_order),
            "total_formulas": total_formulas,
            "total_uncached_formulas": total_uncached,
            "workbook_structure_hash": snap.workbook_structure_hash,
            "workbook_value_hash": snap.workbook_value_hash,
            "sheets": sheets_summary,
        }
        if compact_map:
            out["map_compact"] = True
        if snap.file_path:
            out["file_path"] = snap.file_path
        if snap.workbook_id:
            out["workbook_id"] = snap.workbook_id
        if snap.external_links_count:
            out["external_links_count"] = snap.external_links_count
        if graph is not None:
            out["sheet_dependency_graph"] = graph.sheet_edges
            if graph.broken_sheet_refs:
                out["broken_sheet_ref_count"] = len(graph.broken_sheet_refs)
        if total_uncached > 0:
            out["uncached_warning"] = (
                f"{total_uncached} formula cells have no cached value on disk. "
                "Pass live_fallback=true to excel_frontier_read_sheets to evaluate them via Microsoft Excel."
            )
        return sanitize_for_json(out)

    async def read_sheets(
        self,
        sheet_names: List[str],
        file_path: Optional[str] = None,
        workbook_id: Optional[str] = None,
        max_rows: int = 160,
        max_cols: int = 60,
        row_range: Optional[Union[str, Sequence[int]]] = None,
        col_range: Optional[Union[str, Sequence[Union[int, str]]]] = None,
        include_formulas: bool = True,
        include_number_formats: bool = False,
        include_comments: bool = False,
        include_scenarios: bool = False,
        live_fallback: bool = False,
    ) -> Dict[str, Any]:
        """Read 1 to 5 sheets up to 160x60 as coordinate-keyed sparse rows + sparse formula maps."""
        if not sheet_names:
            raise ValueError(
                "Provide sheet_names (1 to 5 tabs) to excel_frontier_read_sheets. "
                "Call excel_frontier_map first to inspect all tab names."
            )
        snap, cache_hit = await self.cache.get_snapshot(
            self.excel, file_path=file_path, workbook_id=workbook_id
        )
        targets, missing = _resolve_target_sheets(snap, sheet_names)

        eff_max_rows = max(1, min(int(max_rows), 500))
        eff_max_cols = max(1, min(int(max_cols), 120))
        r_min, r_max_req = _parse_row_bounds(row_range, eff_max_rows)
        c_min, c_max_req = _parse_col_bounds(col_range, eff_max_cols)

        sheets_out: List[Dict[str, Any]] = []
        live_ranges_needed: List[Dict[str, Any]] = []
        sheet_bounds_map: Dict[str, Tuple[int, int, int, int]] = {}

        for sh in targets:
            r_end = min(sh.max_row, r_max_req, r_min + eff_max_rows - 1) if sh.max_row > 0 else 0
            c_end = min(sh.max_col, c_max_req, c_min + eff_max_cols - 1) if sh.max_col > 0 else 0
            truncated_rows = sh.max_row > r_end
            truncated_cols = sh.max_col > c_end

            sparse_rows: Dict[str, Dict[str, Any]] = {}
            sparse_formulas: Dict[str, str] = {}
            sparse_nfmts: Dict[str, str] = {}
            uncached_in_window: List[str] = []

            win_coords = {
                coord
                for coord in sh.values
                if r_min <= coord[0] <= r_end and c_min <= coord[1] <= c_end
            }
            for coord in sh.formulas:
                if r_min <= coord[0] <= r_end and c_min <= coord[1] <= c_end:
                    win_coords.add(coord)
            for r, c in sorted(win_coords):
                col_let = get_column_letter(c)
                coord = f"{col_let}{r}"
                if (r, c) in sh.values:
                    sparse_rows.setdefault(str(r), {})[col_let] = sh.values[(r, c)]
                elif (r, c) in sh.formulas:
                    uncached_in_window.append(coord)
                if include_formulas and (r, c) in sh.formulas:
                    sparse_formulas[coord] = sh.formulas[(r, c)]
                if include_number_formats and (r, c) in sh.number_formats:
                    sparse_nfmts[coord] = sh.number_formats[(r, c)]

            sheet_entry: Dict[str, Any] = {
                "sheet_name": sh.name,
                "total_rows": sh.max_row,
                "total_cols": sh.max_col,
                "window": (
                    f"{get_column_letter(c_min)}{r_min}:{get_column_letter(max(c_end, c_min))}{max(r_end, r_min)}"
                    if r_end > 0 and c_end > 0
                    else "empty"
                ),
                "rows": sparse_rows,
            }
            if sh.hidden:
                sheet_entry["hidden"] = True
            if truncated_rows or truncated_cols:
                sheet_entry["truncated"] = {
                    "rows": truncated_rows,
                    "cols": truncated_cols,
                }
            if include_formulas and sparse_formulas:
                sheet_entry["formulas"] = sparse_formulas
            if include_number_formats and sparse_nfmts:
                sheet_entry["number_formats"] = sparse_nfmts
            if include_comments and sh.comments:
                win_comments: Dict[str, Any] = {}
                r_hi = r_max_req if row_range is not None else max(r_end, r_min)
                c_hi = c_max_req if col_range is not None else max(c_end, c_min)
                for c_ref, c_info in sh.comments.items():
                    try:
                        c_let, r_num = coordinate_from_string(c_ref)
                        c_idx = column_index_from_string(c_let)
                        if r_min <= r_num <= r_hi and c_min <= c_idx <= c_hi:
                            win_comments[c_ref] = c_info
                    except Exception:
                        continue
                if win_comments:
                    sheet_entry["comments"] = win_comments
            if include_scenarios and sh.scenarios:
                sheet_entry["scenarios"] = sh.scenarios
            if uncached_in_window:
                sheet_entry["uncached_formula_count"] = len(uncached_in_window)
                sheet_entry["uncached_sample"] = uncached_in_window[:10]
                if live_fallback and r_end > 0 and c_end > 0:
                    live_ranges_needed.append(
                        {
                            "sheet_name": sh.name,
                            "range_ref": f"{get_column_letter(c_min)}{r_min}:{get_column_letter(c_end)}{r_end}",
                        }
                    )
                    sheet_bounds_map[sh.name] = (r_min, r_end, c_min, c_end)
            sheets_out.append(sheet_entry)

        out: Dict[str, Any] = {
            "status": "success",
            "mode": "frontier",
            "engine": snap.engine,
            "cache_hit": cache_hit,
            "sheets_read": len(sheets_out),
            "sheets": sheets_out,
        }
        if snap.file_path:
            out["file_path"] = snap.file_path
        if missing:
            out["missing_sheets"] = missing

        # Opt-in read-only live Excel fallback when uncached formulas exist
        if live_fallback and live_ranges_needed and snap.file_path:
            if not DEFAULT_CONFIG.get("enable_applescript", True):
                out["live_fallback_warning"] = (
                    "AppleScript is disabled (M365_MCP_ENABLE_APPLESCRIPT=false); returning disk snapshot."
                )
            else:
                await self._apply_live_read_only_fallback(
                    out, snap.file_path, live_ranges_needed, sheet_bounds_map, sheets_out
                )

        return sanitize_for_json(out)

    async def _apply_live_read_only_fallback(
        self,
        out: Dict[str, Any],
        file_path: str,
        live_ranges: List[Dict[str, Any]],
        bounds_map: Dict[str, Tuple[int, int, int, int]],
        sheets_out: List[Dict[str, Any]],
    ) -> None:
        """Evaluate uncached formulas via read-only live Excel without touching disk (auto-chunking >3,000-cell sheets)."""
        opened_by_us = False
        wb_name: Optional[str] = None
        try:
            open_info = await self.applescript.find_open_excel_workbook_by_path(file_path)
            if open_info is not None:
                wb_name = open_info.get("name")
            else:
                open_res = await self.applescript.open_excel_file(
                    file_path, read_only=True, activate=False
                )
                wb_name = open_res.get("workbook_name")
                opened_by_us = True

            # Chunk any wide range exceeding 3,000 cells into <=3,000-cell row bands so full 160x60 windows evaluate completely
            chunked_ranges: List[Dict[str, Any]] = []
            band_starts: List[Tuple[str, int, int]] = []
            for spec in live_ranges:
                sname = spec["sheet_name"]
                if sname not in bounds_map:
                    continue
                r_min, r_end, c_min, c_end = bounds_map[sname]
                width = max(1, c_end - c_min + 1)
                band_rows = max(1, _LIVE_FALLBACK_MAX_BAND_CELLS // width)
                cur_r = r_min
                while cur_r <= r_end:
                    hi_r = min(r_end, cur_r + band_rows - 1)
                    chunked_ranges.append(
                        {
                            "sheet_name": sname,
                            "range_ref": f"{get_column_letter(c_min)}{cur_r}:{get_column_letter(c_end)}{hi_r}",
                        }
                    )
                    band_starts.append((sname, cur_r, c_min))
                    cur_r = hi_r + 1

            batch_res = await self.applescript.batch_read_live_excel_ranges(
                ranges=chunked_ranges,
                workbook_name=wb_name,
                include_formulas=False,
                include_display_values=False,
            )
            by_sheet = {entry["sheet_name"]: entry for entry in sheets_out}
            truncated_sheets: set[str] = set()
            evaluated_sheets: set[str] = set()
            for idx, item in enumerate(batch_res.get("results", [])):
                sname = item.get("sheet_name")
                if idx < len(band_starts) and band_starts[idx][0] == sname:
                    _, band_r_min, band_c_min = band_starts[idx]
                elif sname in bounds_map:
                    band_r_min, _, band_c_min, _ = bounds_map[sname]
                else:
                    continue
                if sname not in by_sheet:
                    continue
                target_entry = by_sheet[sname]
                rows_dict = target_entry["rows"]
                for r_off, row_vals in enumerate(item.get("values") or []):
                    r_num = band_r_min + r_off
                    for c_off, val in enumerate(row_vals):
                        if val is None or val == "":
                            continue
                        col_let = get_column_letter(band_c_min + c_off)
                        rows_dict.setdefault(str(r_num), {})[col_let] = val
                evaluated_sheets.add(sname)
                if item.get("truncated"):
                    truncated_sheets.add(sname)
            for sname in evaluated_sheets:
                target_entry = by_sheet[sname]
                target_entry["live_evaluated"] = True
                if sname in truncated_sheets:
                    target_entry["live_fallback_truncated"] = True
                else:
                    target_entry.pop("uncached_formula_count", None)
                    target_entry.pop("uncached_sample", None)
            out["live_fallback_used"] = True
        except TimeoutError as exc:
            out["awaiting_user_action"] = True
            out["live_fallback_error"] = str(exc)
            out["hint"] = (
                "HARD STOP IMMEDIATELY: Microsoft Excel timed out during read-only live fallback "
                "(likely waiting on a macOS 'Grant Access' or modal dialog). Do NOT retry blindly or "
                "invent uncached numbers; ask the user to approve/dismiss the Excel dialog and reply 'continue'."
            )
        except FocusCollisionError as exc:
            out["awaiting_user_action"] = True
            out["live_fallback_error"] = str(exc)
            out["app_name"] = exc.app_name
            out["active_document"] = exc.active_document
            out["target_document"] = exc.target_document
            out["hint"] = (
                f"HARD STOP IMMEDIATELY: {exc.app_name} is currently frontmost on '{exc.active_document}'. "
                f"Opening '{exc.target_document}' for live formula fallback would steal keyboard input. "
                f"Ask the user to switch out of {exc.app_name} and reply 'continue'."
            )
        except PermissionError as exc:
            out["awaiting_user_action"] = True
            out["live_fallback_error"] = str(exc)
            out["hint"] = (
                "HARD STOP IMMEDIATELY: macOS denied permission for live Microsoft Excel fallback "
                "(Automation -1743 or Files & Folders access). Do NOT invent uncached numbers; "
                "ask the user to grant permission in System Settings > Privacy & Security and reply 'continue'."
            )
        except Exception as exc:
            out["live_fallback_warning"] = f"Live Excel fallback unavailable: {exc}"
        finally:
            if opened_by_us and wb_name:
                try:
                    await self.applescript.close_excel_workbook(
                        workbook_name=wb_name, save_changes="no"
                    )
                except Exception as exc:
                    logger.debug(f"Frontier cleanup close_excel_workbook skipped for '{wb_name}': {exc}")

    async def search_workbook(
        self,
        query: str,
        file_path: Optional[str] = None,
        workbook_id: Optional[str] = None,
        scope: str = "both",
        sheet_names: Optional[List[str]] = None,
        regex: bool = False,
        max_hits: int = 100,
    ) -> Dict[str, Any]:
        """Search values and/or formulas across all or selected tabs with row/column context."""
        if not query or not str(query).strip():
            raise ValueError("Provide a non-empty query string for excel_frontier_search.")
        scope_norm = (scope or "both").strip().lower()
        if scope_norm not in ("both", "values", "formulas"):
            raise ValueError("scope must be 'both', 'values', or 'formulas'.")

        snap, cache_hit = await self.cache.get_snapshot(
            self.excel, file_path=file_path, workbook_id=workbook_id
        )
        targets, missing = _resolve_target_sheets(snap, sheet_names)
        cap = max(1, min(int(max_hits), 500))

        pattern: Optional[re.Pattern[str]] = None
        if regex:
            if len(query) > _MAX_FRONTIER_REGEX_LEN:
                raise ValueError(
                    f"Regex query exceeds {_MAX_FRONTIER_REGEX_LEN} characters; simplify the pattern or pass regex=False."
                )
            if _is_unsafe_regex(query):
                raise ValueError(
                    "Unsafe nested-quantifier or quantified-alternation regex rejected to prevent catastrophic backtracking; simplify the pattern or pass regex=False."
                )
            try:
                pattern = re.compile(query, re.IGNORECASE)
            except re.error as exc:
                raise ValueError(f"Invalid regular expression '{query}': {exc}") from exc

        q_low = query.lower()
        abort_event = threading.Event()

        def _matches(text: str) -> bool:
            if pattern is not None:
                return bool(pattern.search(text[:4096]))
            return q_low in text.lower()

        def _scan_search() -> Tuple[List[Dict[str, Any]], int]:
            local_hits: List[Dict[str, Any]] = []
            local_total = 0
            for sh in targets:
                if abort_event.is_set():
                    break
                all_coords = sorted(set(sh.values.keys()) | set(sh.formulas.keys()))
                for r, c in all_coords:
                    if abort_event.is_set():
                        break
                    val = sh.values.get((r, c))
                    fml = sh.formulas.get((r, c))
                    matched = False
                    if scope_norm in ("both", "values") and val is not None:
                        if _matches(str(val)):
                            matched = True
                    if not matched and scope_norm in ("both", "formulas") and fml is not None:
                        if _matches(fml):
                            matched = True
                    if matched:
                        local_total += 1
                        if len(local_hits) < cap:
                            item: Dict[str, Any] = {
                                "sheet": sh.name,
                                "cell": f"{get_column_letter(c)}{r}",
                            }
                            rlbl = _row_label(sh, r, c)
                            if rlbl:
                                item["row_label"] = rlbl
                            chdr = _col_header_label(sh, c)
                            if chdr:
                                item["col_header"] = chdr
                            if val is not None:
                                item["value"] = val
                            if fml is not None:
                                item["formula"] = fml
                            local_hits.append(item)
            return local_hits, local_total

        try:
            hits, total_matches = await asyncio.wait_for(
                asyncio.to_thread(_scan_search),
                timeout=_FRONTIER_SEARCH_TIMEOUT_SEC,
            )
        except asyncio.TimeoutError as exc:
            abort_event.set()
            raise ValueError(
                f"Frontier search timed out after {_FRONTIER_SEARCH_TIMEOUT_SEC:g}s; narrow sheet_names or use a literal query (regex=False)."
            ) from exc
        finally:
            abort_event.set()

        out: Dict[str, Any] = {
            "status": "success",
            "mode": "frontier",
            "cache_hit": cache_hit,
            "query": query,
            "scope": scope_norm,
            "total_matches": total_matches,
            "returned_hits": len(hits),
            "hits": hits,
        }
        if total_matches > len(hits):
            out["truncated"] = True
        if missing:
            out["missing_sheets"] = missing
        return sanitize_for_json(out)

    async def trace_dependencies(
        self,
        sheet_name: str,
        cell: str,
        file_path: Optional[str] = None,
        workbook_id: Optional[str] = None,
        direction: str = "both",
        max_depth: int = 3,
        max_nodes: int = 150,
    ) -> Dict[str, Any]:
        """Trace multi-hop cross-sheet precedents and/or dependents for a cell."""
        snap, cache_hit = await self.cache.get_snapshot(
            self.excel, file_path=file_path, workbook_id=workbook_id
        )
        res = await asyncio.to_thread(
            trace_cell_dependencies,
            snapshot=snap,
            sheet_name=sheet_name,
            cell=cell,
            direction=direction,
            max_depth=max_depth,
            max_nodes=max_nodes,
        )
        res["mode"] = "frontier"
        res["cache_hit"] = cache_hit
        return sanitize_for_json(res)

    async def audit_workbook(
        self,
        file_path: Optional[str] = None,
        workbook_id: Optional[str] = None,
        sheet_names: Optional[List[str]] = None,
        sheets: Optional[List[str]] = None,
        include_heuristics: bool = False,
        include_r1c1_inconsistencies: Optional[bool] = None,
        include_hardcode_checks: Optional[bool] = None,
        max_findings_per_category: int = 100,
    ) -> Dict[str, Any]:
        """Compact institutional audit over cached snapshot; gates legacy R1C1/hardcode heuristics behind include_heuristics=True."""
        effective_sheets = sheet_names if sheet_names is not None else sheets
        run_r1c1 = (
            bool(include_r1c1_inconsistencies)
            if include_r1c1_inconsistencies is not None
            else bool(include_heuristics)
        )
        run_hardcode = (
            bool(include_hardcode_checks)
            if include_hardcode_checks is not None
            else bool(include_heuristics)
        )
        snap, cache_hit = await self.cache.get_snapshot(
            self.excel, file_path=file_path, workbook_id=workbook_id
        )
        targets, missing = _resolve_target_sheets(snap, effective_sheets)
        target_names = {sh.name for sh in targets}
        cap = max(10, min(int(max_findings_per_category), 500))
        abort_event = threading.Event()

        def _run_audit_sync() -> Dict[str, Any]:
            graph = build_dependency_graph(snap)
            error_cells: List[Dict[str, Any]] = []
            r1c1_inconsistencies: List[Dict[str, Any]] = []
            suspicious_literals: List[Dict[str, Any]] = []
            uncached_by_sheet: Dict[str, int] = {}
            total_formulas = 0

            for sh in targets:
                if abort_event.is_set():
                    break
                total_formulas += len(sh.formulas)
                if sh.uncached_formulas:
                    uncached_by_sheet[sh.name] = len(sh.uncached_formulas)

                # 1. Excel error tokens
                for (r, c), val in sh.values.items():
                    if isinstance(val, str) and val.strip().upper() in _EXCEL_ERROR_TOKENS:
                        error_cells.append(
                            {
                                "sheet": sh.name,
                                "cell": f"{get_column_letter(c)}{r}",
                                "error": val.strip().upper(),
                                "formula": sh.formulas.get((r, c)),
                            }
                        )

                if not (run_r1c1 or run_hardcode):
                    continue

                # Group formulas and numeric literals by row for R1C1 & hardcode checks
                row_formulas: Dict[int, List[Tuple[int, str, str]]] = {}
                row_numerics: Dict[int, List[Tuple[int, Any]]] = {}
                for (r, c), fml in sh.formulas.items():
                    sig = ExcelReaderMixin._formula_to_r1c1_signature(fml, r, c)
                    row_formulas.setdefault(r, []).append((c, fml, sig))
                for (r, c), val in sh.values.items():
                    if (r, c) not in sh.formulas and isinstance(val, (int, float)) and not isinstance(val, bool):
                        row_numerics.setdefault(r, []).append((c, val))

                # 2. R1C1 horizontal formula consistency checks across wide schedules
                if run_r1c1:
                    for r, entries in sorted(row_formulas.items()):
                        if len(entries) < 3:
                            continue
                        # Exclude summary/total columns from breaking horizontal R1C1 consistency
                        filtered: List[Tuple[int, str, str]] = []
                        for c, fml, sig in entries:
                            chdr = (_col_header_label(sh, c) or "").lower()
                            if any(kw in chdr for kw in _TOTAL_COL_KEYWORDS):
                                continue
                            filtered.append((c, fml, sig))
                        if len(filtered) < 3:
                            continue
                        sig_counts = Counter(sig for _, _, sig in filtered)
                        dominant_sig, dom_cnt = sig_counts.most_common(1)[0]
                        if dom_cnt < 2 or dom_cnt == len(filtered):
                            continue
                        for c, fml, sig in filtered:
                            if sig != dominant_sig:
                                r1c1_inconsistencies.append(
                                    {
                                        "sheet": sh.name,
                                        "cell": f"{get_column_letter(c)}{r}",
                                        "row_label": _row_label(sh, r, c),
                                        "formula": fml,
                                        "signature": sig,
                                        "dominant_signature": dominant_sig,
                                    }
                                )

                # 3. Suspicious hardcoded numeric literals inside formula rows or calc-labeled rows
                if run_hardcode:
                    for r, num_entries in sorted(row_numerics.items()):
                        fml_in_row = len(row_formulas.get(r, []))
                        rlbl = (_row_label(sh, r, max(c for c, _ in num_entries)) or "").lower()
                        is_calc_row = any(kw in rlbl for kw in _CALC_ROW_KEYWORDS)
                        if fml_in_row >= 2 or (is_calc_row and fml_in_row >= 1):
                            for c, val in num_entries:
                                # Ignore year headers (e.g., 2024..2035) in top header rows
                                if r <= 8 and 1990 <= val <= 2100:
                                    continue
                                suspicious_literals.append(
                                    {
                                        "sheet": sh.name,
                                        "cell": f"{get_column_letter(c)}{r}",
                                        "row_label": _row_label(sh, r, c),
                                        "value": val,
                                        "reason": (
                                            f"Hardcoded numeric literal in row with {fml_in_row} formulas"
                                        ),
                                    }
                                )

            broken_refs = [
                b for b in graph.broken_sheet_refs if b["sheet"] in target_names
            ]
            self_circ = [
                c for c in graph.self_circular_cells if c["sheet"] in target_names
            ]

            total_issues = (
                len(error_cells)
                + len(broken_refs)
                + len(self_circ)
                + (len(r1c1_inconsistencies) if run_r1c1 else 0)
                + (len(suspicious_literals) if run_hardcode else 0)
            )
            summary: Dict[str, Any] = {
                "error_cells": len(error_cells),
                "broken_sheet_refs": len(broken_refs),
                "self_circular_refs": len(self_circ),
                "external_links": snap.external_links_count,
                "uncached_formulas": sum(uncached_by_sheet.values()),
            }
            if run_r1c1:
                summary["r1c1_inconsistencies"] = len(r1c1_inconsistencies)
            if run_hardcode:
                summary["suspicious_literals"] = len(suspicious_literals)

            res_out: Dict[str, Any] = {
                "status": "success",
                "mode": "frontier",
                "engine": snap.engine,
                "cache_hit": cache_hit,
                "sheets_audited": len(targets),
                "total_formulas": total_formulas,
                "clean": total_issues == 0,
                "summary": summary,
                "error_cells": error_cells[:cap],
                "broken_sheet_refs": broken_refs[:cap],
                "self_circular_refs": self_circ[:cap],
                "external_links": snap.external_links_count,
            }
            if run_r1c1:
                res_out["r1c1_inconsistencies"] = r1c1_inconsistencies[:cap]
            if run_hardcode:
                res_out["suspicious_literals"] = suspicious_literals[:cap]
            if uncached_by_sheet:
                res_out["uncached_by_sheet"] = uncached_by_sheet
            if missing:
                res_out["missing_sheets"] = missing
            checked_lists = [error_cells, broken_refs, self_circ]
            if run_r1c1:
                checked_lists.append(r1c1_inconsistencies)
            if run_hardcode:
                checked_lists.append(suspicious_literals)
            if any(len(lst) > cap for lst in checked_lists):
                res_out["truncated"] = True
            return res_out

        try:
            out = await asyncio.wait_for(
                asyncio.to_thread(_run_audit_sync),
                timeout=_FRONTIER_AUDIT_TIMEOUT_SEC,
            )
        except asyncio.TimeoutError as exc:
            abort_event.set()
            raise ValueError(
                f"Frontier audit timed out after {_FRONTIER_AUDIT_TIMEOUT_SEC:g}s; pass sheet_names to audit subsets."
            ) from exc
        finally:
            abort_event.set()
        return sanitize_for_json(out)

    async def diff_workbooks(
        self,
        baseline_file_path: str,
        current_file_path: Optional[str] = None,
        current_workbook_id: Optional[str] = None,
        sheet_names: Optional[Sequence[str]] = None,
        max_edits_per_sheet: int = 50,
    ) -> Dict[str, Any]:
        """Compare a baseline workbook (such as a verified checkpoint) against the current workbook.

        Separates direct input/formula edits from cascading recalculated formula outputs, flags any
        new Excel error cells on downstream tabs, skips unchanged sheets, and returns the exact
        recommended_sheets_to_audit list for incremental re-auditing.
        """
        base_snap, base_cache_hit = await self.cache.get_snapshot(
            self.excel, file_path=baseline_file_path
        )
        curr_snap, curr_cache_hit = await self.cache.get_snapshot(
            self.excel, file_path=current_file_path, workbook_id=current_workbook_id
        )

        cap = max(1, min(int(max_edits_per_sheet), 500))
        err_cap = 25

        def _is_excel_error(val: Any) -> bool:
            return isinstance(val, str) and val.strip() in _EXCEL_ERROR_TOKENS

        def _values_equal(a: Any, b: Any) -> bool:
            if a == "":
                a = None
            if b == "":
                b = None
            if a is b:
                return True
            if a is None or b is None:
                return False
            if isinstance(a, bool) or isinstance(b, bool):
                return isinstance(a, bool) and isinstance(b, bool) and a == b
            if isinstance(a, (int, float)) and isinstance(b, (int, float)):
                if math.isnan(a) and math.isnan(b):
                    return True
                if math.isnan(a) or math.isnan(b):
                    return False
                return math.isclose(float(a), float(b), rel_tol=1e-9, abs_tol=1e-9)
            if isinstance(a, (datetime, date)) and isinstance(b, (datetime, date)):
                return a.isoformat() == b.isoformat()
            return a == b

        abort_event = threading.Event()

        def _run_diff_sync() -> Dict[str, Any]:
            missing_diff_sheets: List[str] = []
            if sheet_names:
                requested = {str(s).strip().lower() for s in sheet_names if str(s).strip()}
                base_order = [s for s in base_snap.sheet_order if s.strip().lower() in requested]
                curr_order = [s for s in curr_snap.sheet_order if s.strip().lower() in requested]
                found_low = {s.strip().lower() for s in base_order} | {s.strip().lower() for s in curr_order}
                missing_diff_sheets = [
                    str(s) for s in sheet_names if str(s).strip() and str(s).strip().lower() not in found_low
                ]
                if not base_order and not curr_order:
                    raise ValueError(
                        f"None of the requested sheet_names {list(sheet_names)} exist in either workbook. "
                        f"Baseline sheets: {base_snap.sheet_order}; Current sheets: {curr_snap.sheet_order}"
                    )
            else:
                base_order = list(base_snap.sheet_order)
                curr_order = list(curr_snap.sheet_order)

            base_set = set(base_order)
            curr_set = set(curr_order)
            added_sheets = [s for s in curr_order if s not in base_set]
            removed_sheets = [s for s in base_order if s not in curr_set]
            common_sheets = [s for s in curr_order if s in base_set]

            unchanged_sheets: List[str] = []
            directly_edited_sheets: List[Dict[str, Any]] = []
            cascading_recalc_sheets: List[Dict[str, Any]] = []
            sheets_with_new_errors: set[str] = set()
            edited_sheet_names: set[str] = set()
            total_direct_edits = 0
            total_cascading_recalcs = 0
            total_new_errors = 0

            for sname in common_sheets:
                if abort_event.is_set():
                    break
                b_sh = base_snap.sheets[sname]
                c_sh = curr_snap.sheets[sname]

                if (
                    b_sh.structure_hash == c_sh.structure_hash
                    and b_sh.value_hash == c_sh.value_hash
                ):
                    unchanged_sheets.append(sname)
                    continue

                all_coords = sorted(
                    set(b_sh.values.keys())
                    | set(b_sh.formulas.keys())
                    | set(c_sh.values.keys())
                    | set(c_sh.formulas.keys())
                )

                direct_edits: List[Dict[str, Any]] = []
                direct_edit_count = 0
                recalc_count = 0
                new_errors: List[Dict[str, Any]] = []

                for coord in all_coords:
                    if abort_event.is_set():
                        break
                    r, c = coord
                    b_fml = b_sh.formulas.get(coord)
                    c_fml = c_sh.formulas.get(coord)
                    b_val = b_sh.values.get(coord)
                    c_val = c_sh.values.get(coord)

                    if b_fml is not None and c_fml is not None:
                        if b_fml != c_fml:
                            direct_edit_count += 1
                            if len(direct_edits) < cap:
                                direct_edits.append(
                                    {
                                        "cell": f"{get_column_letter(c)}{r}",
                                        "row_label": _row_label(c_sh, r, c)
                                        or _row_label(b_sh, r, c),
                                        "col_header": _col_header_label(c_sh, c)
                                        or _col_header_label(b_sh, c),
                                        "edit_type": "formula_changed",
                                        "old": b_fml,
                                        "new": c_fml,
                                        "old_value": b_val,
                                        "new_value": c_val,
                                    }
                                )
                        elif not _values_equal(b_val, c_val):
                            recalc_count += 1
                    elif b_fml is None and c_fml is not None:
                        direct_edit_count += 1
                        if len(direct_edits) < cap:
                            direct_edits.append(
                                {
                                    "cell": f"{get_column_letter(c)}{r}",
                                    "row_label": _row_label(c_sh, r, c)
                                    or _row_label(b_sh, r, c),
                                    "col_header": _col_header_label(c_sh, c)
                                    or _col_header_label(b_sh, c),
                                    "edit_type": (
                                        "input_to_formula"
                                        if b_val is not None
                                        else "formula_added"
                                    ),
                                    "old": b_val,
                                    "new": c_fml,
                                    "new_value": c_val,
                                }
                            )
                    elif b_fml is not None and c_fml is None:
                        direct_edit_count += 1
                        if len(direct_edits) < cap:
                            direct_edits.append(
                                {
                                    "cell": f"{get_column_letter(c)}{r}",
                                    "row_label": _row_label(c_sh, r, c)
                                    or _row_label(b_sh, r, c),
                                    "col_header": _col_header_label(c_sh, c)
                                    or _col_header_label(b_sh, c),
                                    "edit_type": (
                                        "formula_to_input"
                                        if c_val is not None
                                        else "formula_cleared"
                                    ),
                                    "old": b_fml,
                                    "new": c_val,
                                }
                            )
                    else:
                        if not _values_equal(b_val, c_val):
                            direct_edit_count += 1
                            if len(direct_edits) < cap:
                                edit_kind = (
                                    "input_added"
                                    if b_val is None
                                    else (
                                        "input_cleared"
                                        if c_val is None
                                        else "input_changed"
                                    )
                                )
                                direct_edits.append(
                                    {
                                        "cell": f"{get_column_letter(c)}{r}",
                                        "row_label": _row_label(c_sh, r, c)
                                        or _row_label(b_sh, r, c),
                                        "col_header": _col_header_label(c_sh, c)
                                        or _col_header_label(b_sh, c),
                                        "edit_type": edit_kind,
                                        "old": b_val,
                                        "new": c_val,
                                    }
                                )

                    if _is_excel_error(c_val) and not _values_equal(b_val, c_val):
                        total_new_errors += 1
                        sheets_with_new_errors.add(sname)
                        if len(new_errors) < err_cap:
                            new_errors.append(
                                {
                                    "cell": f"{get_column_letter(c)}{r}",
                                    "row_label": _row_label(c_sh, r, c),
                                    "col_header": _col_header_label(c_sh, c),
                                    "old_value": b_val,
                                    "error": c_val,
                                    "formula": c_fml,
                                }
                            )

                total_direct_edits += direct_edit_count
                total_cascading_recalcs += recalc_count

                if direct_edit_count > 0:
                    edited_sheet_names.add(sname)
                    entry: Dict[str, Any] = {
                        "sheet_name": sname,
                        "total_direct_edits": direct_edit_count,
                        "cascading_recalc_count": recalc_count,
                        "direct_edits": direct_edits,
                    }
                    if direct_edit_count > cap:
                        entry["truncated"] = True
                    if new_errors:
                        entry["new_excel_errors"] = new_errors
                    directly_edited_sheets.append(entry)
                elif recalc_count > 0 or new_errors:
                    c_entry: Dict[str, Any] = {
                        "sheet_name": sname,
                        "recalculated_cell_count": recalc_count,
                        "new_excel_error_count": len(new_errors),
                    }
                    if new_errors:
                        c_entry["new_excel_errors"] = new_errors
                    cascading_recalc_sheets.append(c_entry)
                else:
                    unchanged_sheets.append(sname)

            # Dependency graph for downstream impact visibility
            graph = build_dependency_graph(curr_snap)
            changed_sources = edited_sheet_names | set(added_sheets) | set(removed_sheets)
            downstream_impacted = [
                sname
                for sname in curr_snap.sheet_order
                if sname not in changed_sources
                and any(ref in changed_sources for ref in graph.sheet_edges.get(sname, []))
            ]

            audit_targets_set = (
                set(added_sheets) | edited_sheet_names | sheets_with_new_errors
            )
            recommended_sheets_to_audit = [
                s for s in curr_snap.sheet_order if s in audit_targets_set
            ]

            identical = (
                not added_sheets
                and not removed_sheets
                and total_direct_edits == 0
                and total_cascading_recalcs == 0
                and total_new_errors == 0
            )

            diff_out: Dict[str, Any] = {
                "status": "success",
                "mode": "frontier",
                "identical": identical,
                "baseline_file": base_snap.file_path,
                "current_file": curr_snap.file_path,
                "current_workbook_id": curr_snap.workbook_id,
                "cache_hits": {
                    "baseline": base_cache_hit,
                    "current": curr_cache_hit,
                },
                "baseline_hashes": {
                    "structure": base_snap.workbook_structure_hash,
                    "value": base_snap.workbook_value_hash,
                },
                "current_hashes": {
                    "structure": curr_snap.workbook_structure_hash,
                    "value": curr_snap.workbook_value_hash,
                },
                "summary": {
                    "added_sheets": len(added_sheets),
                    "removed_sheets": len(removed_sheets),
                    "directly_edited_sheets": len(directly_edited_sheets),
                    "cascading_recalc_sheets": len(cascading_recalc_sheets),
                    "unchanged_sheets": len(unchanged_sheets),
                    "total_direct_edits": total_direct_edits,
                    "total_cascading_recalcs": total_cascading_recalcs,
                    "total_new_excel_errors": total_new_errors,
                },
                "added_sheets": added_sheets,
                "removed_sheets": removed_sheets,
                "directly_edited_sheets": directly_edited_sheets,
                "cascading_recalc_sheets": cascading_recalc_sheets,
                "unchanged_sheets": unchanged_sheets,
                "recommended_sheets_to_audit": recommended_sheets_to_audit,
                "downstream_impacted_sheets": downstream_impacted,
            }
            if missing_diff_sheets:
                diff_out["missing_sheets"] = missing_diff_sheets
            return diff_out

        try:
            out = await asyncio.wait_for(
                asyncio.to_thread(_run_diff_sync),
                timeout=_FRONTIER_AUDIT_TIMEOUT_SEC,
            )
        except asyncio.TimeoutError as exc:
            abort_event.set()
            raise ValueError(
                f"Frontier diff timed out after {_FRONTIER_AUDIT_TIMEOUT_SEC:g}s; pass sheet_names to compare a subset of sheets."
            ) from exc
        finally:
            abort_event.set()
        return sanitize_for_json(out)
