"""
Cross-sheet formula dependency graph and precedent/dependent tracer for Frontier Mode.

Parses Excel A1 cell and range references across all worksheets in a WorkbookSnapshot,
building sheet-level edges, broken sheet references, and a cell/range index for
multi-hop precedent and dependent tracing.
"""

from __future__ import annotations

from bisect import bisect_left, bisect_right
from collections import deque
import re
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Set, Tuple

from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string

from frontier.snapshot_cache import SheetSnapshot, WorkbookSnapshot

# Matches quoted string literals (to ignore them) OR optional sheet prefix + A1 cell / A1:B2 range
_REF_TOKEN_RE = re.compile(
    r'"(?:""|[^"])*"|'
    r"(?<![A-Za-z0-9_.])"
    r"(?P<sheet>(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?"
    r"(?P<c1>\$?[A-Za-z]{1,3}\$?[1-9]\d*)"
    r"(?::(?P<c2>\$?[A-Za-z]{1,3}\$?[1-9]\d*))?"
    r"(?![A-Za-z0-9_.\(\[])",
    re.IGNORECASE,
)


def _strip_sheet_quotes(raw_sheet: str) -> str:
    s = raw_sheet[:-1].strip()  # drop trailing '!'
    if s.startswith("'") and s.endswith("'") and len(s) >= 2:
        s = s[1:-1].replace("''", "'")
    return s


def _parse_coord_rc(coord: str) -> Optional[Tuple[int, int, str]]:
    clean = coord.replace("$", "").upper()
    try:
        col_str, row_i = coordinate_from_string(clean)
        col_i = column_index_from_string(col_str)
    except Exception:
        return None
    if col_i > 16384 or row_i > 1048576:
        return None
    return row_i, col_i, clean


def extract_formula_refs(formula: str, default_sheet: str) -> List[Dict[str, Any]]:
    """Extract all A1 cell and range references from an Excel formula string."""
    refs: List[Dict[str, Any]] = []
    seen: Set[Tuple[str, str]] = set()

    for m in _REF_TOKEN_RE.finditer(formula):
        txt = m.group(0)
        if txt.startswith('"'):
            continue  # ignore string literals
        c1_raw = m.group("c1")
        c2_raw = m.group("c2")
        p1 = _parse_coord_rc(c1_raw)
        if p1 is None:
            continue
        r1, col1, clean1 = p1

        raw_sheet = m.group("sheet")
        target_sheet = _strip_sheet_quotes(raw_sheet) if raw_sheet else default_sheet

        if c2_raw:
            p2 = _parse_coord_rc(c2_raw)
            if p2 is None:
                continue
            r2, col2, clean2 = p2
            ref_str = f"{clean1}:{clean2}"
            key = (target_sheet, ref_str)
            if key in seen:
                continue
            seen.add(key)
            refs.append(
                {
                    "sheet": target_sheet,
                    "ref": ref_str,
                    "is_range": True,
                    "min_row": min(r1, r2),
                    "max_row": max(r1, r2),
                    "min_col": min(col1, col2),
                    "max_col": max(col1, col2),
                    "explicit_sheet": bool(raw_sheet),
                }
            )
        else:
            key = (target_sheet, clean1)
            if key in seen:
                continue
            seen.add(key)
            refs.append(
                {
                    "sheet": target_sheet,
                    "ref": clean1,
                    "is_range": False,
                    "row": r1,
                    "col": col1,
                    "explicit_sheet": bool(raw_sheet),
                }
            )
    return refs


_RANGE_ROW_BUCKET_SIZE = 64
_RANGE_MAX_BUCKETS = 20


@dataclass
class WorkbookDependencyGraph:
    """Cached dependency indices for a WorkbookSnapshot."""

    sheet_edges: Dict[str, List[str]] = field(default_factory=dict)
    broken_sheet_refs: List[Dict[str, Any]] = field(default_factory=list)
    self_circular_cells: List[Dict[str, Any]] = field(default_factory=list)
    precedents: Dict[Tuple[str, str], List[Dict[str, Any]]] = field(default_factory=dict)
    direct_dependents: Dict[Tuple[str, str], List[Tuple[str, str]]] = field(default_factory=dict)
    range_dependents: Dict[str, List[Tuple[int, int, int, int, str, str]]] = field(default_factory=dict)
    range_dependents_by_bucket: Dict[str, Dict[int, List[Tuple[int, int, int, int, str, str]]]] = field(
        default_factory=dict
    )
    range_dependents_wide: Dict[str, List[Tuple[int, int, int, int, str, str]]] = field(
        default_factory=dict
    )
    sheet_value_rows: Dict[str, Dict[int, List[int]]] = field(default_factory=dict)


def _get_sheet_value_rows(
    graph: WorkbookDependencyGraph, sh: SheetSnapshot
) -> Dict[int, List[int]]:
    """Lazily index populated value columns per row for fast range non-empty counts."""
    cached = graph.sheet_value_rows.get(sh.name)
    if cached is not None:
        return cached
    rows_map: Dict[int, List[int]] = {}
    for rr, cc in sh.values:
        rows_map.setdefault(rr, []).append(cc)
    for cols in rows_map.values():
        cols.sort()
    graph.sheet_value_rows[sh.name] = rows_map
    return rows_map


def _count_non_empty_in_range(
    graph: WorkbookDependencyGraph,
    sh: SheetSnapshot,
    min_row: int,
    max_row: int,
    min_col: int,
    max_col: int,
) -> int:
    """Count populated value cells in a rectangular range without full-sheet scans."""
    rows_map = _get_sheet_value_rows(graph, sh)
    if not rows_map:
        return 0
    count = 0
    if (max_row - min_row) <= len(rows_map):
        for rr in range(min_row, max_row + 1):
            cols = rows_map.get(rr)
            if cols:
                count += bisect_right(cols, max_col) - bisect_left(cols, min_col)
    else:
        for rr, cols in rows_map.items():
            if min_row <= rr <= max_row:
                count += bisect_right(cols, max_col) - bisect_left(cols, min_col)
    return count


def build_dependency_graph(snapshot: WorkbookSnapshot) -> WorkbookDependencyGraph:
    """Build (or return cached) dependency graph for all formulas in a WorkbookSnapshot."""
    if snapshot.graph_cache is not None:
        return snapshot.graph_cache

    valid_sheets = set(snapshot.sheets.keys())
    lower_sheet_map = {s.lower(): s for s in valid_sheets}

    sheet_edges_sets: Dict[str, Set[str]] = {s: set() for s in snapshot.sheet_order}
    broken_refs: List[Dict[str, Any]] = []
    self_circ: List[Dict[str, Any]] = []
    precedents: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}
    direct_deps: Dict[Tuple[str, str], List[Tuple[str, str]]] = {}
    range_deps: Dict[str, List[Tuple[int, int, int, int, str, str]]] = {
        s: [] for s in snapshot.sheet_order
    }
    range_deps_by_bucket: Dict[str, Dict[int, List[Tuple[int, int, int, int, str, str]]]] = {
        s: {} for s in snapshot.sheet_order
    }
    range_deps_wide: Dict[str, List[Tuple[int, int, int, int, str, str]]] = {
        s: [] for s in snapshot.sheet_order
    }

    for sname in snapshot.sheet_order:
        sh = snapshot.sheets[sname]
        for (r, c), formula in sh.formulas.items():
            src_cell = f"{get_column_letter(c)}{r}"
            refs = extract_formula_refs(formula, default_sheet=sname)
            if not refs:
                continue
            normalized_refs: List[Dict[str, Any]] = []
            for ref in refs:
                t_sheet = ref["sheet"]
                # Match case-insensitively to canonical sheet name when present
                if t_sheet not in valid_sheets:
                    canon = lower_sheet_map.get(t_sheet.lower())
                    if canon is not None:
                        t_sheet = canon
                        ref["sheet"] = canon
                    elif ref["explicit_sheet"] and "[" not in t_sheet:
                        broken_refs.append(
                            {
                                "sheet": sname,
                                "cell": src_cell,
                                "missing_sheet": t_sheet,
                                "formula": formula,
                            }
                        )
                        continue
                    else:
                        continue

                normalized_refs.append(ref)
                if t_sheet != sname:
                    sheet_edges_sets[sname].add(t_sheet)

                if ref["is_range"]:
                    min_r, max_r = ref["min_row"], ref["max_row"]
                    min_c, max_c = ref["min_col"], ref["max_col"]
                    if t_sheet == sname and min_r <= r <= max_r and min_c <= c <= max_c:
                        self_circ.append(
                            {"sheet": sname, "cell": src_cell, "formula": formula}
                        )
                    entry = (min_r, max_r, min_c, max_c, sname, src_cell)
                    range_deps[t_sheet].append(entry)
                    b_start = min_r // _RANGE_ROW_BUCKET_SIZE
                    b_end = max_r // _RANGE_ROW_BUCKET_SIZE
                    if (b_end - b_start) <= _RANGE_MAX_BUCKETS:
                        sheet_buckets = range_deps_by_bucket[t_sheet]
                        for b_idx in range(b_start, b_end + 1):
                            sheet_buckets.setdefault(b_idx, []).append(entry)
                    else:
                        range_deps_wide[t_sheet].append(entry)
                else:
                    if t_sheet == sname and ref["row"] == r and ref["col"] == c:
                        self_circ.append(
                            {"sheet": sname, "cell": src_cell, "formula": formula}
                        )
                    direct_deps.setdefault((t_sheet, ref["ref"]), []).append((sname, src_cell))

            if normalized_refs:
                precedents[(sname, src_cell)] = normalized_refs

    graph = WorkbookDependencyGraph(
        sheet_edges={s: sorted(edges) for s, edges in sheet_edges_sets.items() if edges},
        broken_sheet_refs=broken_refs,
        self_circular_cells=self_circ,
        precedents=precedents,
        direct_dependents=direct_deps,
        range_dependents=range_deps,
        range_dependents_by_bucket=range_deps_by_bucket,
        range_dependents_wide=range_deps_wide,
    )
    snapshot.graph_cache = graph
    return graph


def _row_label(sh: SheetSnapshot, row: int, col: int) -> Optional[str]:
    """Return the nearest non-empty text label to the left of (row, col) in Col A..C."""
    for lc in (1, 2, 3):
        if lc >= col:
            break
        v = sh.values.get((row, lc))
        if isinstance(v, str) and v.strip():
            return v.strip()[:80]
    return None


def _cell_info(snapshot: WorkbookSnapshot, sheet_name: str, cell_ref: str) -> Dict[str, Any]:
    sh = snapshot.sheets.get(sheet_name)
    parsed = _parse_coord_rc(cell_ref)
    out: Dict[str, Any] = {"sheet": sheet_name, "cell": cell_ref}
    if sh is None or parsed is None:
        return out
    r, c, _ = parsed
    lbl = _row_label(sh, r, c)
    if lbl:
        out["row_label"] = lbl
    if (r, c) in sh.values:
        out["value"] = sh.values[(r, c)]
    if (r, c) in sh.formulas:
        out["formula"] = sh.formulas[(r, c)]
    return out


def trace_cell_dependencies(
    snapshot: WorkbookSnapshot,
    sheet_name: str,
    cell: str,
    direction: str = "both",
    max_depth: int = 3,
    max_nodes: int = 150,
) -> Dict[str, Any]:
    """Trace multi-hop precedents and/or dependents for a target cell."""
    if sheet_name not in snapshot.sheets:
        # Case-insensitive fallback
        hit = next((s for s in snapshot.sheet_order if s.lower() == sheet_name.lower()), None)
        if hit is None:
            raise ValueError(
                f"Worksheet '{sheet_name}' not found. Available sheets: {snapshot.sheet_order}"
            )
        sheet_name = hit

    parsed = _parse_coord_rc(cell)
    if parsed is None:
        raise ValueError(f"Invalid cell coordinate '{cell}'. Expected A1 format (e.g. 'AU42').")
    _, _, clean_cell = parsed

    dir_norm = (direction or "both").strip().lower()
    if dir_norm not in ("both", "precedents", "dependents"):
        raise ValueError("direction must be 'both', 'precedents', or 'dependents'.")

    max_depth = max(1, min(int(max_depth), 8))
    max_nodes = max(10, min(int(max_nodes), 500))
    graph = build_dependency_graph(snapshot)

    root = _cell_info(snapshot, sheet_name, clean_cell)
    result: Dict[str, Any] = {
        "status": "success",
        "root": root,
        "direction": dir_norm,
        "max_depth": max_depth,
    }

    if dir_norm in ("both", "precedents"):
        visited: Set[Tuple[str, str]] = {(sheet_name, clean_cell)}
        edges_out: List[Dict[str, Any]] = []
        truncated = False
        frontier_q: deque[Tuple[str, str, int]] = deque([(sheet_name, clean_cell, 0)])

        while frontier_q and len(edges_out) < max_nodes:
            cur_s, cur_c, depth = frontier_q.popleft()
            if depth >= max_depth:
                continue
            for ref in graph.precedents.get((cur_s, cur_c), []):
                if len(edges_out) >= max_nodes:
                    truncated = True
                    break
                t_s = ref["sheet"]
                t_ref = ref["ref"]
                if ref["is_range"]:
                    sh = snapshot.sheets.get(t_s)
                    non_empty = (
                        _count_non_empty_in_range(
                            graph,
                            sh,
                            ref["min_row"],
                            ref["max_row"],
                            ref["min_col"],
                            ref["max_col"],
                        )
                        if sh is not None
                        else 0
                    )
                    edges_out.append(
                        {
                            "depth": depth + 1,
                            "from": f"{cur_s}!{cur_c}",
                            "to_sheet": t_s,
                            "to_ref": t_ref,
                            "is_range": True,
                            "non_empty_cells": non_empty,
                        }
                    )
                else:
                    info = _cell_info(snapshot, t_s, t_ref)
                    node = {
                        "depth": depth + 1,
                        "from": f"{cur_s}!{cur_c}",
                        "to_sheet": t_s,
                        "to_ref": t_ref,
                        "is_range": False,
                    }
                    if "row_label" in info:
                        node["row_label"] = info["row_label"]
                    if "value" in info:
                        node["value"] = info["value"]
                    if "formula" in info:
                        node["formula"] = info["formula"]
                    edges_out.append(node)
                    if (t_s, t_ref) not in visited:
                        visited.add((t_s, t_ref))
                        frontier_q.append((t_s, t_ref, depth + 1))

        result["precedents"] = edges_out
        if truncated:
            result["precedents_truncated"] = True

    if dir_norm in ("both", "dependents"):
        visited_d: Set[Tuple[str, str]] = {(sheet_name, clean_cell)}
        deps_out: List[Dict[str, Any]] = []
        truncated_d = False
        q_dep: deque[Tuple[str, str, int]] = deque([(sheet_name, clean_cell, 0)])

        while q_dep and len(deps_out) < max_nodes:
            cur_s, cur_c, depth = q_dep.popleft()
            if depth >= max_depth:
                continue
            cur_rc = _parse_coord_rc(cur_c)
            if cur_rc is None:
                continue
            cur_r, cur_col, _ = cur_rc

            # Direct cell dependents + row-bucketed range dependents covering (cur_r, cur_col)
            candidates: List[Tuple[str, str, str]] = [
                (ds, dc, "direct") for ds, dc in graph.direct_dependents.get((cur_s, cur_c), [])
            ]
            bucket_entries = graph.range_dependents_by_bucket.get(cur_s, {}).get(
                cur_r // _RANGE_ROW_BUCKET_SIZE, ()
            )
            wide_entries = graph.range_dependents_wide.get(cur_s, ())
            for range_list in (bucket_entries, wide_entries):
                for min_r, max_r, min_c, max_c, ds, dc in range_list:
                    if min_r <= cur_r <= max_r and min_c <= cur_col <= max_c:
                        candidates.append((ds, dc, "via_range"))

            seen_step: Set[Tuple[str, str]] = set()
            for ds, dc, via in candidates:
                if (ds, dc) in seen_step:
                    continue
                seen_step.add((ds, dc))
                if len(deps_out) >= max_nodes:
                    truncated_d = True
                    break
                info = _cell_info(snapshot, ds, dc)
                node = {
                    "depth": depth + 1,
                    "from": f"{cur_s}!{cur_c}",
                    "dependent_sheet": ds,
                    "dependent_cell": dc,
                    "via": via,
                }
                if "row_label" in info:
                    node["row_label"] = info["row_label"]
                if "value" in info:
                    node["value"] = info["value"]
                if "formula" in info:
                    node["formula"] = info["formula"]
                deps_out.append(node)
                if (ds, dc) not in visited_d:
                    visited_d.add((ds, dc))
                    q_dep.append((ds, dc, depth + 1))

        result["dependents"] = deps_out
        if truncated_d:
            result["dependents_truncated"] = True

    return result
