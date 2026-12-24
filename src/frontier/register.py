"""
Tool registration hook for isolated Frontier Mode (M365_MCP_MODE=frontier).

Registers 6 read-only Frontier Excel tools via the server's existing `_tool`
decorator so they inherit compact JSON serialization, MCP readOnlyHint annotations,
schema compaction, debug wire logging, and profile gating (active on ALL, EXCEL,
and EXCEL,COMPACT; skipped on non-Excel profiles like WORD,POWERPOINT).
"""

from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Union

from frontier.analyzer import FrontierExcelAnalyzer
from utils.config import DEFAULT_CONFIG

FRONTIER_TOOL_NAMES = (
    "excel_frontier_map",
    "excel_frontier_read_sheets",
    "excel_frontier_search",
    "excel_frontier_trace",
    "excel_frontier_audit",
    "excel_frontier_diff",
)

_PURE_READ_ONLY_FRONTIER_TOOLS = (
    "excel_frontier_map",
    "excel_frontier_search",
    "excel_frontier_trace",
    "excel_frontier_audit",
    "excel_frontier_diff",
)


def register_frontier_tools(
    tool_decorator: Callable[..., Callable[..., Any]],
    excel_controller: Any,
    applescript_bridge: Any,
    error_response_fn: Callable[[str, Exception], Dict[str, Any]],
    read_only_tools_set: Set[str],
) -> Dict[str, Callable[..., Any]]:
    """Register the 6 Frontier Excel tools and return a name->callable dict."""
    analyzer = FrontierExcelAnalyzer(excel_controller, applescript_bridge)
    read_only_tools_set.update(_PURE_READ_ONLY_FRONTIER_TOOLS)
    if not DEFAULT_CONFIG.get("enable_applescript", True):
        read_only_tools_set.add("excel_frontier_read_sheets")

    @tool_decorator(app="excel", compact=True)
    async def excel_frontier_map(
        file_path: Optional[str] = None,
        workbook_id: Optional[str] = None,
        include_dependency_graph: bool = True,
    ) -> Dict[str, Any]:
        """Frontier Mode: Instant 15-45 tab workbook TOC (dimensions, hidden state, formula/uncached counts, per-sheet structure/value hashes, header previews, and cross-sheet dependency graph; auto-compacts above 25 tabs)."""
        try:
            return await analyzer.map_workbook(
                file_path=file_path,
                workbook_id=workbook_id,
                include_dependency_graph=include_dependency_graph,
            )
        except Exception as exc:
            return error_response_fn("excel_frontier_map", exc)

    @tool_decorator(app="excel", compact=True)
    async def excel_frontier_read_sheets(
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
        """Frontier Mode: Read 1-5 wide sheets (up to 160 rows x 60 cols; optional row_range like '1:80' and col_range like 'A:AC') as coordinate-keyed sparse rows + sparse formula maps (optional include_comments=True for Notes & Threaded Comments, include_scenarios=True for Scenario Manager entries), with opt-in read-only live Excel fallback for uncached formulas."""
        try:
            return await analyzer.read_sheets(
                sheet_names=sheet_names,
                file_path=file_path,
                workbook_id=workbook_id,
                max_rows=max_rows,
                max_cols=max_cols,
                row_range=row_range,
                col_range=col_range,
                include_formulas=include_formulas,
                include_number_formats=include_number_formats,
                include_comments=include_comments,
                include_scenarios=include_scenarios,
                live_fallback=live_fallback,
            )
        except Exception as exc:
            return error_response_fn("excel_frontier_read_sheets", exc)

    @tool_decorator(app="excel", compact=True)
    async def excel_frontier_search(
        query: str,
        file_path: Optional[str] = None,
        workbook_id: Optional[str] = None,
        scope: str = "both",
        sheet_names: Optional[List[str]] = None,
        regex: bool = False,
        max_hits: int = 100,
    ) -> Dict[str, Any]:
        """Frontier Mode: Search values and/or formulas across all or selected tabs in <50ms (warm cache), returning exact cell coordinates with row label and column header context."""
        try:
            return await analyzer.search_workbook(
                query=query,
                file_path=file_path,
                workbook_id=workbook_id,
                scope=scope,
                sheet_names=sheet_names,
                regex=regex,
                max_hits=max_hits,
            )
        except Exception as exc:
            return error_response_fn("excel_frontier_search", exc)

    @tool_decorator(app="excel", compact=True)
    async def excel_frontier_trace(
        sheet_name: str,
        cell: str,
        file_path: Optional[str] = None,
        workbook_id: Optional[str] = None,
        direction: str = "both",
        max_depth: int = 3,
        max_nodes: int = 150,
    ) -> Dict[str, Any]:
        """Frontier Mode: Trace multi-hop cross-sheet precedents and/or dependents for a cell, summarizing range references cleanly."""
        try:
            return await analyzer.trace_dependencies(
                sheet_name=sheet_name,
                cell=cell,
                file_path=file_path,
                workbook_id=workbook_id,
                direction=direction,
                max_depth=max_depth,
                max_nodes=max_nodes,
            )
        except Exception as exc:
            return error_response_fn("excel_frontier_trace", exc)

    @tool_decorator(app="excel", compact=True)
    async def excel_frontier_audit(
        file_path: Optional[str] = None,
        workbook_id: Optional[str] = None,
        sheet_names: Optional[List[str]] = None,
        sheets: Optional[List[str]] = None,
        include_heuristics: bool = False,
        include_r1c1_inconsistencies: Optional[bool] = None,
        include_hardcode_checks: Optional[bool] = None,
        max_findings_per_category: int = 100,
    ) -> Dict[str, Any]:
        """Frontier Mode: Compact workbook audit returning summary, error_cells, broken_sheet_refs, self_circular_refs, external_links, and uncached_by_sheet by default. Filter tabs with sheets/sheet_names; pass include_heuristics=True for legacy r1c1_inconsistencies and suspicious_literals."""
        try:
            effective_sheets = sheet_names if sheet_names is not None else sheets
            return await analyzer.audit_workbook(
                file_path=file_path,
                workbook_id=workbook_id,
                sheet_names=effective_sheets,
                include_heuristics=include_heuristics,
                include_r1c1_inconsistencies=include_r1c1_inconsistencies,
                include_hardcode_checks=include_hardcode_checks,
                max_findings_per_category=max_findings_per_category,
            )
        except Exception as exc:
            return error_response_fn("excel_frontier_audit", exc)

    @tool_decorator(app="excel", compact=True)
    async def excel_frontier_diff(
        baseline_file_path: str,
        current_file_path: Optional[str] = None,
        current_workbook_id: Optional[str] = None,
        sheet_names: Optional[List[str]] = None,
        max_edits_per_sheet: int = 50,
    ) -> Dict[str, Any]:
        """Frontier Mode: Fast 1-call diff comparing a baseline workbook (such as a verified checkpoint) against the current workbook, separating direct user input/formula edits from cascading recalculation counts, flagging new Excel errors, skipping untouched tabs, and listing recommended_sheets_to_audit."""
        try:
            return await analyzer.diff_workbooks(
                baseline_file_path=baseline_file_path,
                current_file_path=current_file_path,
                current_workbook_id=current_workbook_id,
                sheet_names=sheet_names,
                max_edits_per_sheet=max_edits_per_sheet,
            )
        except Exception as exc:
            return error_response_fn("excel_frontier_diff", exc)

    return {
        "excel_frontier_map": excel_frontier_map,
        "excel_frontier_read_sheets": excel_frontier_read_sheets,
        "excel_frontier_search": excel_frontier_search,
        "excel_frontier_trace": excel_frontier_trace,
        "excel_frontier_audit": excel_frontier_audit,
        "excel_frontier_diff": excel_frontier_diff,
    }
