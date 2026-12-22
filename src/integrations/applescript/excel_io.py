"""Live Microsoft Excel range/cell read, batch read/write, display-value extraction, and formula guard."""

import asyncio
import os
import re
from typing import Any, Dict, List, Optional, Sequence, Tuple

from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries

from utils.logger import setup_logger
from utils.validators import (
    sanitize_excel_formula_quotes,
    sanitize_excel_write_value,
    sanitize_for_json,
    validate_cell_ref,
    validate_range_ref,
)

logger = setup_logger(__name__)
from integrations.applescript.base import (
    AppleScriptTimeoutError,
    _FS,
    _GS,
    _RS,
    _US,
)

_MAT_ROW = "\x1b"  # 2D matrix row separator inside range payloads
_MAT_COL = "\x1a"  # 2D matrix column separator inside range payloads
_STRIP_AS_SEPS_RE = re.compile(r"[\x1a-\x1f]")

_AS_RANGE_WRITE_HELPERS = """
        on col_index_to_letters(colNum)
            set n to colNum as integer
            set outStr to ""
            set alpha to "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
            repeat while n > 0
                set rem to ((n - 1) mod 26) + 1
                set outStr to (character rem of alpha) & outStr
                set n to (n - 1) div 26
            end repeat
            return outStr
        end col_index_to_letters

        on normalize_2d_grid(rawGrid)
            if rawGrid is missing value then
                return {{""}}
            end if
            if class of rawGrid is not list then
                return {{rawGrid}}
            end if
            if (count of rawGrid) is 0 then
                return {}
            end if
            if class of (item 1 of rawGrid) is not list then
                return {rawGrid}
            end if
            return rawGrid
        end normalize_2d_grid

        on parse_formula_matrix(encodedStr, colSep, rowSep)
            set prevD to AppleScript's text item delimiters
            set AppleScript's text item delimiters to rowSep
            set rowStrs to text items of encodedStr
            set AppleScript's text item delimiters to prevD
            set mat2d to {}
            repeat with rStr in rowStrs
                set AppleScript's text item delimiters to colSep
                set cItems to text items of (rStr as text)
                set AppleScript's text item delimiters to prevD
                set rowVals to {}
                repeat with cItem in cItems
                    set end of rowVals to (cItem as text)
                end repeat
                set end of mat2d to rowVals
            end repeat
            return mat2d
        end parse_formula_matrix

        on parse_typed_matrix(encodedStr, colSep, rowSep)
            set prevD to AppleScript's text item delimiters
            set AppleScript's text item delimiters to rowSep
            set rowStrs to text items of encodedStr
            set AppleScript's text item delimiters to prevD
            set mat2d to {}
            repeat with rStr in rowStrs
                set AppleScript's text item delimiters to colSep
                set cItems to text items of (rStr as text)
                set AppleScript's text item delimiters to prevD
                set rowVals to {}
                repeat with cItem in cItems
                    set entryStr to cItem as text
                    if (length of entryStr) >= 2 then
                        set tCh to character 1 of entryStr
                        if (length of entryStr) > 2 then
                            set rVal to text 3 thru -1 of entryStr
                        else
                            set rVal to ""
                        end if
                        if tCh is "N" then
                            set end of rowVals to ""
                        else if tCh is "B" then
                            set end of rowVals to (rVal is "true")
                        else if tCh is "D" then
                            set end of rowVals to (rVal as number)
                        else
                            set end of rowVals to rVal
                        end if
                    else
                        set end of rowVals to ""
                    end if
                end repeat
                set end of mat2d to rowVals
            end repeat
            return mat2d
        end parse_typed_matrix
"""

_AS_MATRIX_TO_TEXT_HANDLER = """
        on matrix_to_text(rawData, us, rs)
            if rawData is missing value then
                return ""
            end if
            if class of rawData is not list then
                return (rawData as text)
            end if
            if (count of rawData) is 0 then
                return ""
            end if
            if class of (item 1 of rawData) is not list then
                set matrixRows to {rawData}
            else
                set matrixRows to rawData
            end if
            set outRows to {}
            repeat with rowItem in matrixRows
                set rowList to contents of rowItem
                if class of rowList is not list then
                    set rowList to {rowList}
                end if
                set cellTexts to {}
                repeat with cellItem in rowList
                    set v to contents of cellItem
                    if v is missing value then
                        set end of cellTexts to ""
                    else
                        set end of cellTexts to (v as text)
                    end if
                end repeat
                set prevDelims to AppleScript's text item delimiters
                set AppleScript's text item delimiters to us
                set end of outRows to (cellTexts as text)
                set AppleScript's text item delimiters to prevDelims
            end repeat
            set prevDelims to AppleScript's text item delimiters
            set AppleScript's text item delimiters to rs
            set joined to outRows as text
            set AppleScript's text item delimiters to prevDelims
            return joined
        end matrix_to_text

        on hash_only_matrix_to_text(rawData, us, rs)
            if rawData is missing value then
                return ""
            end if
            if class of rawData is not list then
                set s to (rawData as text)
                if s starts with "#" then return s
                return ""
            end if
            if (count of rawData) is 0 then
                return ""
            end if
            if class of (item 1 of rawData) is not list then
                set matrixRows to {rawData}
            else
                set matrixRows to rawData
            end if
            set outRows to {}
            repeat with rowItem in matrixRows
                set rowList to contents of rowItem
                if class of rowList is not list then
                    set rowList to {rowList}
                end if
                set cellTexts to {}
                repeat with cellItem in rowList
                    set v to contents of cellItem
                    if v is missing value then
                        set end of cellTexts to ""
                    else
                        set s to (v as text)
                        if s starts with "#" then
                            set end of cellTexts to s
                        else
                            set end of cellTexts to ""
                        end if
                    end if
                end repeat
                set prevDelims to AppleScript's text item delimiters
                set AppleScript's text item delimiters to us
                set end of outRows to (cellTexts as text)
                set AppleScript's text item delimiters to prevDelims
            end repeat
            set prevDelims to AppleScript's text item delimiters
            set AppleScript's text item delimiters to rs
            set joined to outRows as text
            set AppleScript's text item delimiters to prevDelims
            return joined
        end hash_only_matrix_to_text
"""

class AppleScriptExcelIOMixin:
    """Live Microsoft Excel range/cell read, batch read/write, display-value extraction, and formula guard."""

    async def _restore_excel_interactive_state(
        self,
        *,
        restore_calculation: bool = True,
        calc_mode: str = "automatic",
        timeout: float = 3.0,
    ) -> bool:
        """Best-effort bounded restore of Excel UI/calculation flags after timeout or cancellation.

        Prevents Excel from remaining stranded with screen updating=false (black/blank screen)
        or calculation=manual if an osascript write subprocess was terminated mid-flight.
        Never launches Excel and never raises.
        """
        script = """
        on run argv
            set doCalcRestore to (item 1 of argv) is "true"
            set calcMode to item 2 of argv
            if application "Microsoft Excel" is not running then
                return "NOT_RUNNING"
            end if
            tell application "Microsoft Excel"
                if doCalcRestore then
                    try
                        if calcMode is "manual" then
                            set calculation to calculation manual
                        else if calcMode is "semiautomatic" then
                            set calculation to calculation semiautomatic
                        else
                            set calculation to calculation automatic
                        end if
                    end try
                end if
                try
                    set enable events to true
                end try
                try
                    set screen updating to true
                end try
                try
                    set display alerts to true
                end try
            end tell
            return "RESTORED"
        end run
        """
        try:
            raw = await self.execute_applescript(
                script,
                args=["true" if restore_calculation else "false", calc_mode or "automatic"],
                timeout=timeout,
            )
            return raw.strip() == "RESTORED"
        except Exception as exc:
            logger.warning(f"Best-effort Excel UI state restore did not complete: {exc}")
            return False

    async def _execute_live_excel_write(
        self,
        script: str,
        args: Sequence[str],
        *,
        timeout: float,
        restore_calculation: bool = True,
        calc_mode: str = "automatic",
        batch_progress: Optional[Dict[str, Any]] = None,
        partial_write_possible: bool = True,
        restore_timeout: float = 3.0,
    ) -> str:
        """Run a live Excel AppleScript and auto-restore Excel interactive state on timeout/cancel."""
        try:
            return await self.execute_applescript(script, args=args, timeout=timeout)
        except AppleScriptTimeoutError as exc:
            restored = await self._restore_excel_interactive_state(
                restore_calculation=restore_calculation,
                calc_mode=calc_mode,
                timeout=restore_timeout,
            )
            raise AppleScriptTimeoutError(
                str(exc),
                partial_write_possible=partial_write_possible,
                ui_state_restored=restored,
                batch_progress=batch_progress,
            ) from exc
        except asyncio.CancelledError:
            try:
                await asyncio.shield(
                    self._restore_excel_interactive_state(
                        restore_calculation=restore_calculation,
                        calc_mode=calc_mode,
                        timeout=min(2.0, restore_timeout),
                    )
                )
            except Exception as exc:
                logger.warning(f"Excel UI state restore after cancellation skipped: {exc}")
            raise

    @staticmethod
    def _process_live_display_strings(
        values: List[List[Any]],
        str_block: str,
        range_str: str,
        include_display_values: Any = "auto",
    ) -> Tuple[Optional[List[List[str]]], List[str]]:
        """Backfill Excel error tokens from `string value`, detect '###' clipped columns, and return formatted display strings.

        Token-efficient: in 'auto' mode, returns `display_values` only for compact ranges (<= 50 cells)
        where at least one cell's formatted display string differs meaningfully from its raw value.
        """
        if not str_block or not values:
            return None, []
        str_rows = [row.split(_US) for row in str_block.split(_RS)]

        # Parse top-left (col, row) for exact clipped cell coordinates
        start_col_idx, start_row_idx = 1, 1
        try:
            first_part = (range_str or "A1").split(":", 1)[0].strip().replace("$", "")
            m = re.match(r"^([A-Za-z]+)(\d+)$", first_part)
            if m:
                col_s, row_s = m.group(1).upper(), int(m.group(2))
                c_num = 0
                for ch in col_s:
                    c_num = c_num * 26 + (ord(ch) - ord("A") + 1)
                start_col_idx, start_row_idx = c_num, row_s
        except (ValueError, IndexError):
            pass

        def _col_to_letters(n: int) -> str:
            out = ""
            while n > 0:
                n, rem = divmod(n - 1, 26)
                out = chr(65 + rem) + out
            return out

        clipped_cells: List[str] = []
        has_meaningful_format_diff = False
        total_cells = sum(len(r) for r in values)

        for r_i, row in enumerate(values):
            if r_i >= len(str_rows):
                break
            srow = str_rows[r_i]
            for c_i, cell_val in enumerate(row):
                if c_i >= len(srow):
                    break
                sv = srow[c_i].strip()
                # Backfill Excel error tokens (#DIV/0!, #NUM!, #N/A, #VALUE!, #REF!, #NAME?)
                if (cell_val == "" or cell_val is None) and sv.startswith("#") and not set(sv) == {"#"}:
                    row[c_i] = sv
                # Detect Excel column-width overflow ('###' / '########')
                if len(sv) >= 3 and set(sv) == {"#"}:
                    if len(clipped_cells) < 10:
                        clipped_cells.append(f"{_col_to_letters(start_col_idx + c_i)}{start_row_idx + r_i}")
                # Check if formatted display string adds real formatting/scaling info over raw value
                raw_s = "" if cell_val is None else str(cell_val).strip()
                if sv and raw_s and sv != raw_s:
                    if any(ch in sv for ch in ("$", "€", "£", "¥", "%", ",", "(", "x")) or "E+" in raw_s or "E-" in raw_s:
                        has_meaningful_format_diff = True

        mode = include_display_values
        if isinstance(mode, bool):
            want_display = mode
        elif isinstance(mode, str) and mode.strip().lower() in ("true", "1", "yes", "always"):
            want_display = True
        elif isinstance(mode, str) and mode.strip().lower() in ("false", "0", "no", "never", "off"):
            want_display = False
        else:
            # 'auto' (default): attach formatted display strings on compact KPI/summary tables (<= 50 cells)
            want_display = total_cells <= 50 and (has_meaningful_format_diff or bool(clipped_cells))

        if want_display:
            cleaned_display: Optional[List[List[str]]] = [
                [re.sub(r"\s+", " ", str(cell).strip()) if str(cell).strip() else "" for cell in srow]
                for srow in str_rows
            ]
        else:
            cleaned_display = None

        return cleaned_display, clipped_cells

    @staticmethod
    def _trim_and_cap_live_grid(
        values: List[List[Any]],
        display_values: Optional[List[List[str]]],
        max_cells: int = 3000,
    ) -> Tuple[List[List[Any]], Optional[List[List[str]]], bool, int]:
        """Trim trailing all-empty rows/cols from live Excel reads and cap giant ranges to protect context."""
        if not values:
            return values, display_values, False, 0

        def _is_empty(v: Any) -> bool:
            return v is None or v == ""

        end_row = len(values)
        while end_row > 0 and all(_is_empty(v) for v in values[end_row - 1]):
            end_row -= 1
        trimmed = values[:end_row]
        if not trimmed:
            return [], (None if display_values is None else []), False, 0

        max_used_col = 0
        for row in trimmed:
            for idx in range(len(row) - 1, -1, -1):
                if not _is_empty(row[idx]):
                    if idx + 1 > max_used_col:
                        max_used_col = idx + 1
                    break
        if max_used_col == 0:
            return [], (None if display_values is None else []), False, 0

        trimmed = [row[:max_used_col] for row in trimmed]
        trimmed_disp = (
            [row[:max_used_col] for row in display_values[:end_row]]
            if display_values is not None
            else None
        )
        orig_rows = len(trimmed)
        truncated = False
        if orig_rows * max_used_col > max_cells:
            keep_rows = max(1, max_cells // max_used_col)
            trimmed = trimmed[:keep_rows]
            if trimmed_disp is not None:
                trimmed_disp = trimmed_disp[:keep_rows]
            truncated = True
        return trimmed, trimmed_disp, truncated, orig_rows

    async def read_live_excel_range(
        self,
        range_ref: str,
        sheet_name: Optional[str] = None,
        workbook_name: Optional[str] = None,
        include_formulas: bool = False,
        include_display_values: Any = "auto",
    ) -> Dict[str, Any]:
        """Read cell or range values (and optionally formulas & formatted display strings) from a live Excel workbook."""
        clean_ref = validate_range_ref(range_ref)
        script = """
        on run argv
            set wbTarget to item 1 of argv
            set shTarget to item 2 of argv
            set refStr to item 3 of argv
            set incFormulas to (item 4 of argv) is "true"
            set us to character id 31
            set rs to character id 30
            set gs to character id 29

            tell application "Microsoft Excel"
                if (count of workbooks) is 0 then
                    error "No open Excel workbooks"
                end if
                if wbTarget is "" then
                    set wb to active workbook
                else
                    set wb to workbook wbTarget
                end if
                if shTarget is "" then
                    set sh to active sheet of wb
                else
                    set sh to worksheet shTarget of wb
                end if
                set wbName to name of wb
                set shName to name of sh
                set rng to range refStr of sh
                set rawVals to value of rng
                set rawStrs to missing value
                try
                    set rawStrs to string value of rng
                end try
                set rawFmls to missing value
                if incFormulas then
                    set rawFmls to formula of rng
                end if
            end tell

            -- Normalize scalar / 1D list / 2D list outside Excel's tell block (fast & avoids sub-range indexing quirks)
            set valBlock to my matrix_to_text(rawVals, us, rs)
            set fmlBlock to ""
            if incFormulas then
                set fmlBlock to my matrix_to_text(rawFmls, us, rs)
            end if
            set strBlock to my matrix_to_text(rawStrs, us, rs)
            return wbName & us & shName & gs & valBlock & gs & fmlBlock & gs & strBlock
        end run
        """ + _AS_MATRIX_TO_TEXT_HANDLER
        raw = await self.execute_applescript(
            script,
            args=[
                workbook_name or "",
                sheet_name or "",
                clean_ref,
                "true" if include_formulas else "false",
            ],
            timeout=30.0,
        )
        sections = raw.split(_GS)
        header = sections[0].split(_US) if sections else ["", ""]
        val_block = sections[1] if len(sections) > 1 else ""
        fml_block = sections[2] if len(sections) > 2 else ""
        str_block = sections[3] if len(sections) > 3 else ""

        values = [row.split(_US) for row in val_block.split(_RS)] if val_block else []
        display_values, clipped_cells = self._process_live_display_strings(
            values, str_block, clean_ref, include_display_values=include_display_values
        )
        values, display_values, grid_truncated, orig_rows = self._trim_and_cap_live_grid(
            values, display_values, max_cells=3000
        )
        result: Dict[str, Any] = {
            "status": "success",
            "workbook_name": header[0],
            "sheet_name": header[1] if len(header) > 1 else "",
            "range": clean_ref,
            "rows": len(values),
            "columns": len(values[0]) if values else 0,
            "values": values,
        }
        if grid_truncated:
            result["truncated"] = True
            result["total_populated_rows"] = orig_rows
            result["pagination_hint"] = (
                f"Live range capped to {len(values)} of {orig_rows} populated rows to protect context. "
                "Request smaller targeted ranges (e.g. KPI summary or specific row slices)."
            )
        if display_values is not None:
            result["display_values"] = display_values
        if clipped_cells:
            result["clipped_cells"] = clipped_cells
            result["warning"] = (
                f"Column width clipping ('###') detected in live Excel at {', '.join(clipped_cells)}; "
                "widen columns via batch_format_workbook(auto_fit_columns=true) and re-save."
            )
        if include_formulas:
            result["formulas"] = self._extract_sparse_formulas(fml_block, clean_ref)
        return result

    @staticmethod
    def _extract_sparse_formulas(fml_block: str, range_ref: str) -> Dict[str, str]:
        """Extract only formula cells ('=...') from a serialized formula matrix into a sparse A1->formula map."""
        if not fml_block:
            return {}
        start_part = (range_ref or "A1").split(":")[0].replace("$", "").strip().upper()
        m = re.match(r"^([A-Z]+)([0-9]+)$", start_part)
        if m:
            col_letters, row_str = m.group(1), m.group(2)
            start_col = 0
            for ch in col_letters:
                start_col = start_col * 26 + (ord(ch) - ord("A") + 1)
            start_row = int(row_str)
        else:
            start_col, start_row = 1, 1

        def _idx_to_col(idx: int) -> str:
            out = ""
            while idx > 0:
                idx, rem = divmod(idx - 1, 26)
                out = chr(65 + rem) + out
            return out

        sparse: Dict[str, str] = {}
        for r_off, row_str_val in enumerate(fml_block.split(_RS)):
            for c_off, cell_val in enumerate(row_str_val.split(_US)):
                if cell_val.startswith("="):
                    coord = f"{_idx_to_col(start_col + c_off)}{start_row + r_off}"
                    sparse[coord] = cell_val
        return sparse

    @staticmethod
    def _sanitize_live_excel_formula(formula: str, sheet_names: Sequence[str]) -> str:
        """Auto-quote same-workbook sheet names with spaces and block non-existent sheet refs.

        Prevents live Microsoft Excel from popping up a modal 'Cannot find <Sheet>. Copy from:'
        file picker when a formula has an unquoted sheet name with spaces (e.g. `=Cash Flow!F15`)
        or references a sheet that does not exist in the open workbook.
        """
        if not formula or not formula.startswith("="):
            return formula

        formula = sanitize_excel_formula_quotes(formula)
        if "!" not in formula:
            return formula

        existing = list(sheet_names)
        existing_set = set(existing)
        sheets_needing_quotes = sorted(
            [
                name
                for name in existing
                if not re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", name)
                or re.match(r"^[A-Za-z]{1,3}[0-9]+$", name)
            ],
            key=len,
            reverse=True,
        )

        # Auto-quote unquoted same-workbook sheet names outside string literals and already-quoted refs
        if sheets_needing_quotes:
            token_re = re.compile(r'("(?:""|[^"])*"|\'(?:\'\'|[^\'])*\'!)')
            parts = token_re.split(formula)
            for idx in range(0, len(parts), 2):
                seg = parts[idx]
                if not seg or "!" not in seg:
                    continue
                for sname in sheets_needing_quotes:
                    escaped = sname.replace("'", "''")
                    pat = re.compile(r"(^|[=(,+\-*/:; &<>^])" + re.escape(sname) + r"!")
                    seg = pat.sub(rf"\1'{escaped}'!", seg)
                parts[idx] = seg
            formula = "".join(parts)

        # Guard against non-existent sheet references that would trigger Excel's modal file picker
        if existing:
            stripped = re.sub(r'"(?:""|[^"])*"', '""', formula)
            ref_re = re.compile(r"(?:'((?:''|[^'])+)'|([A-Za-z0-9_.\[\]]+))!")
            for match in ref_re.finditer(stripped):
                q, u = match.group(1), match.group(2)
                ref = q.replace("''", "'") if q is not None else u
                if not ref:
                    continue
                if "[" in ref or "]" in ref or ref not in existing_set:
                    raise ValueError(
                        f"Formula '{formula}' references unknown/external sheet '{ref}' "
                        f"(would trigger Excel's modal file picker). Available sheets: {existing}. "
                        "Use single quotes for sheet names with spaces, e.g. ='Cash Flow'!F15."
                    )

        return formula

    _warned_legacy_formula_guard: bool = False

    @classmethod
    def get_formula_guard_mode(cls, raw: Optional[str] = None) -> str:
        """Parse M365_MCP_FORMULA_GUARD (or legacy OFFICE_MCP_FORMULA_GUARD): 'literals_only' (default) | 'strict' | 'off'."""
        if raw is None:
            env_val = os.environ.get("M365_MCP_FORMULA_GUARD")
            if env_val is None or not env_val.strip():
                legacy = os.environ.get("OFFICE_MCP_FORMULA_GUARD")
                if legacy is not None and legacy.strip():
                    if not cls._warned_legacy_formula_guard:
                        logger.warning(
                            "OFFICE_MCP_FORMULA_GUARD is deprecated; rename it to M365_MCP_FORMULA_GUARD."
                        )
                        cls._warned_legacy_formula_guard = True
                    env_val = legacy
            val = (env_val or "literals_only").strip().lower()
        else:
            val = raw.strip().lower()
        if not val or val in ("literals_only", "literals", "literal", "default"):
            return "literals_only"
        if val in ("strict", "all", "on"):
            return "strict"
        if val in ("off", "false", "0", "no", "none", "disabled"):
            return "off"
        return "literals_only"

    @staticmethod
    def _formula_guard_response(mode: str, blocked: List[Dict[str, Any]]) -> Dict[str, Any]:
        return sanitize_for_json({
            "status": "confirmation_required",
            "awaiting_user_action": True,
            "guard_mode": mode,
            "blocked_count": len(blocked),
            "blocked_cells": blocked[:10],
            "instruction": (
                "HARD STOP and ask the user for approval before retrying with allow_formula_overwrite=true. "
                "Briefly explain what you want to change and why."
            ),
        })

    async def write_live_excel_cell(
        self,
        cell_ref: str,
        value: Any,
        sheet_name: Optional[str] = None,
        workbook_name: Optional[str] = None,
        is_formula: bool = False,
        number_format: Optional[str] = None,
        recalculate: bool = True,
        allow_formula_overwrite: bool = False,
    ) -> Dict[str, Any]:
        """Write a typed value or formula into a specific cell of a targeted live Excel workbook/sheet."""
        clean_cell = validate_cell_ref(cell_ref)
        guard_mode = "off" if allow_formula_overwrite else self.get_formula_guard_mode()

        # Determine explicit type tag so AppleScript preserves booleans, numbers, nulls, formulas, strings
        norm_val = (
            value
            if (is_formula or (isinstance(value, str) and value.startswith("=")))
            else sanitize_excel_write_value(value)
        )
        if norm_val is None:
            val_type = "null"
            val_str = ""
        elif is_formula or (isinstance(norm_val, str) and norm_val.startswith("=")):
            val_type = "formula"
            val_str = norm_val if str(norm_val).startswith("=") else f"={norm_val}"
            if "!" in val_str:
                try:
                    ws_info = await self.list_live_excel_worksheets(workbook_name=workbook_name)
                    val_str = self._sanitize_live_excel_formula(
                        val_str, ws_info.get("worksheets", [])
                    )
                except ValueError:
                    raise
                except Exception as exc:
                    logger.debug(f"Live Excel formula sheet precheck skipped: {exc}")
        elif isinstance(norm_val, bool):
            val_type = "bool"
            val_str = "true" if norm_val else "false"
        elif isinstance(norm_val, (int, float)):
            val_type = "number"
            val_str = str(norm_val)
        else:
            val_type = "string"
            val_str = str(norm_val)

        script = """
        on run argv
            set wbTarget to item 1 of argv
            set shTarget to item 2 of argv
            set cellRef to item 3 of argv
            set valType to item 4 of argv
            set valStr to item 5 of argv
            set numFmt to item 6 of argv
            set doCalc to (item 7 of argv) is "true"
            set guardMode to item 8 of argv
            set us to character id 31
            tell application "Microsoft Excel"
                if (count of workbooks) is 0 then
                    error "No open Excel workbooks"
                end if
                if wbTarget is "" then
                    set wb to active workbook
                else
                    set wb to workbook wbTarget
                end if
                if shTarget is "" then
                    set sh to active sheet of wb
                else
                    set sh to worksheet shTarget of wb
                end if
                set prevAlerts to display alerts
                set display alerts to false
                set prevEvents to true
                try
                    set prevEvents to enable events
                end try
                try
                    try
                        if screen updating is false then
                            set screen updating to true
                        end if
                    end try
                    try
                        set enable events to false
                    end try
                    set targetCell to range cellRef of sh
                    set fmlUpdated to 0
                    if guardMode is not "off" then
                        set existingFml to ""
                        try
                            set rawExisting to formula of targetCell
                            if rawExisting is not missing value then
                                set existingFml to rawExisting as text
                            end if
                        end try
                        if (length of existingFml) > 0 and (character 1 of existingFml is "=") then
                            if guardMode is "strict" or valType is not "formula" then
                                try
                                    set enable events to prevEvents
                                end try
                                set display alerts to prevAlerts
                                return "BLOCKED" & us & (name of wb) & us & (name of sh) & us & existingFml
                            else
                                set fmlUpdated to 1
                            end if
                        end if
                    end if
                    if valType is "null" then
                        clear contents targetCell
                    else if valType is "formula" then
                        set formula of targetCell to valStr
                    else if valType is "bool" then
                        if valStr is "true" then
                            set value of targetCell to true
                        else
                            set value of targetCell to false
                        end if
                    else if valType is "number" then
                        set value of targetCell to (valStr as number)
                    else
                        set value of targetCell to valStr
                    end if
                    if numFmt is not "" then
                        set number format of targetCell to numFmt
                    end if
                    if doCalc then
                        calculate
                    end if
                    set evalVal to value of targetCell
                    if evalVal is missing value then
                        set evalText to ""
                    else
                        set evalText to evalVal as text
                    end if
                    try
                        set enable events to prevEvents
                    end try
                    set display alerts to prevAlerts
                    return (name of wb) & us & (name of sh) & us & evalText & us & (fmlUpdated as text)
                on error errMsg number errNum
                    try
                        set enable events to prevEvents
                    end try
                    set display alerts to prevAlerts
                    error errMsg number errNum
                end try
            end tell
        end run
        """
        raw = await self._execute_live_excel_write(
            script,
            args=[
                workbook_name or "",
                sheet_name or "",
                clean_cell,
                val_type,
                val_str,
                number_format or "",
                "true" if recalculate else "false",
                guard_mode,
            ],
            timeout=20.0,
            restore_calculation=False,
        )
        parts = raw.split(_US)
        if parts and parts[0] == "BLOCKED":
            return self._formula_guard_response(
                guard_mode,
                [{
                    "sheet": parts[2] if len(parts) > 2 else (sheet_name or ""),
                    "cell": clean_cell,
                    "existing_formula": parts[3] if len(parts) > 3 else "",
                    "proposed_value": value,
                }],
            )
        out: Dict[str, Any] = {
            "status": "success",
            "workbook_name": parts[0] if parts else "",
            "sheet_name": parts[1] if len(parts) > 1 else "",
            "cell": clean_cell,
            "written_value": value,
            "evaluated_value": parts[2] if len(parts) > 2 else "",
            "number_format": number_format,
        }
        if len(parts) > 3 and parts[3] == "1":
            out["formulas_updated"] = 1
        return sanitize_for_json(out)

    async def write_live_excel_range(
        self,
        start_cell: str,
        data: List[List[Any]],
        sheet_name: Optional[str] = None,
        workbook_name: Optional[str] = None,
        number_format: Optional[str] = None,
        recalculate: bool = True,
        allow_formula_overwrite: bool = False,
    ) -> Dict[str, Any]:
        """Write a 2D array into a targeted live Excel workbook & worksheet."""
        if not data:
            raise ValueError("data must be a non-empty 2D list")
        clean_start = validate_cell_ref(start_cell)
        guard_mode = "off" if allow_formula_overwrite else self.get_formula_guard_mode()

        # If any cell contains a cross-sheet formula, fetch sheet names once to auto-quote & guard
        has_cross_sheet_formula = any(
            isinstance(v, str) and v.startswith("=") and "!" in v
            for row in data
            for v in row
        )
        live_sheets: List[str] = []
        if has_cross_sheet_formula:
            try:
                ws_info = await self.list_live_excel_worksheets(workbook_name=workbook_name)
                live_sheets = list(ws_info.get("worksheets", []))
            except Exception:
                live_sheets = []

        # Encode uniform 2D matrix rows with type tags: <type>:<value> separated by _US / _RS
        max_cols = max((len(row) for row in data), default=0)
        if max_cols == 0:
            raise ValueError("data must contain at least one non-empty row")
        start_col_idx, start_row_idx, _, _ = range_boundaries(clean_start)
        end_col_letter = get_column_letter(start_col_idx + max_cols - 1)
        end_row_idx = start_row_idx + len(data) - 1
        is_single_cell = len(data) == 1 and max_cols == 1
        target_range = clean_start if is_single_cell else f"{clean_start}:{end_col_letter}{end_row_idx}"

        encoded_rows: List[str] = []
        has_any_formula = False
        for row in data:
            encoded_cells: List[str] = []
            for c_pos in range(max_cols):
                raw_cell_val = row[c_pos] if c_pos < len(row) else None
                cell_val = (
                    raw_cell_val
                    if (isinstance(raw_cell_val, str) and raw_cell_val.startswith("="))
                    else sanitize_excel_write_value(raw_cell_val)
                )
                if cell_val is None:
                    encoded_cells.append("N:")
                elif isinstance(cell_val, bool):
                    encoded_cells.append(f"B:{'true' if cell_val else 'false'}")
                elif isinstance(cell_val, (int, float)):
                    encoded_cells.append(f"D:{cell_val}")
                elif isinstance(cell_val, str) and cell_val.startswith("="):
                    has_any_formula = True
                    safe_fml = (
                        self._sanitize_live_excel_formula(cell_val, live_sheets)
                        if "!" in cell_val and live_sheets
                        else cell_val
                    )
                    encoded_cells.append(f"F:{_STRIP_AS_SEPS_RE.sub('', safe_fml)}")
                else:
                    encoded_cells.append(f"S:{_STRIP_AS_SEPS_RE.sub('', str(cell_val))}")
            encoded_rows.append(_US.join(encoded_cells))
        payload = _RS.join(encoded_rows)
        number_format = _STRIP_AS_SEPS_RE.sub("", number_format) if number_format else number_format

        script = """
        on run argv
            set wbTarget to item 1 of argv
            set shTarget to item 2 of argv
            set rangeRef to item 3 of argv
            set payload to item 4 of argv
            set numFmt to item 5 of argv
            set doCalc to (item 6 of argv) is "true"
            set guardMode to item 7 of argv
            set startR to (item 8 of argv) as integer
            set startC to (item 9 of argv) as integer
            set useFormulaWrite to (item 10 of argv) is "true"
            set isSingleCell to (item 11 of argv) is "true"
            set us to character id 31
            set rs to character id 30
            set gs to character id 29

            set prevDelims to AppleScript's text item delimiters
            set AppleScript's text item delimiters to rs
            set rowList to text items of payload
            set AppleScript's text item delimiters to prevDelims

            tell application "Microsoft Excel"
                if (count of workbooks) is 0 then
                    error "No open Excel workbooks"
                end if
                if wbTarget is "" then
                    set wb to active workbook
                else
                    set wb to workbook wbTarget
                end if
                if shTarget is "" then
                    set sh to active sheet of wb
                else
                    set sh to worksheet shTarget of wb
                end if
                set actualSh to name of sh
                set targetRange to range rangeRef of sh

                set prevAlerts to display alerts
                set display alerts to false
                set prevEvents to true
                set prevCalc to calculation automatic
                try
                    set prevEvents to enable events
                end try
                try
                    set prevCalc to calculation
                end try
                try
                    try
                        if screen updating is false then
                            set screen updating to true
                        end if
                    end try
                    try
                        set enable events to false
                    end try
                    try
                        set calculation to calculation manual
                    end try

                    set fmlUpdated to 0
                    if guardMode is not "off" then
                        set blockedRows to {}
                        set rawGrid to missing value
                        try
                            set rawGrid to formula of targetRange
                        end try
                        set normGrid to my normalize_2d_grid(rawGrid)
                        set rIdx to 0
                        repeat with rStr in rowList
                            set rIdx to rIdx + 1
                            set AppleScript's text item delimiters to us
                            set cellList to text items of (rStr as text)
                            set AppleScript's text item delimiters to prevDelims
                            set gRow to {}
                            if rIdx <= (count of normGrid) then
                                set gRow to contents of (item rIdx of normGrid)
                            end if
                            set cIdx to 0
                            repeat with entry in cellList
                                set cIdx to cIdx + 1
                                set entryStr to entry as text
                                set tagChar to ""
                                set rawVal to ""
                                if (length of entryStr) >= 2 then
                                    set tagChar to character 1 of entryStr
                                    if (length of entryStr) > 2 then
                                        set rawVal to text 3 thru -1 of entryStr
                                    end if
                                end if
                                set existingFml to ""
                                if cIdx <= (count of gRow) then
                                    set gVal to contents of (item cIdx of gRow)
                                    if gVal is not missing value then
                                        try
                                            set existingFml to gVal as text
                                        end try
                                    end if
                                end if
                                if (length of existingFml) > 0 and (character 1 of existingFml is "=") then
                                    if guardMode is "strict" or tagChar is not "F" then
                                        set cellAddr to (my col_index_to_letters(startC + cIdx - 1)) & ((startR + rIdx - 1) as text)
                                        set end of blockedRows to (actualSh & us & cellAddr & us & existingFml & us & rawVal)
                                    else
                                        set fmlUpdated to fmlUpdated + 1
                                    end if
                                end if
                            end repeat
                        end repeat
                        if (count of blockedRows) > 0 then
                            try
                                set calculation to prevCalc
                            end try
                            try
                                set enable events to prevEvents
                            end try
                            set display alerts to prevAlerts
                            set AppleScript's text item delimiters to rs
                            set joinedBlocked to blockedRows as text
                            set AppleScript's text item delimiters to prevDelims
                            return "BLOCKED" & gs & joinedBlocked
                        end if
                    end if

                    if isSingleCell then
                        set entryStr to (item 1 of rowList) as text
                        if (length of entryStr) >= 2 then
                            set tagChar to character 1 of entryStr
                            if (length of entryStr) > 2 then
                                set rawVal to text 3 thru -1 of entryStr
                            else
                                set rawVal to ""
                            end if
                            if tagChar is "N" then
                                clear contents targetRange
                            else if tagChar is "B" then
                                set value of targetRange to (rawVal is "true")
                            else if tagChar is "D" then
                                set value of targetRange to (rawVal as number)
                            else if tagChar is "F" then
                                set formula of targetRange to rawVal
                            else
                                set value of targetRange to rawVal
                            end if
                        end if
                    else
                        set mat2d to my parse_typed_matrix(payload, us, rs)
                        if useFormulaWrite then
                            set formula of targetRange to mat2d
                        else
                            set value of targetRange to mat2d
                        end if
                    end if

                    if numFmt is not "" then
                        set number format of targetRange to numFmt
                    end if

                    try
                        set calculation to prevCalc
                    end try
                    if doCalc then
                        calculate
                    end if
                    try
                        set enable events to prevEvents
                    end try
                    set display alerts to prevAlerts
                    return (name of wb) & us & actualSh & us & (fmlUpdated as text)
                on error errMsg number errNum
                    try
                        set calculation to prevCalc
                    end try
                    try
                        set enable events to prevEvents
                    end try
                    set display alerts to prevAlerts
                    error errMsg number errNum
                end try
            end tell
        end run
        """ + _AS_RANGE_WRITE_HELPERS
        raw = await self._execute_live_excel_write(
            script,
            args=[
                workbook_name or "",
                sheet_name or "",
                target_range,
                payload,
                number_format or "",
                "true" if recalculate else "false",
                guard_mode,
                str(start_row_idx),
                str(start_col_idx),
                "true" if has_any_formula else "false",
                "true" if is_single_cell else "false",
            ],
            timeout=45.0,
        )
        if raw.startswith(f"BLOCKED{_GS}"):
            blocked_raw = raw.split(_GS, 1)[1]
            blocked_list: List[Dict[str, Any]] = []
            for row_s in blocked_raw.split(_RS):
                if not row_s:
                    continue
                p = row_s.split(_US)
                if len(p) >= 3:
                    blocked_list.append({
                        "sheet": p[0],
                        "cell": p[1],
                        "existing_formula": p[2],
                        "proposed_value": p[3] if len(p) > 3 else "",
                    })
            return self._formula_guard_response(guard_mode, blocked_list)
        parts = raw.split(_US)
        out: Dict[str, Any] = {
            "status": "success",
            "workbook_name": parts[0] if parts else "",
            "sheet_name": parts[1] if len(parts) > 1 else "",
            "start_cell": clean_start,
            "rows_written": len(data),
            "columns_written": max_cols,
        }
        if len(parts) > 2 and parts[2].isdigit() and int(parts[2]) > 0:
            out["formulas_updated"] = int(parts[2])
        return out

    async def batch_write_live_excel_cells(
        self,
        cells: Any,
        sheet_name: Optional[str] = None,
        workbook_name: Optional[str] = None,
        recalculate: bool = True,
        allow_formula_overwrite: bool = False,
    ) -> Dict[str, Any]:
        """Write multiple non-contiguous cells, formulas, or rectangular ranges in ONE osascript call and recalculate once.

        `cells` may be either:
          - A dict mapping cell/range ref to value: `{'G2': '=...', 'E42:AN42': '=E40+E29', 'G11': 'N/A'}`
          - A list of dicts: `[{'cell': 'G2', 'value': '=...', 'sheet_name': 'Income Statement', 'number_format': '0.0%'}, {'range': 'E42:AN42', 'value': '=E40+E29', 'sheet_name': 'Investment CF'}]`
        """
        _MAX_LIVE_RANGE_CELLS = 500

        def _hex_to_rgb_csv(raw_color: Any) -> Optional[str]:
            if raw_color is None:
                return None
            s = str(raw_color).strip()
            if not s:
                return None
            if s.lower() == "none":
                return "none"
            s = s.lstrip("#")
            if len(s) == 8:
                s = s[2:]
            if len(s) == 6 and all(ch in "0123456789abcdefABCDEF" for ch in s):
                return f"{int(s[0:2], 16)},{int(s[2:4], 16)},{int(s[4:6], 16)}"
            return None

        def _encode_live_style(spec: Dict[str, Any]) -> str:
            merged: Dict[str, Any] = {}
            for nk in ("style", "formatting"):
                if isinstance(spec.get(nk), dict):
                    merged.update(spec[nk])
            merged.update(spec)
            tokens: List[str] = []
            if "bold" in merged and merged["bold"] is not None:
                tokens.append(f"b={'1' if merged['bold'] else '0'}")
            if "italic" in merged and merged["italic"] is not None:
                tokens.append(f"i={'1' if merged['italic'] else '0'}")
            raw_fs = merged.get("font_size")
            if raw_fs is not None:
                tokens.append(f"fs={int(round(float(raw_fs)))}")
            raw_fn = merged.get("font_name") or merged.get("font_family")
            if raw_fn:
                clean_fn = str(raw_fn).replace(";", "").replace("=", "").strip()
                if clean_fn:
                    tokens.append(f"fn={clean_fn}")
            raw_fc = merged.get("font_color", merged.get("color"))
            fc_rgb = _hex_to_rgb_csv(raw_fc)
            if fc_rgb and fc_rgb != "none":
                tokens.append(f"fc={fc_rgb}")
            raw_bg = merged.get("bg_color", merged.get("fill_color", merged.get("background_color")))
            bg_rgb = _hex_to_rgb_csv(raw_bg)
            if bg_rgb:
                tokens.append(f"bg={bg_rgb}")
            raw_ha = merged.get(
                "horizontal",
                merged.get(
                    "horizontal_alignment",
                    merged.get("align", merged.get("h_align")),
                ),
            )
            if raw_ha is None and isinstance(merged.get("alignment"), str):
                raw_ha = merged["alignment"]
            if raw_ha:
                ha_low = str(raw_ha).strip().lower()
                if ha_low == "middle":
                    ha_low = "center"
                if ha_low in ("left", "center", "right", "justify", "general"):
                    tokens.append(f"ha={ha_low}")
            if any(k in merged for k in ("wrap_text", "wrap", "text_wrap")):
                raw_wr = merged.get("wrap_text", merged.get("wrap", merged.get("text_wrap")))
                if raw_wr is not None:
                    tokens.append(f"wr={'1' if raw_wr else '0'}")
            return ";".join(tokens)

        if isinstance(cells, str):
            raw_cells_str = cells.strip()
            if raw_cells_str.startswith("[") or raw_cells_str.startswith("{"):
                import json as _json
                try:
                    cells = _json.loads(raw_cells_str)
                except ValueError as exc:
                    raise ValueError(f"cells must be valid JSON list or dict: {exc}") from exc

        # Support a single spec dict like {'cell': 'A10', 'value': 'FIXED', 'sheet_name': 'Audit_Log'}
        if (
            isinstance(cells, dict)
            and "value" in cells
            and any(k in cells for k in ("cell", "cell_ref", "range", "range_ref", "cell_range"))
        ):
            cells = [cells]

        raw_specs: List[Dict[str, Any]] = []
        if isinstance(cells, dict):
            for cell_ref, val in cells.items():
                raw_specs.append({
                    "sheet_name": sheet_name or "",
                    "ref": str(cell_ref).strip(),
                    "value": val,
                    "number_format": "",
                    "is_formula": False,
                    "live_style": "",
                })
        elif isinstance(cells, list):
            for item in cells:
                if not isinstance(item, dict):
                    raise ValueError("Each item in cells list must be a dict with 'cell' (or 'range') and 'value'")
                raw_cell = item.get("range") or item.get("range_ref") or item.get("cell") or item.get("cell_ref")
                if not raw_cell:
                    raise ValueError("Each update must include 'cell' (e.g. 'G2') or 'range' (e.g. 'E42:AN42')")
                raw_specs.append({
                    "sheet_name": item.get("sheet_name") or sheet_name or "",
                    "ref": str(raw_cell).strip(),
                    "value": item.get("value"),
                    "number_format": str(item.get("number_format") or ""),
                    "is_formula": bool(item.get("is_formula", False)),
                    "live_style": _encode_live_style(item),
                })
        else:
            raise ValueError("cells must be a dict ({'G2': ...}) or non-empty list of dicts")

        if not raw_specs:
            raise ValueError("cells cannot be empty")

        # Sanitize any cross-sheet formulas once against the live workbook's sheet list
        has_cross_sheet = any(
            (sp["is_formula"] or (isinstance(sp["value"], str) and sp["value"].startswith("=")))
            and "!" in str(sp["value"] or "")
            for sp in raw_specs
        )
        live_sheets: List[str] = []
        if has_cross_sheet:
            try:
                ws_info = await self.list_live_excel_worksheets(workbook_name=workbook_name)
                live_sheets = list(ws_info.get("worksheets", []))
            except Exception:
                live_sheets = []

        # Build native single-cell and rectangular-range write ops (with openpyxl relative formula translation)
        normalized_ops: List[Dict[str, Any]] = []
        for group_idx, sp in enumerate(raw_specs):
            ref_str = sp["ref"]
            raw_val = sp["value"]
            is_fml = sp["is_formula"] or (isinstance(raw_val, str) and raw_val.startswith("="))
            if is_fml:
                base_fml = raw_val if str(raw_val).startswith("=") else f"={raw_val}"
                if "!" in base_fml and live_sheets:
                    base_fml = self._sanitize_live_excel_formula(base_fml, live_sheets)
            else:
                base_fml = ""

            style_str = _STRIP_AS_SEPS_RE.sub("", sp["live_style"]) if sp["live_style"] else ""
            num_fmt_str = _STRIP_AS_SEPS_RE.sub("", str(sp["number_format"]))
            sh_clean = _STRIP_AS_SEPS_RE.sub("", str(sp["sheet_name"]))
            style_count = len([t for t in style_str.split(";") if t]) if style_str else 0

            if ":" in ref_str:
                validated_rng = validate_range_ref(ref_str)
                min_c, min_r, max_c, max_r = range_boundaries(validated_rng)
                cell_count = (max_c - min_c + 1) * (max_r - min_r + 1)
                if cell_count > _MAX_LIVE_RANGE_CELLS:
                    raise ValueError(
                        f"Live range '{validated_rng}' spans {cell_count} cells (max {_MAX_LIVE_RANGE_CELLS}). "
                        "Use smaller ranges or file-level batch_write_ranges for bulk builds."
                    )
                first_cell = f"{get_column_letter(min_c)}{min_r}"
                last_cell = f"{get_column_letter(max_c)}{max_r}"
                if cell_count == 1:
                    val = base_fml if is_fml else sanitize_excel_write_value(raw_val)
                    if val is None:
                        vtype, vstr = "N", ""
                    elif is_fml:
                        vtype, vstr = "F", str(val)
                    elif isinstance(val, bool):
                        vtype, vstr = "B", ("true" if val else "false")
                    elif isinstance(val, (int, float)):
                        vtype, vstr = "D", str(val)
                    else:
                        vtype, vstr = "S", str(val)
                    vstr = _STRIP_AS_SEPS_RE.sub("", vstr)
                    row_fields = [sh_clean, first_cell, vtype, vstr, num_fmt_str]
                    if style_str:
                        row_fields.append(style_str)
                    normalized_ops.append({
                        "kind": "C",
                        "sheet_name": sh_clean,
                        "ref": first_cell,
                        "group_range": validated_rng,
                        "cell_count": 1,
                        "is_formula": is_fml,
                        "first_cell": first_cell,
                        "last_cell": first_cell,
                        "encoded_row": _US.join(row_fields),
                        "est_ipcs": 5 + (1 if num_fmt_str else 0) + style_count,
                    })
                else:
                    if is_fml:
                        translator = Translator(base_fml, origin=first_cell)
                        mat_rows: List[str] = []
                        for r in range(min_r, max_r + 1):
                            row_cells: List[str] = []
                            for c in range(min_c, max_c + 1):
                                target_ref = f"{get_column_letter(c)}{r}"
                                cell_fml = (
                                    base_fml
                                    if target_ref == first_cell
                                    else translator.translate_formula(target_ref)
                                )
                                row_cells.append(_STRIP_AS_SEPS_RE.sub("", str(cell_fml)))
                            mat_rows.append(_MAT_COL.join(row_cells))
                        vtype = "RF"
                        vstr = _MAT_ROW.join(mat_rows)
                    else:
                        val = sanitize_excel_write_value(raw_val)
                        if val is None:
                            vtype, vstr = "RN", ""
                        elif isinstance(val, bool):
                            vtype, vstr = "RB", ("true" if val else "false")
                        elif isinstance(val, (int, float)):
                            vtype, vstr = "RD", str(val)
                        else:
                            vtype, vstr = "RS", _STRIP_AS_SEPS_RE.sub("", str(val))
                    row_fields = [
                        sh_clean,
                        validated_rng,
                        vtype,
                        vstr,
                        num_fmt_str,
                        style_str,
                        first_cell,
                        last_cell,
                        str(min_r),
                        str(min_c),
                    ]
                    normalized_ops.append({
                        "kind": "R",
                        "sheet_name": sh_clean,
                        "ref": validated_rng,
                        "group_range": validated_rng,
                        "cell_count": cell_count,
                        "is_formula": is_fml,
                        "first_cell": first_cell,
                        "last_cell": last_cell,
                        "encoded_row": _US.join(row_fields),
                        "est_ipcs": 6 + (1 if num_fmt_str else 0) + style_count,
                    })
            else:
                validated_cell = validate_cell_ref(ref_str)
                val = base_fml if is_fml else sanitize_excel_write_value(raw_val)
                if val is None:
                    vtype, vstr = "N", ""
                elif is_fml:
                    vtype, vstr = "F", str(val)
                elif isinstance(val, bool):
                    vtype, vstr = "B", ("true" if val else "false")
                elif isinstance(val, (int, float)):
                    vtype, vstr = "D", str(val)
                else:
                    vtype, vstr = "S", str(val)
                vstr = _STRIP_AS_SEPS_RE.sub("", vstr)
                row_fields = [sh_clean, validated_cell, vtype, vstr, num_fmt_str]
                if style_str:
                    row_fields.append(style_str)
                normalized_ops.append({
                    "kind": "C",
                    "sheet_name": sh_clean,
                    "ref": validated_cell,
                    "group_range": None,
                    "cell_count": 1,
                    "is_formula": is_fml,
                    "first_cell": validated_cell,
                    "last_cell": validated_cell,
                    "encoded_row": _US.join(row_fields),
                    "est_ipcs": 5 + (1 if num_fmt_str else 0) + style_count,
                })

        guard_mode = "off" if allow_formula_overwrite else self.get_formula_guard_mode()
        script = """
        on run argv
            set wbTarget to item 1 of argv
            set payload to item 2 of argv
            set doCalc to (item 3 of argv) is "true"
            set guardMode to item 4 of argv
            set execMode to "full"
            if (count of argv) >= 5 then
                set execMode to item 5 of argv
            end if
            set us to character id 31
            set rs to character id 30
            set gs to character id 29
            set escSep to character id 27
            set subSep to character id 26

            set prevDelims to AppleScript's text item delimiters
            set AppleScript's text item delimiters to rs
            set rowList to text items of payload
            set AppleScript's text item delimiters to prevDelims

            set targetRefs to {}
            set shCacheKeys to {}
            set shCacheObjs to {}
            set shCacheNames to {}
            tell application "Microsoft Excel"
                if (count of workbooks) is 0 then
                    error "No open Excel workbooks"
                end if
                if wbTarget is "" then
                    set wb to active workbook
                else
                    set wb to workbook wbTarget
                end if
                set wbName to name of wb
                set manageState to (execMode is "full")
                set prevAlerts to true
                set prevEvents to true
                set prevCalc to calculation automatic
                if manageState then
                    set prevAlerts to display alerts
                    set display alerts to false
                    try
                        set prevEvents to enable events
                    end try
                    try
                        set prevCalc to calculation
                    end try
                end if
                try
                    if manageState then
                        try
                            if screen updating is false then
                                set screen updating to true
                            end if
                        end try
                        try
                            set enable events to false
                        end try
                        try
                            set calculation to calculation manual
                        end try
                    end if
                    set fmlUpdated to 0
                    if guardMode is not "off" and execMode is not "write_chunk" then
                        set blockedRows to {}
                        repeat with rStr in rowList
                            set AppleScript's text item delimiters to us
                            set parts to text items of (rStr as text)
                            set AppleScript's text item delimiters to prevDelims
                            if (count of parts) >= 5 then
                                set shName to item 1 of parts
                                set cellRef to item 2 of parts
                                set tagChar to item 3 of parts
                                set rawVal to item 4 of parts
                                set foundIdx to 0
                                repeat with ci from 1 to (count of shCacheKeys)
                                    if (item ci of shCacheKeys) is shName then
                                        set foundIdx to ci
                                        exit repeat
                                    end if
                                end repeat
                                if foundIdx > 0 then
                                    set sh to item foundIdx of shCacheObjs
                                    set actualSh to item foundIdx of shCacheNames
                                else
                                    if shName is "" then
                                        set sh to active sheet of wb
                                    else
                                        set sh to worksheet shName of wb
                                    end if
                                    set actualSh to name of sh
                                    set end of shCacheKeys to shName
                                    set end of shCacheObjs to sh
                                    set end of shCacheNames to actualSh
                                end if
                                set targetCell to range cellRef of sh
                                if (length of tagChar) is 2 and (character 1 of tagChar is "R") then
                                    set rawGrid to missing value
                                    try
                                        set rawGrid to formula of targetCell
                                    end try
                                    set normGrid to my normalize_2d_grid(rawGrid)
                                    set startR to (item 9 of parts) as integer
                                    set startC to (item 10 of parts) as integer
                                    set propMat to missing value
                                    set rNum to 0
                                    repeat with gRow in normGrid
                                        set rNum to rNum + 1
                                        set cNum to 0
                                        repeat with gCell in (contents of gRow)
                                            set cNum to cNum + 1
                                            set existingFml to ""
                                            set gVal to contents of gCell
                                            if gVal is not missing value then
                                                try
                                                    set existingFml to gVal as text
                                                end try
                                            end if
                                            if (length of existingFml) > 0 and (character 1 of existingFml is "=") then
                                                if guardMode is "strict" or tagChar is not "RF" then
                                                    set blkAddr to (my col_index_to_letters(startC + cNum - 1)) & ((startR + rNum - 1) as text)
                                                    set propVal to rawVal
                                                    if tagChar is "RF" then
                                                        if propMat is missing value then
                                                            set propMat to my parse_formula_matrix(rawVal, subSep, escSep)
                                                        end if
                                                        try
                                                            set propVal to item cNum of (item rNum of propMat)
                                                        on error
                                                            set propVal to cellRef
                                                        end try
                                                    end if
                                                    set end of blockedRows to (actualSh & us & blkAddr & us & existingFml & us & propVal)
                                                else
                                                    set fmlUpdated to fmlUpdated + 1
                                                end if
                                            end if
                                        end repeat
                                    end repeat
                                else
                                    set existingFml to ""
                                    try
                                        set rawEx to formula of targetCell
                                        if rawEx is not missing value then
                                            set existingFml to rawEx as text
                                        end if
                                    end try
                                    if (length of existingFml) > 0 and (character 1 of existingFml is "=") then
                                        if guardMode is "strict" or tagChar is not "F" then
                                            set end of blockedRows to (actualSh & us & cellRef & us & existingFml & us & rawVal)
                                        else
                                            set fmlUpdated to fmlUpdated + 1
                                        end if
                                    end if
                                end if
                            end if
                        end repeat
                        if (count of blockedRows) > 0 then
                            if manageState then
                                try
                                    set calculation to prevCalc
                                end try
                                try
                                    set enable events to prevEvents
                                end try
                                set display alerts to prevAlerts
                            end if
                            set AppleScript's text item delimiters to rs
                            set joinedBlocked to blockedRows as text
                            set AppleScript's text item delimiters to prevDelims
                            return "BLOCKED" & gs & joinedBlocked
                        end if
                    end if

                    if execMode is "guard_only" then
                        return "GUARD_OK" & gs & (fmlUpdated as text)
                    end if

                    repeat with rStr in rowList
                        set AppleScript's text item delimiters to us
                        set parts to text items of (rStr as text)
                        set AppleScript's text item delimiters to prevDelims
                        if (count of parts) >= 5 then
                            set shName to item 1 of parts
                            set cellRef to item 2 of parts
                            set tagChar to item 3 of parts
                            set rawVal to item 4 of parts
                            set numFmt to item 5 of parts
                            set foundIdx to 0
                            repeat with ci from 1 to (count of shCacheKeys)
                                if (item ci of shCacheKeys) is shName then
                                    set foundIdx to ci
                                    exit repeat
                                end if
                            end repeat
                            if foundIdx > 0 then
                                set sh to item foundIdx of shCacheObjs
                                set actualSh to item foundIdx of shCacheNames
                            else
                                if shName is "" then
                                    set sh to active sheet of wb
                                else
                                    set sh to worksheet shName of wb
                                end if
                                set actualSh to name of sh
                                set end of shCacheKeys to shName
                                set end of shCacheObjs to sh
                                set end of shCacheNames to actualSh
                            end if
                            set targetCell to range cellRef of sh
                            if tagChar is "RN" then
                                clear contents targetCell
                            else if tagChar is "RF" then
                                set mat2d to my parse_formula_matrix(rawVal, subSep, escSep)
                                set formula of targetCell to mat2d
                            else if tagChar is "RB" then
                                if rawVal is "true" then
                                    set value of targetCell to true
                                else
                                    set value of targetCell to false
                                end if
                            else if tagChar is "RD" then
                                set value of targetCell to (rawVal as number)
                            else if tagChar is "RS" then
                                set value of targetCell to rawVal
                            else if tagChar is "N" then
                                clear contents targetCell
                            else if tagChar is "F" then
                                set formula of targetCell to rawVal
                            else if tagChar is "B" then
                                if rawVal is "true" then
                                    set value of targetCell to true
                                else
                                    set value of targetCell to false
                                end if
                            else if tagChar is "D" then
                                set value of targetCell to (rawVal as number)
                            else
                                set value of targetCell to rawVal
                            end if
                            if numFmt is not "" then
                                set number format of targetCell to numFmt
                            end if
                            if (count of parts) >= 6 then
                                set styleSpec to item 6 of parts
                                if styleSpec is not "" then
                                    set AppleScript's text item delimiters to ";"
                                    set styleTokens to text items of styleSpec
                                    set AppleScript's text item delimiters to prevDelims
                                    repeat with sTok in styleTokens
                                        set AppleScript's text item delimiters to "="
                                        set kv to text items of (sTok as text)
                                        set AppleScript's text item delimiters to prevDelims
                                        if (count of kv) is 2 then
                                            set sk to item 1 of kv
                                            set sv to item 2 of kv
                                            try
                                                if sk is "b" then
                                                    set bold of font object of targetCell to (sv is "1")
                                                else if sk is "i" then
                                                    set italic of font object of targetCell to (sv is "1")
                                                else if sk is "fs" then
                                                    set font size of font object of targetCell to (sv as integer)
                                                else if sk is "fn" then
                                                    set name of font object of targetCell to sv
                                                else if sk is "fc" then
                                                    set AppleScript's text item delimiters to ","
                                                    set rgbP to text items of sv
                                                    set AppleScript's text item delimiters to prevDelims
                                                    if (count of rgbP) is 3 then
                                                        set color of font object of targetCell to {(item 1 of rgbP) as integer, (item 2 of rgbP) as integer, (item 3 of rgbP) as integer}
                                                    end if
                                                else if sk is "bg" then
                                                    if sv is "none" then
                                                        set color index of interior object of targetCell to color index none
                                                    else
                                                        set AppleScript's text item delimiters to ","
                                                        set rgbB to text items of sv
                                                        set AppleScript's text item delimiters to prevDelims
                                                        if (count of rgbB) is 3 then
                                                            set color of interior object of targetCell to {(item 1 of rgbB) as integer, (item 2 of rgbB) as integer, (item 3 of rgbB) as integer}
                                                        end if
                                                    end if
                                                else if sk is "ha" then
                                                    if sv is "left" then
                                                        set horizontal alignment of targetCell to horizontal align left
                                                    else if sv is "center" then
                                                        set horizontal alignment of targetCell to horizontal align center
                                                    else if sv is "right" then
                                                        set horizontal alignment of targetCell to horizontal align right
                                                    else if sv is "justify" then
                                                        set horizontal alignment of targetCell to horizontal align justify
                                                    else if sv is "general" then
                                                        set horizontal alignment of targetCell to horizontal align general
                                                    end if
                                                else if sk is "wr" then
                                                    set wrap text of targetCell to (sv is "1")
                                                end if
                                            end try
                                        end if
                                    end repeat
                                end if
                            end if
                            if (length of tagChar) is 2 and (character 1 of tagChar is "R") then
                                set firstRef to item 7 of parts
                                set lastRef to item 8 of parts
                                set end of targetRefs to {"R", actualSh, cellRef, range firstRef of sh, range lastRef of sh}
                            else
                                set end of targetRefs to {"C", actualSh, cellRef, targetCell, missing value}
                            end if
                        end if
                    end repeat

                    if manageState then
                        try
                            set calculation to prevCalc
                        end try
                        if doCalc then
                            calculate
                        end if
                    end if

                    set outRows to {}
                    repeat with entry in targetRefs
                        set recKind to item 1 of entry
                        set actualSh to item 2 of entry
                        set cellRef to item 3 of entry
                        if recKind is "R" then
                            set fVal to value of (item 4 of entry)
                            if fVal is missing value then
                                set fText to ""
                            else
                                set fText to fVal as text
                            end if
                            set lVal to value of (item 5 of entry)
                            if lVal is missing value then
                                set lText to ""
                            else
                                set lText to lVal as text
                            end if
                            set end of outRows to (actualSh & us & cellRef & us & fText & us & lText)
                        else
                            set cObj to item 4 of entry
                            set evalVal to value of cObj
                            if evalVal is missing value then
                                set evalText to ""
                            else
                                set evalText to evalVal as text
                            end if
                            set end of outRows to (actualSh & us & cellRef & us & evalText)
                        end if
                    end repeat

                    if manageState then
                        try
                            set enable events to prevEvents
                        end try
                        set display alerts to prevAlerts
                    end if
                on error errMsg number errNum
                    if manageState then
                        try
                            set calculation to prevCalc
                        end try
                        try
                            set enable events to prevEvents
                        end try
                        set display alerts to prevAlerts
                    end if
                    error errMsg number errNum
                end try
            end tell

            set AppleScript's text item delimiters to rs
            set joinedRows to outRows as text
            set AppleScript's text item delimiters to prevDelims
            return wbName & gs & joinedRows & gs & (fmlUpdated as text)
        end run
        """ + _AS_RANGE_WRITE_HELPERS

        def _parse_blocked(raw_resp: str) -> Dict[str, Any]:
            blocked_raw = raw_resp.split(_GS, 1)[1]
            blocked_list: List[Dict[str, Any]] = []
            for row_s in blocked_raw.split(_RS):
                if not row_s:
                    continue
                p = row_s.split(_US)
                if len(p) >= 3:
                    blocked_list.append({
                        "sheet": p[0],
                        "cell": p[1],
                        "existing_formula": p[2],
                        "proposed_value": p[3] if len(p) > 3 else "",
                    })
            return self._formula_guard_response(guard_mode, blocked_list)

        def _parse_chunk_rows(
            rows_raw: str,
            chunk_ops: List[Dict[str, Any]],
            results_acc: List[Dict[str, Any]],
        ) -> int:
            written = 0
            if not rows_raw:
                return 0
            parsed_rows = [r for r in rows_raw.split(_RS) if r]
            for idx, row in enumerate(parsed_rows):
                parts = row.split(_US)
                if len(parts) < 3:
                    continue
                meta = chunk_ops[idx] if idx < len(chunk_ops) else None
                grp_rng = meta.get("group_range") if meta else None
                cell_cnt = int(meta["cell_count"]) if meta else 1
                if grp_rng and len(parts) >= 4:
                    written += cell_cnt
                    results_acc.append({
                        "sheet_name": parts[0],
                        "range": grp_rng,
                        "cells_updated": cell_cnt,
                        "first_cell_value": parts[2],
                        "last_cell_value": parts[3],
                    })
                elif grp_rng:
                    written += cell_cnt
                    results_acc.append({
                        "sheet_name": parts[0],
                        "range": grp_rng,
                        "cells_updated": cell_cnt,
                        "first_cell_value": parts[2],
                        "last_cell_value": parts[2],
                    })
                else:
                    written += 1
                    results_acc.append({
                        "sheet_name": parts[0],
                        "cell": parts[1],
                        "evaluated_value": parts[2],
                    })
            return written

        _MAX_IPCS_SINGLE_CALL = 220
        _CHUNK_IPC_BUDGET = 180
        total_est_ipcs = sum(op["est_ipcs"] for op in normalized_ops)

        if total_est_ipcs <= _MAX_IPCS_SINGLE_CALL or len(normalized_ops) <= 1:
            payload = _RS.join(op["encoded_row"] for op in normalized_ops)
            raw = await self._execute_live_excel_write(
                script,
                args=[workbook_name or "", payload, "true" if recalculate else "false", guard_mode],
                timeout=45.0,
            )
            if raw.startswith(f"BLOCKED{_GS}"):
                return _parse_blocked(raw)
            sections = raw.split(_GS)
            wb_name = sections[0] if sections else (workbook_name or "")
            rows_raw = sections[1] if len(sections) > 1 else ""
            fml_updated_str = sections[2] if len(sections) > 2 else "0"
            results: List[Dict[str, Any]] = []
            total_cells_written = _parse_chunk_rows(rows_raw, normalized_ops, results)
            out: Dict[str, Any] = {
                "status": "success",
                "workbook_name": wb_name,
                "cells_written": total_cells_written,
                "recalculated": recalculate,
                "results": results,
            }
            if fml_updated_str.isdigit() and int(fml_updated_str) > 0:
                out["formulas_updated"] = int(fml_updated_str)
            return sanitize_for_json(out)

        # High-IPC batch: split into bounded chunks with atomic guard pre-check and guaranteed UI restore
        chunks: List[List[Dict[str, Any]]] = []
        cur_chunk: List[Dict[str, Any]] = []
        cur_ipcs = 0
        for op in normalized_ops:
            op_cost = op["est_ipcs"]
            if cur_chunk and (cur_ipcs + op_cost > _CHUNK_IPC_BUDGET):
                chunks.append(cur_chunk)
                cur_chunk = []
                cur_ipcs = 0
            cur_chunk.append(op)
            cur_ipcs += op_cost
        if cur_chunk:
            chunks.append(cur_chunk)

        total_fml_updated = 0
        if guard_mode != "off":
            for chunk in chunks:
                g_payload = _RS.join(op["encoded_row"] for op in chunk)
                g_raw = await self.execute_applescript(
                    script,
                    args=[workbook_name or "", g_payload, "false", guard_mode, "guard_only"],
                    timeout=30.0,
                )
                if g_raw.startswith(f"BLOCKED{_GS}"):
                    return _parse_blocked(g_raw)
                g_secs = g_raw.split(_GS)
                if len(g_secs) > 1 and g_secs[1].isdigit():
                    total_fml_updated += int(g_secs[1])

        begin_script = """
        on run argv
            set wbTarget to item 1 of argv
            tell application "Microsoft Excel"
                if (count of workbooks) is 0 then
                    error "No open Excel workbooks"
                end if
                if wbTarget is "" then
                    set wb to active workbook
                else
                    set wb to workbook wbTarget
                end if
                set calcName to "automatic"
                try
                    set cMode to calculation
                    if cMode is calculation manual then
                        set calcName to "manual"
                    else if cMode is calculation semiautomatic then
                        set calcName to "semiautomatic"
                    end if
                end try
                try
                    set display alerts to false
                end try
                try
                    if screen updating is false then
                        set screen updating to true
                    end if
                end try
                try
                    set enable events to false
                end try
                try
                    set calculation to calculation manual
                end try
                return (name of wb) & (character id 31) & calcName
            end tell
        end run
        """
        end_script = """
        on run argv
            set wbTarget to item 1 of argv
            set calcMode to item 2 of argv
            set doCalc to (item 3 of argv) is "true"
            set refreshPayload to item 4 of argv
            set us to character id 31
            set rs to character id 30
            set prevDelims to AppleScript's text item delimiters
            set outRows to {}
            tell application "Microsoft Excel"
                try
                    if calcMode is "manual" then
                        set calculation to calculation manual
                    else if calcMode is "semiautomatic" then
                        set calculation to calculation semiautomatic
                    else
                        set calculation to calculation automatic
                    end if
                end try
                if doCalc then
                    try
                        calculate
                    end try
                end if
                if refreshPayload is not "" and (count of workbooks) > 0 then
                    try
                        if wbTarget is "" then
                            set wb to active workbook
                        else
                            set wb to workbook wbTarget
                        end if
                        set AppleScript's text item delimiters to rs
                        set rItems to text items of refreshPayload
                        set AppleScript's text item delimiters to prevDelims
                        repeat with rLine in rItems
                            set AppleScript's text item delimiters to us
                            set p to text items of (rLine as text)
                            set AppleScript's text item delimiters to prevDelims
                            if (count of p) >= 4 then
                                set rIdx to item 1 of p
                                set shName to item 2 of p
                                set fRef to item 3 of p
                                set lRef to item 4 of p
                                if shName is "" then
                                    set sh to active sheet of wb
                                else
                                    set sh to worksheet shName of wb
                                end if
                                set fVal to value of (range fRef of sh)
                                if fVal is missing value then
                                    set fText to ""
                                else
                                    set fText to fVal as text
                                end if
                                if lRef is not "" then
                                    set lVal to value of (range lRef of sh)
                                    if lVal is missing value then
                                        set lText to ""
                                    else
                                        set lText to lVal as text
                                    end if
                                    set end of outRows to (rIdx & us & fText & us & lText)
                                else
                                    set end of outRows to (rIdx & us & fText)
                                end if
                            end if
                        end repeat
                    end try
                end if
                try
                    set enable events to true
                end try
                try
                    set screen updating to true
                end try
                try
                    set display alerts to true
                end try
            end tell
            set AppleScript's text item delimiters to rs
            set joined to outRows as text
            set AppleScript's text item delimiters to prevDelims
            return joined
        end run
        """

        begin_raw = await self._execute_live_excel_write(
            begin_script,
            args=[workbook_name or ""],
            timeout=15.0,
        )
        b_parts = begin_raw.split(_US)
        wb_name = b_parts[0] if b_parts else (workbook_name or "")
        prev_calc = b_parts[1] if len(b_parts) > 1 and b_parts[1] else "automatic"

        results = []
        total_cells_written = 0
        all_succeeded = False
        try:
            for c_idx, chunk in enumerate(chunks):
                c_payload = _RS.join(op["encoded_row"] for op in chunk)
                c_raw = await self._execute_live_excel_write(
                    script,
                    args=[wb_name or (workbook_name or ""), c_payload, "false", "off", "write_chunk"],
                    timeout=45.0,
                    restore_calculation=True,
                    calc_mode=prev_calc,
                    batch_progress={
                        "chunks_completed": c_idx,
                        "total_chunks": len(chunks),
                        "cells_written_before_timeout": total_cells_written,
                    },
                )
                c_secs = c_raw.split(_GS)
                if c_secs and c_secs[0]:
                    wb_name = c_secs[0]
                c_rows_raw = c_secs[1] if len(c_secs) > 1 else ""
                total_cells_written += _parse_chunk_rows(c_rows_raw, chunk, results)
            all_succeeded = True
        finally:
            if all_succeeded:
                refresh_rows: List[str] = []
                if recalculate:
                    for r_idx, op in enumerate(normalized_ops):
                        if op["is_formula"] and r_idx < len(results):
                            sh_for_r = results[r_idx].get("sheet_name", op["sheet_name"])
                            if op["kind"] == "R":
                                refresh_rows.append(
                                    _US.join([str(r_idx), sh_for_r, op["first_cell"], op["last_cell"]])
                                )
                            else:
                                refresh_rows.append(
                                    _US.join([str(r_idx), sh_for_r, op["first_cell"], ""])
                                )
                refresh_payload = _RS.join(refresh_rows)
                end_raw = await self._execute_live_excel_write(
                    end_script,
                    args=[
                        wb_name or (workbook_name or ""),
                        prev_calc,
                        "true" if recalculate else "false",
                        refresh_payload,
                    ],
                    timeout=45.0,
                    restore_calculation=True,
                    calc_mode=prev_calc,
                )
                if end_raw:
                    for r_line in end_raw.split(_RS):
                        if not r_line:
                            continue
                        rp = r_line.split(_US)
                        if len(rp) >= 2 and rp[0].isdigit():
                            target_idx = int(rp[0])
                            if 0 <= target_idx < len(results):
                                if "range" in results[target_idx] and len(rp) >= 3:
                                    results[target_idx]["first_cell_value"] = rp[1]
                                    results[target_idx]["last_cell_value"] = rp[2]
                                else:
                                    results[target_idx]["evaluated_value"] = rp[1]
            else:
                await self._restore_excel_interactive_state(
                    restore_calculation=True,
                    calc_mode=prev_calc,
                    timeout=3.0,
                )

        out = {
            "status": "success",
            "workbook_name": wb_name,
            "cells_written": total_cells_written,
            "recalculated": recalculate,
            "chunks_executed": len(chunks),
            "results": results,
        }
        if total_fml_updated > 0:
            out["formulas_updated"] = total_fml_updated
        return sanitize_for_json(out)

    async def batch_read_live_excel_ranges(
        self,
        ranges: List[Dict[str, Any]],
        workbook_name: Optional[str] = None,
        include_formulas: bool = False,
        include_display_values: Any = "auto",
    ) -> Dict[str, Any]:
        """Read multiple ranges across one or more live Excel sheets in ONE osascript call.

        Each item in `ranges` should be `{'sheet_name': 'Income Statement', 'range_ref': 'B2:F16'}`
        (`range` and `cell_range` are also accepted as aliases for `range_ref`).
        """
        if not ranges or not isinstance(ranges, list):
            raise ValueError("ranges must be a non-empty list of {'sheet_name', 'range_ref'} dicts")

        req_rows: List[str] = []
        cleaned_specs: List[Dict[str, str]] = []
        for item in ranges:
            if not isinstance(item, dict):
                raise ValueError("Each range spec must be a dict with 'range_ref'")
            raw_ref = (
                item.get("range_ref")
                or item.get("range")
                or item.get("cell_range")
                or item.get("cell_ref")
                or item.get("cell")
            )
            if not raw_ref:
                raise ValueError("Each range spec must include 'range_ref' (e.g. 'B2:F16')")
            clean_ref = validate_range_ref(str(raw_ref))
            sh_name = str(
                item.get("sheet_name")
                or item.get("sheet")
                or item.get("worksheet")
                or item.get("worksheet_name")
                or item.get("tab")
                or ""
            )
            cleaned_specs.append({"sheet_name": sh_name, "range_ref": clean_ref})
            req_rows.append(_US.join([sh_name, clean_ref]))

        payload = _RS.join(req_rows)
        inc_display_flag = "false" if include_display_values is False else "true"
        script = """
        on run argv
            set wbTarget to item 1 of argv
            set payload to item 2 of argv
            set incFormulas to (item 3 of argv) is "true"
            set incDisplay to true
            if (count of argv) >= 4 then
                set incDisplay to (item 4 of argv) is "true"
            end if
            set us to character id 31
            set rs to character id 30
            set gs to character id 29
            set fs to character id 28

            set prevDelims to AppleScript's text item delimiters
            set AppleScript's text item delimiters to rs
            set reqList to text items of payload
            set AppleScript's text item delimiters to prevDelims

            set rawResults to {}
            tell application "Microsoft Excel"
                if (count of workbooks) is 0 then
                    error "No open Excel workbooks"
                end if
                if wbTarget is "" then
                    set wb to active workbook
                else
                    set wb to workbook wbTarget
                end if
                set wbName to name of wb
                set cleanWbs to {}
                try
                    repeat with wIdx from 1 to (count of workbooks)
                        try
                            set wChk to workbook wIdx
                            if (saved of wChk) is true then
                                set end of cleanWbs to (name of wChk) as text
                            end if
                        end try
                    end repeat
                end try
                try
                    calculate
                end try
                repeat with wClean in cleanWbs
                    try
                        set wObj to workbook (wClean as text)
                        if (saved of wObj) is false then
                            set saved of wObj to true
                        end if
                    end try
                end repeat
                repeat with reqStr in reqList
                    set AppleScript's text item delimiters to us
                    set parts to text items of (reqStr as text)
                    set AppleScript's text item delimiters to prevDelims
                    if (count of parts) >= 2 then
                        set shName to item 1 of parts
                        set refStr to item 2 of parts
                        if shName is "" then
                            set sh to active sheet of wb
                        else
                            set sh to worksheet shName of wb
                        end if
                        set actualSh to name of sh
                        set rng to range refStr of sh
                        set rVals to value of rng
                        set rStrs to missing value
                        try
                            set rStrs to string value of rng
                        end try
                        set rFmls to missing value
                        if incFormulas then
                            set rFmls to formula of rng
                        end if
                        set end of rawResults to {actualSh, refStr, rVals, rFmls, rStrs}
                    end if
                end repeat
            end tell

            set outBlocks to {}
            repeat with itemRec in rawResults
                set actualSh to item 1 of itemRec
                set refStr to item 2 of itemRec
                set rVals to item 3 of itemRec
                set rFmls to item 4 of itemRec
                set rStrs to item 5 of itemRec
                set valBlock to my matrix_to_text(rVals, us, rs)
                set fmlBlock to ""
                if incFormulas then
                    set fmlBlock to my matrix_to_text(rFmls, us, rs)
                end if
                if incDisplay then
                    set strBlock to my matrix_to_text(rStrs, us, rs)
                else
                    set strBlock to my hash_only_matrix_to_text(rStrs, us, rs)
                end if
                set end of outBlocks to (actualSh & us & refStr & gs & valBlock & gs & fmlBlock & gs & strBlock)
            end repeat

            set AppleScript's text item delimiters to fs
            set joinedBlocks to outBlocks as text
            set AppleScript's text item delimiters to prevDelims
            return wbName & fs & joinedBlocks
        end run
        """ + _AS_MATRIX_TO_TEXT_HANDLER
        raw = await self.execute_applescript(
            script,
            args=[
                workbook_name or "",
                payload,
                "true" if include_formulas else "false",
                inc_display_flag,
            ],
            timeout=45.0,
        )
        blocks = raw.split(_FS)
        wb_name = blocks[0] if blocks else (workbook_name or "")
        results: List[Dict[str, Any]] = []
        all_clipped: List[str] = []
        for blk in blocks[1:]:
            if not blk:
                continue
            secs = blk.split(_GS)
            hdr = secs[0].split(_US) if secs else ["", ""]
            val_block = secs[1] if len(secs) > 1 else ""
            fml_block = secs[2] if len(secs) > 2 else ""
            str_block = secs[3] if len(secs) > 3 else ""
            values = [row.split(_US) for row in val_block.split(_RS)] if val_block else []
            range_str = hdr[1] if len(hdr) > 1 else ""
            display_values, clipped_cells = self._process_live_display_strings(
                values, str_block, range_str, include_display_values=include_display_values
            )
            values, display_values, grid_truncated, orig_rows = self._trim_and_cap_live_grid(
                values, display_values, max_cells=3000
            )
            entry: Dict[str, Any] = {
                "sheet_name": hdr[0],
                "range": range_str,
                "rows": len(values),
                "columns": len(values[0]) if values else 0,
                "values": values,
            }
            if grid_truncated:
                entry["truncated"] = True
                entry["total_populated_rows"] = orig_rows
            if display_values is not None:
                entry["display_values"] = display_values
            if clipped_cells:
                entry["clipped_cells"] = clipped_cells
                all_clipped.extend(f"{hdr[0]}!{c}" for c in clipped_cells)
            if include_formulas:
                entry["formulas"] = self._extract_sparse_formulas(fml_block, range_str)
            results.append(entry)

        out: Dict[str, Any] = {
            "status": "success",
            "workbook_name": wb_name,
            "ranges_read": len(results),
            "results": results,
        }
        if all_clipped:
            out["clipped_cells"] = all_clipped[:15]
            out["warning"] = (
                f"Column width clipping ('###') detected in live Excel at {', '.join(all_clipped[:10])}; "
                "widen columns via batch_format_workbook(auto_fit_columns=true) and re-save."
            )
        return sanitize_for_json(out)
