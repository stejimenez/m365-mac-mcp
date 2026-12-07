"""
Bounded LRU snapshot cache for Frontier Mode (15 to 25 worksheet workbooks).

Loads cached values via optional `python-calamine` (Rust XML reader, 5x-10x faster)
with automatic fallback to `openpyxl(data_only=True, read_only=True)`, and extracts
formulas, number formats, and sheet metadata in a single streaming `openpyxl` pass.
"""

from __future__ import annotations

import asyncio
import time
import zipfile
from collections import OrderedDict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from utils.config import assert_safe_zip_size
from utils.logger import setup_logger
from utils.validators import resolve_file_path

logger = setup_logger(__name__)


def _try_import_calamine():
    """Lazy-import python_calamine only inside Frontier Mode."""
    try:
        from python_calamine import CalamineWorkbook  # type: ignore

        return CalamineWorkbook
    except Exception:
        return None


@dataclass
class SheetSnapshot:
    """Sparse representation of a single worksheet for fast Frontier analysis."""

    name: str
    hidden: bool
    max_row: int
    max_col: int
    values: Dict[Tuple[int, int], Any] = field(default_factory=dict)
    formulas: Dict[Tuple[int, int], str] = field(default_factory=dict)
    number_formats: Dict[Tuple[int, int], str] = field(default_factory=dict)
    uncached_formulas: List[str] = field(default_factory=list)
    tables: List[Dict[str, str]] = field(default_factory=list)


@dataclass
class WorkbookSnapshot:
    """Immutable snapshot of a workbook keyed by (path, mtime_ns, size)."""

    source_key: str
    file_path: Optional[str]
    workbook_id: Optional[str]
    sheet_order: List[str]
    sheets: Dict[str, SheetSnapshot]
    external_links_count: int
    engine: str
    loaded_at: float
    graph_cache: Optional[Any] = None


def _count_external_links_zip(path: Path) -> int:
    """Fast ZIP-entry scan for external workbook links without full DOM load."""
    try:
        with zipfile.ZipFile(path, "r") as zf:
            return sum(
                1
                for name in zf.namelist()
                if name.startswith("xl/externalLinks/externalLink") and name.endswith(".xml")
            )
    except Exception:
        return 0


class FrontierSnapshotCache:
    """Bounded LRU cache of WorkbookSnapshots for disk files."""

    def __init__(self, max_entries: int = 3) -> None:
        self.max_entries = max(1, max_entries)
        self._cache: "OrderedDict[Tuple[str, int, int], WorkbookSnapshot]" = OrderedDict()

    def clear(self) -> None:
        self._cache.clear()

    def _put(self, key: Tuple[str, int, int], snap: WorkbookSnapshot) -> None:
        if key in self._cache:
            self._cache.move_to_end(key)
        self._cache[key] = snap
        while len(self._cache) > self.max_entries:
            self._cache.popitem(last=False)

    def _get(self, key: Tuple[str, int, int]) -> Optional[WorkbookSnapshot]:
        snap = self._cache.get(key)
        if snap is not None:
            self._cache.move_to_end(key)
        return snap

    def _build_from_in_memory(self, excel_controller: Any, workbook_id: str) -> WorkbookSnapshot:
        """Build a live snapshot directly from an in-memory openpyxl workbook handle."""
        entry = excel_controller._get_entry(workbook_id)
        resolved_id = entry["metadata"]["workbook_id"]
        wb = entry["workbook_object"]
        working_path: Optional[Path] = entry.get("working_path")
        is_dirty = bool(entry.get("dirty"))

        eval_map: Dict[str, Dict[Tuple[int, int], Any]] = {}
        if not is_dirty and working_path and working_path.exists() and working_path.suffix.lower() in (".xlsx", ".xlsm"):
            eval_map, _ = self._load_disk_values(working_path)

        sheets: Dict[str, SheetSnapshot] = {}
        for ws in wb.worksheets:
            vals: Dict[Tuple[int, int], Any] = {}
            fmls: Dict[Tuple[int, int], str] = {}
            nfmts: Dict[Tuple[int, int], str] = {}
            uncached: List[str] = []
            max_r = 0
            max_c = 0
            ws_eval = eval_map.get(ws.title, {})

            for (r, c), cell_obj in list(ws._cells.items()):
                raw = cell_obj.value
                if raw is None:
                    continue
                if r > max_r:
                    max_r = r
                if c > max_c:
                    max_c = c
                nf = getattr(cell_obj, "number_format", None)
                if nf and nf != "General":
                    nfmts[(r, c)] = str(nf)
                if isinstance(raw, str) and raw.startswith("="):
                    fmls[(r, c)] = raw
                    ev = ws_eval.get((r, c))
                    if ev is not None:
                        vals[(r, c)] = ev
                    else:
                        uncached.append(f"{get_column_letter(c)}{r}")
                else:
                    vals[(r, c)] = raw

            tables = [{"name": t.name, "ref": t.ref} for t in ws.tables.values()]
            sheets[ws.title] = SheetSnapshot(
                name=ws.title,
                hidden=(getattr(ws, "sheet_state", "visible") != "visible"),
                max_row=max_r,
                max_col=max_c,
                values=vals,
                formulas=fmls,
                number_formats=nfmts,
                uncached_formulas=uncached,
                tables=tables,
            )

        ext_links = len(getattr(wb, "_external_links", []) or [])
        return WorkbookSnapshot(
            source_key=f"wb:{resolved_id}",
            file_path=str(working_path) if working_path else None,
            workbook_id=resolved_id,
            sheet_order=list(wb.sheetnames),
            sheets=sheets,
            external_links_count=ext_links,
            engine="in_memory",
            loaded_at=time.time(),
        )

    def _load_disk_values(
        self, resolved: Path
    ) -> Tuple[Dict[str, Dict[Tuple[int, int], Any]], str]:
        """Load cached values via python-calamine when available, else openpyxl(data_only=True)."""
        calamine_cls = _try_import_calamine()
        if calamine_cls is not None:
            try:
                cal_wb = calamine_cls.from_path(str(resolved))
                values_by_sheet: Dict[str, Dict[Tuple[int, int], Any]] = {}
                for sname in cal_wb.sheet_names:
                    rows = cal_wb.get_sheet_by_name(sname).to_python(skip_empty_area=False)
                    s_map: Dict[Tuple[int, int], Any] = {}
                    for r_idx, row in enumerate(rows, start=1):
                        for c_idx, val in enumerate(row, start=1):
                            if val is not None and val != "":
                                s_map[(r_idx, c_idx)] = val
                    values_by_sheet[sname] = s_map
                return values_by_sheet, "calamine"
            except Exception as exc:
                logger.warning(f"Frontier calamine load failed for '{resolved.name}', falling back to openpyxl: {exc}")

        wb_eval = load_workbook(str(resolved), data_only=True, read_only=True)
        try:
            values_by_sheet = {}
            for ws in wb_eval.worksheets:
                s_map = {}
                for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                    for c_idx, val in enumerate(row, start=1):
                        if val is not None:
                            s_map[(r_idx, c_idx)] = val
                values_by_sheet[ws.title] = s_map
            return values_by_sheet, "openpyxl"
        finally:
            wb_eval.close()

    def _build_from_disk(self, resolved: Path) -> WorkbookSnapshot:
        """Build a full sparse snapshot from disk in one value pass + one formula pass."""
        if resolved.suffix.lower() != ".xlsb":
            assert_safe_zip_size(resolved)
        eval_by_sheet, val_engine = self._load_disk_values(resolved)
        ext_links = _count_external_links_zip(resolved)

        # .xlsb is value-only via calamine (openpyxl cannot parse binary .xlsb)
        if resolved.suffix.lower() == ".xlsb":
            sheets: Dict[str, SheetSnapshot] = {}
            for sname, s_vals in eval_by_sheet.items():
                max_r = max((r for r, _ in s_vals), default=0)
                max_c = max((c for _, c in s_vals), default=0)
                sheets[sname] = SheetSnapshot(
                    name=sname,
                    hidden=False,
                    max_row=max_r,
                    max_col=max_c,
                    values=s_vals,
                )
            return WorkbookSnapshot(
                source_key=str(resolved),
                file_path=str(resolved),
                workbook_id=None,
                sheet_order=list(eval_by_sheet.keys()),
                sheets=sheets,
                external_links_count=ext_links,
                engine="calamine",
                loaded_at=time.time(),
            )

        wb_fml = load_workbook(str(resolved), data_only=False, read_only=True)
        try:
            sheets = {}
            for ws in wb_fml.worksheets:
                s_vals: Dict[Tuple[int, int], Any] = {}
                s_fmls: Dict[Tuple[int, int], str] = {}
                s_nfmts: Dict[Tuple[int, int], str] = {}
                uncached: List[str] = []
                max_r = 0
                max_c = 0
                ev_map = eval_by_sheet.get(ws.title, {})

                for r_idx, row in enumerate(ws.iter_rows(values_only=False), start=1):
                    for c_idx, cell_obj in enumerate(row, start=1):
                        raw = cell_obj.value
                        if raw is None:
                            continue
                        if r_idx > max_r:
                            max_r = r_idx
                        if c_idx > max_c:
                            max_c = c_idx
                        nf = getattr(cell_obj, "number_format", None)
                        if nf and nf != "General":
                            s_nfmts[(r_idx, c_idx)] = str(nf)
                        if isinstance(raw, str) and raw.startswith("="):
                            s_fmls[(r_idx, c_idx)] = raw
                            ev = ev_map.get((r_idx, c_idx))
                            if ev is not None:
                                s_vals[(r_idx, c_idx)] = ev
                            else:
                                uncached.append(f"{get_column_letter(c_idx)}{r_idx}")
                        else:
                            # Prefer raw value from openpyxl (preserves exact types/strings)
                            s_vals[(r_idx, c_idx)] = raw

                sheets[ws.title] = SheetSnapshot(
                    name=ws.title,
                    hidden=(getattr(ws, "sheet_state", "visible") != "visible"),
                    max_row=max_r,
                    max_col=max_c,
                    values=s_vals,
                    formulas=s_fmls,
                    number_formats=s_nfmts,
                    uncached_formulas=uncached,
                )

            engine_label = "calamine+openpyxl" if val_engine == "calamine" else "openpyxl"
            return WorkbookSnapshot(
                source_key=str(resolved),
                file_path=str(resolved),
                workbook_id=None,
                sheet_order=list(wb_fml.sheetnames),
                sheets=sheets,
                external_links_count=ext_links,
                engine=engine_label,
                loaded_at=time.time(),
            )
        finally:
            wb_fml.close()

    async def get_snapshot(
        self,
        excel_controller: Any,
        file_path: Optional[str] = None,
        workbook_id: Optional[str] = None,
    ) -> Tuple[WorkbookSnapshot, bool]:
        """Return (WorkbookSnapshot, cache_hit) for either an in-memory workbook or a disk file."""
        if workbook_id:
            snap = await asyncio.to_thread(self._build_from_in_memory, excel_controller, workbook_id)
            return snap, False

        if not file_path:
            # Auto-resolve single active in-memory workbook visible to the caller's session
            raw_wbs = getattr(excel_controller, "active_workbooks", {})
            visible_fn = getattr(excel_controller, "_visible_entries", None)
            visible_wbs = visible_fn(raw_wbs) if callable(visible_fn) else raw_wbs
            if len(visible_wbs) == 1:
                only_id = next(iter(visible_wbs))
                snap = await asyncio.to_thread(self._build_from_in_memory, excel_controller, only_id)
                return snap, False
            raise ValueError("Provide either file_path or workbook_id.")

        resolved = resolve_file_path(
            file_path, must_exist=True, extensions=[".xlsx", ".xlsm", ".xlsb"]
        )
        st = resolved.stat()
        key = (str(resolved), st.st_mtime_ns, st.st_size)
        cached = self._get(key)
        if cached is not None:
            return cached, True

        snap = await asyncio.to_thread(self._build_from_disk, resolved)
        self._put(key, snap)
        return snap, False
