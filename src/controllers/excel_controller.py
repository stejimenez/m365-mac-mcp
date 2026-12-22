"""
Excel Controller for Microsoft 365 for Mac MCP (m365-mac-mcp).

Facade composing modular domain mixins (`controllers.excel.*`) for full,
non-blocking file-level read-write operations (.xlsx, .xlsm, .csv) plus
optional live Excel integration via AppleScriptBridge.
"""

import asyncio
import atexit
from pathlib import Path
from typing import Any, Dict, Optional

from controllers.excel import (
    ExcelChartsTablesMixin,
    ExcelFormatterMixin,
    ExcelIOMixin,
    ExcelReaderMixin,
    ExcelWriterMixin,
    _NAMED_CELL_STYLE_PRESETS,
    _TABLE_STYLE_RE,
)
from integrations.applescript_bridge import AppleScriptBridge
from utils.config import get_temp_root
from utils.handle_store import HandleLockMixin
from utils.logger import setup_logger
from utils.validators import resolve_sheet_name

logger = setup_logger(__name__)


class ExcelController(
    HandleLockMixin,
    ExcelIOMixin,
    ExcelReaderMixin,
    ExcelWriterMixin,
    ExcelChartsTablesMixin,
    ExcelFormatterMixin,
):
    """Controller for Excel file-level read-write operations (.xlsx, .xlsm, .csv)."""

    def __init__(self, max_workbooks: int = 20, applescript: Optional[AppleScriptBridge] = None):
        self.applescript = applescript or AppleScriptBridge()
        self.active_workbooks: Dict[str, Dict[str, Any]] = {}
        self.max_workbooks = max_workbooks
        self.temp_dir = get_temp_root() / "excel"
        self.temp_dir.mkdir(parents=True, exist_ok=True)
        self._owned_temp_files: set[Path] = set()
        self._init_handle_locks()
        atexit.register(self._cleanup_temp_files)

    def _get_wb_lock(self, workbook_id: str) -> asyncio.Lock:
        """Return an event-loop-safe asyncio.Lock serializing concurrent mutations/saves on one workbook."""
        return self._get_handle_lock(workbook_id)

    def _drop_wb_locks(self, workbook_id: str) -> None:
        """Remove cached per-workbook locks when a workbook is closed or evicted."""
        self._drop_handle_locks(workbook_id)

    def _cleanup_temp_files(self) -> None:
        """Close open workbooks and remove controller-owned temporary files on shutdown."""
        for entry in list(self.active_workbooks.values()):
            try:
                entry["workbook_object"].close()
            except (OSError, AttributeError):
                pass
        for path in list(self._owned_temp_files):
            try:
                if path.exists():
                    path.unlink()
            except OSError:
                pass
            self._owned_temp_files.discard(path)

    def _evict_if_needed(self) -> None:
        """Keep active workbook count bounded; never silently destroy dirty unsaved workbooks."""
        def _on_evict(evict_id: str, entry: Dict[str, Any]) -> None:
            try:
                entry["workbook_object"].close()
            except (OSError, AttributeError):
                pass
            temp_file = entry.get("temp_file")
            if temp_file and temp_file in self._owned_temp_files:
                try:
                    if temp_file.exists():
                        temp_file.unlink()
                except OSError:
                    pass
                self._owned_temp_files.discard(temp_file)
            logger.info(
                f"Evicted oldest clean in-memory workbook {evict_id} to stay within limit ({self.max_workbooks})"
            )

        self._evict_clean_handle(
            store=self.active_workbooks,
            max_items=self.max_workbooks,
            plural_noun="workbooks",
            save_hint="Call save_workbook or close_workbook before opening/creating another workbook.",
            on_evict=_on_evict,
        )

    def _resolve_workbook_id(self, workbook_id: Optional[str]) -> str:
        return self._resolve_optional_handle_id(
            store=self.active_workbooks,
            raw_id=workbook_id,
            not_found_msg="Workbook '{hid}' not found. Open or create a workbook first.",
            empty_msg="No active workbooks in memory. Open or create a workbook first.",
            multi_msg_fn=lambda: (
                f"workbook_id is required when multiple workbooks are active: "
                f"{list(self._visible_entries(self.active_workbooks).keys())}"
            ),
        )

    def _get_entry(self, workbook_id: Optional[str]) -> Dict[str, Any]:
        resolved_id = self._resolve_workbook_id(workbook_id)
        return self.active_workbooks[resolved_id]

    def _get_sheet(self, entry: Dict[str, Any], sheet_name: Optional[str]):
        wb = entry["workbook_object"]
        if not sheet_name:
            return wb.active
        return wb[resolve_sheet_name(sheet_name, list(wb.sheetnames))]

    @staticmethod
    def _mark_sheet_modified(entry: Dict[str, Any], sheet_names: Optional[Any] = None) -> None:
        """Record modified worksheet title(s) on an open workbook entry for scoped save warnings."""
        if not sheet_names:
            return
        mod = entry.setdefault("modified_sheets", set())
        if isinstance(sheet_names, str):
            mod.add(sheet_names)
        else:
            for s in sheet_names:
                if isinstance(s, str) and s:
                    mod.add(s)

    async def _save_working_copy(
        self, entry: Dict[str, Any], sheet_names: Optional[Any] = None
    ) -> None:
        """Mark workbook dirty in memory; defer disk serialization until save_workbook."""
        entry["dirty"] = True
        entry.pop("_eval_cache", None)
        if sheet_names:
            self._mark_sheet_modified(entry, sheet_names)

    def _sync_metadata(self, entry: Dict[str, Any]) -> None:
        wb = entry["workbook_object"]
        entry["metadata"]["worksheet_count"] = len(wb.worksheets)
        entry["metadata"]["worksheets"] = list(wb.sheetnames)
        entry["metadata"]["active_sheet"] = wb.active.title if wb.active else None

