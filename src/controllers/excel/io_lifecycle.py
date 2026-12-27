"""Workbook creation, loading, closing, worksheet CRUD, save & live-sync helpers."""

import asyncio
import csv
import io
import os
import re
import time
import uuid
import zipfile
from pathlib import Path
from typing import (
    Any,
    Dict,
    List,
    Optional,
)

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.scenario import ScenarioList

from utils.logger import setup_logger
from utils.sheet_layout import (
    FRAGILE_COLUMN_OFFSET_RE,
    NON_CURRENCY_SCALE_KEYWORDS,
    analyze_worksheet_layout,
    build_magnitude_spec,
    is_pct_label,
    is_per_unit_label,
    normalize_currency,
)
from utils.validators import (
    assert_safe_write_path,
    atomic_save_via_temp,
    get_client_project_dir,
    has_invalid_excel_formula_quotes,
    is_within_trusted_project_dir,
    resolve_file_path,
    resolve_sheet_name,
    sanitize_excel_write_value,
    sanitize_for_json,
)

from controllers.excel.comments_ooxml import (
    apply_xlsx_zip_patches,
    collect_comments_and_vml_patches,
    extract_workbook_comments_from_zip,
    sync_openpyxl_fallback_comments,
)
from controllers.excel.extensions_ooxml import (
    collect_extensions_patches,
    rewrite_extensions_sheet_rename,
)
from controllers.excel.scenarios_ooxml import (
    collect_scenarios_patches,
    load_workbook_scenario_safe,
)

logger = setup_logger(__name__)


class ExcelIOMixin:
    """Workbook creation, loading, closing, worksheet CRUD, save & live-sync helpers."""

    @staticmethod
    def _ensure_valid_external_links(wb: Any) -> List[str]:
        """Align openpyxl ExternalLink.file_link relationship IDs with externalBook.id.

        openpyxl 3.1.x loads only the first relationship in xl/externalLinks/_rels/externalLink*.xml.rels
        (often rId3 on macOS Excel files with multiple paths) while keeping externalBook r:id="rId1",
        producing a dangling relationship that triggers Excel's repair dialog on open.
        """
        repaired: List[str] = []
        links = getattr(wb, "_external_links", None)
        if not links:
            return repaired
        for idx, link in enumerate(links, start=1):
            eb = getattr(link, "externalBook", None)
            fl = getattr(link, "file_link", None)
            if eb is None or fl is None:
                continue
            eb_id = getattr(eb, "id", None)
            fl_id = getattr(fl, "Id", None) or getattr(fl, "id", None)
            target_rid = str(eb_id or fl_id or "rId1")
            if eb_id != target_rid or fl_id != target_rid:
                eb.id = target_rid
                fl.Id = target_rid
                repaired.append(f"externalLink{idx}: {fl_id} -> {target_rid}")
        return repaired

    def _save_workbook_ooxml(self, wb: Any, target_path: Any) -> None:
        """Run pre-save OOXML integrity guards, re-hydrate image streams, serialize with openpyxl, and finalize VML + threaded comments."""
        wb.template = False
        self._ensure_valid_excel_table_headers(wb)
        self._ensure_valid_external_links(wb)
        persons = getattr(wb, "_m365_comment_persons", None)
        threaded = getattr(wb, "_m365_threaded_comments", None)
        scenarios_map = getattr(wb, "_m365_scenarios", None)
        extensions_map = getattr(wb, "_m365_sheet_extensions", None)
        sync_openpyxl_fallback_comments(wb, threaded, persons)
        # openpyxl's Image._data() closes BytesIO refs during save; cache raw bytes and re-hydrate
        # fresh BytesIO streams so saving or PDF-staging the same open handle multiple times never crashes.
        for _ws in wb.worksheets:
            for _img in getattr(_ws, "_images", []) or []:
                raw_b = getattr(_img, "_m365_raw_bytes", None)
                if raw_b is None:
                    raw_b = _img._data()
                    _img._m365_raw_bytes = raw_b
                _img.ref = io.BytesIO(raw_b)
        saved_ws_scenarios: Optional[Dict[Any, Any]] = None
        if isinstance(scenarios_map, dict):
            saved_ws_scenarios = {}
            for _ws in wb.worksheets:
                saved_ws_scenarios[_ws] = _ws.scenarios
                _ws.scenarios = ScenarioList()
        try:
            wb.save(str(target_path))
        finally:
            if saved_ws_scenarios is not None:
                for _ws, _orig_sc in saved_ws_scenarios.items():
                    _ws.scenarios = _orig_sc
        # Combine comments/VML, scenarios, and worksheet extensions into one atomic ZIP rewrite pass
        target = Path(target_path)
        if target.is_file():
            try:
                with zipfile.ZipFile(target, "r") as zin:
                    replacements: Dict[str, bytes] = {}
                    additions: Dict[str, bytes] = {}
                    collect_comments_and_vml_patches(
                        zin, wb, persons, threaded, replacements, additions
                    )
                    if isinstance(scenarios_map, dict):
                        collect_scenarios_patches(zin, wb, scenarios_map, replacements)
                    if isinstance(extensions_map, dict):
                        collect_extensions_patches(zin, wb, extensions_map, replacements)
                    apply_xlsx_zip_patches(target, zin, replacements, additions)
            except zipfile.BadZipFile:
                pass

    async def create_workbook(
        self,
        title: str = "New Workbook",
        template_path: Optional[str] = None,
        sheet_name: str = "Sheet1",
        sheet_names: Optional[List[str]] = None,
        include_title_header: bool = False,
        open_in_excel: bool = False,
        header_metadata: Optional[Dict[str, Any]] = None,
        template_profile: Optional[str] = None,
        working_dir: Optional[str] = None,
        language: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Create a new Excel workbook (.xlsx), optionally with multiple worksheets & 4-line institutional headers."""
        self._evict_if_needed()
        workbook_id = str(uuid.uuid4())
        keep_vba = False

        from utils.config import assert_safe_zip_size, match_template_profile, resolve_template_with_profile
        from utils.validators import normalize_bcp47_language

        norm_lang = normalize_bcp47_language(language) if language is not None else None

        tpl: Optional[Path] = None
        matched_profile: Optional[Dict[str, Any]] = None
        try:
            tpl, matched_profile = resolve_template_with_profile(
                template_path,
                default_env_var="M365_MCP_EXCEL_TEMPLATE",
                allowed_extensions=(".xlsx", ".xlsm", ".xltx"),
                template_profile=template_profile,
                working_dir=working_dir,
            )
        except FileNotFoundError:
            if (
                template_path
                and match_template_profile(working_dir=working_dir, template_profile=template_profile) is None
            ):
                tpl = resolve_file_path(
                    template_path, must_exist=True, extensions=[".xlsx", ".xlsm", ".xltx"]
                )
            else:
                raise

        if tpl is not None:
            assert_safe_zip_size(tpl)
            keep_vba = tpl.suffix.lower() == ".xlsm"
            wb, _ = await asyncio.to_thread(
                load_workbook_scenario_safe, tpl, keep_vba=keep_vba
            )
            wb.template = False
            tpl_persons, tpl_threaded, _ = await asyncio.to_thread(
                extract_workbook_comments_from_zip, tpl
            )
            setattr(wb, "_m365_comment_persons", tpl_persons)
            setattr(wb, "_m365_threaded_comments", tpl_threaded)
        else:
            wb = Workbook()
            ws = wb.active
            clean_names = [str(n).strip() for n in (sheet_names or []) if str(n).strip()]
            if clean_names:
                ws.title = clean_names[0][:31]
                for extra_name in clean_names[1:]:
                    if extra_name[:31] not in wb.sheetnames:
                        wb.create_sheet(title=extra_name[:31])
            else:
                ws.title = (sheet_name or "Sheet1")[:31]
            if include_title_header and title and not header_metadata:
                ws["A1"] = title
                ws["A1"].font = Font(bold=True, size=14)

        # IMP-001: Optional 4-line institutional worksheet header block (Rows 1-4, blank spacer Row 5, table starts Row 6)
        resolved_header_meta: Optional[Dict[str, Any]] = None
        if isinstance(header_metadata, dict) and header_metadata:
            entity = str(
                header_metadata.get("entity")
                or header_metadata.get("company")
                or header_metadata.get("project")
                or header_metadata.get("company_name")
                or header_metadata.get("project_name")
                or title
            ).strip()
            period = str(
                header_metadata.get("period")
                or header_metadata.get("years")
                or header_metadata.get("horizon")
                or header_metadata.get("time_horizon")
                or ""
            ).strip()
            currency_code, currency_sym = normalize_currency(header_metadata.get("currency") or "USD")
            raw_mag = str(header_metadata.get("magnitude") or "auto").strip().lower()
            subtitles = header_metadata.get("sheet_subtitles") if isinstance(header_metadata.get("sheet_subtitles"), dict) else {}
            non_monetary = {
                str(s).strip().lower()
                for s in (header_metadata.get("non_monetary_sheets") or [])
                if str(s).strip()
            }
            resolved_header_meta = {
                "entity": entity,
                "period": period,
                "currency": currency_code,
                "currency_symbol": currency_sym,
                "magnitude": raw_mag or "auto",
                "non_monetary_sheets": sorted(non_monetary),
            }
            initial_spec = (
                build_magnitude_spec(currency=currency_code, scale_name=raw_mag, display_scaled=True)
                if raw_mag not in ("", "auto", "smart")
                else build_magnitude_spec(currency=currency_code, scale_name="exact", display_scaled=False)
            )
            for s_ws in wb.worksheets:
                st_low = s_ws.title.lower()
                stmt_name = str(subtitles.get(s_ws.title) or s_ws.title).strip()
                s_ws["A1"] = entity
                s_ws["A2"] = stmt_name
                if period:
                    s_ws["A3"] = period
                if st_low not in non_monetary:
                    if any(kw in st_low for kw in ("assumption", "input", "driver")):
                        s_ws["A4"] = (
                            f"Input Basis: Exact {currency_code} {currency_sym} "
                            f"(Statements Presented {initial_spec.header_label})"
                            if raw_mag not in ("", "auto", "smart")
                            else f"Input Basis: Exact {currency_code} {currency_sym} (Smart-Scaled Statements)"
                        )
                    else:
                        s_ws["A4"] = (
                            initial_spec.header_label
                            if raw_mag not in ("", "auto", "smart")
                            else f"In {currency_code} {currency_sym} (Smart Magnitude — Auto)"
                        )
                s_ws.row_dimensions[5].height = 8
            setattr(wb, "_m365_header_metadata", resolved_header_meta)

        if norm_lang:
            wb.properties.language = norm_lang

        ext = ".xlsm" if keep_vba else ".xlsx"
        temp_file = self.temp_dir / f"{workbook_id}{ext}"
        await asyncio.to_thread(self._save_workbook_ooxml, wb, temp_file)
        self._owned_temp_files.add(temp_file)

        opened_in_app = False
        open_note: Optional[str] = None
        if open_in_excel:
            # Opening unnamed /tmp UUID files in sandboxed Microsoft Excel triggers macOS
            # "Grant Access" dialogs. Keep the temp file as working fallback and instruct the
            # model to save into the chat's configured workspace folder before opening live.
            open_note = (
                "Ignored open_in_excel=True on unnamed temporary file to avoid macOS Excel "
                "sandbox 'Grant Access' prompts. Save the workbook first with save_workbook into "
                "the chat's configured workspace folder (or ~/Desktop / ~/Documents), then call "
                "excel_live_open."
            )
            logger.info(open_note)

        metadata: Dict[str, Any] = {
            "workbook_id": workbook_id,
            "title": title,
            "file_path": str(temp_file),
            "source_path": None,
            "is_temporary": True,
            "keep_vba": keep_vba,
            "worksheet_count": len(wb.worksheets),
            "worksheets": list(wb.sheetnames),
            "active_sheet": wb.active.title,
            "opened_in_excel": opened_in_app,
            "created_at": time.time(),
        }
        if tpl is not None:
            metadata["template_used"] = str(tpl)
        if matched_profile is not None:
            metadata["template_profile"] = matched_profile["name"]
        if norm_lang:
            metadata["language"] = norm_lang
        if resolved_header_meta is not None:
            metadata["header_metadata"] = resolved_header_meta
            metadata["table_start_row"] = 6
            metadata["recommended_freeze_panes"] = "B7"
        if open_note:
            metadata["note"] = open_note

        self.active_workbooks[workbook_id] = {
            "metadata": metadata,
            "workbook_object": wb,
            "working_path": temp_file,
            "temp_file": temp_file,
            "dirty": False,
            "is_new_workbook": True,
            "modified_sheets": set(wb.sheetnames),
            "header_metadata": resolved_header_meta,
            "session_id": self._current_session_id(),
        }
        logger.info(f"Created workbook '{title}' ({workbook_id})")
        return sanitize_for_json(metadata)

    async def open_workbook(
        self,
        file_path: str,
        auto_close_live: bool = False,
    ) -> Dict[str, Any]:
        """Open an existing Excel (.xlsx, .xlsm) or CSV (.csv) file.

        If auto_close_live=True and the file is currently open in live Microsoft Excel with no
        unsaved manual changes, closes it cleanly before loading; refuses if unsaved manual
        edits exist so user work is never lost.
        """
        self._evict_if_needed()
        resolved = resolve_file_path(
            file_path, must_exist=True, extensions=[".xlsx", ".xlsm", ".csv"]
        )
        closed_live_excel = False
        live_dirty_flag_recalc_only = False
        if auto_close_live:
            from utils.config import DEFAULT_CONFIG

            if DEFAULT_CONFIG.get("enable_applescript", True) and self.applescript is not None:
                open_live_wb = await self.applescript.find_open_excel_workbook_by_path(str(resolved))
                if open_live_wb is not None:
                    wb_live_name = open_live_wb.get("name") or resolved.name
                    if not open_live_wb.get("saved", False):
                        has_real_edits = True
                        diff_reason = ""
                        checker = getattr(self.applescript, "has_real_live_excel_edits", None)
                        if callable(checker):
                            has_real_edits, diff_reason = await checker(
                                str(resolved), workbook_name=wb_live_name
                            )
                        if has_real_edits:
                            detail = f" ({diff_reason})" if diff_reason else ""
                            raise RuntimeError(
                                f"File '{wb_live_name}' is currently open in Microsoft Excel with unsaved "
                                f"manual changes{detail}. Save in Excel first (Cmd+S or excel_live_save) before "
                                "calling open_workbook(auto_close_live=True)."
                            )
                        live_dirty_flag_recalc_only = True
                    await self.applescript.close_excel_workbook(
                        workbook_name=wb_live_name, save_changes="no"
                    )
                    closed_live_excel = True
        workbook_id = str(uuid.uuid4())
        suffix = resolved.suffix.lower()
        temp_file: Optional[Path] = None
        keep_vba = suffix == ".xlsm"

        if suffix == ".csv":
            wb = Workbook()
            ws = wb.active
            ws.title = resolved.stem[:31] or "Sheet1"

            def _load_csv() -> None:
                with open(resolved, "r", encoding="utf-8-sig", newline="") as f:
                    reader = csv.reader(f)
                    for row in reader:
                        parsed_row: List[Any] = []
                        for val in row:
                            parsed_row.append(self._parse_csv_scalar(val))
                        ws.append(parsed_row)

            await asyncio.to_thread(_load_csv)
            temp_file = self.temp_dir / f"{workbook_id}.xlsx"
            await asyncio.to_thread(wb.save, str(temp_file))
            self._owned_temp_files.add(temp_file)
            working_path = temp_file
        else:
            from utils.config import assert_safe_zip_size

            assert_safe_zip_size(resolved)
            wb, _ = await asyncio.to_thread(
                load_workbook_scenario_safe, resolved, keep_vba=keep_vba
            )
            src_persons, src_threaded, _ = await asyncio.to_thread(
                extract_workbook_comments_from_zip, resolved
            )
            setattr(wb, "_m365_comment_persons", src_persons)
            setattr(wb, "_m365_threaded_comments", src_threaded)
            working_path = resolved

        metadata = {
            "workbook_id": workbook_id,
            "title": resolved.stem,
            "file_path": str(resolved),
            "source_path": str(resolved),
            "source_format": suffix.lstrip("."),
            "is_temporary": suffix == ".csv",
            "keep_vba": keep_vba,
            "worksheet_count": len(wb.worksheets),
            "worksheets": list(wb.sheetnames),
            "active_sheet": wb.active.title if wb.active else None,
            "opened_at": time.time(),
        }
        if closed_live_excel:
            metadata["closed_live_excel"] = True
        if live_dirty_flag_recalc_only:
            metadata["live_dirty_flag_recalc_only"] = True

        self.active_workbooks[workbook_id] = {
            "metadata": metadata,
            "workbook_object": wb,
            "working_path": working_path,
            "temp_file": temp_file,
            "dirty": False,
            "is_new_workbook": False,
            "modified_sheets": set(),
            "session_id": self._current_session_id(),
        }
        logger.info(f"Opened workbook '{resolved}' ({workbook_id})")
        return sanitize_for_json(metadata)

    @staticmethod
    def _parse_csv_scalar(val: str) -> Any:
        """Convert plain CSV strings to int/float/bool cleanly without corrupting leading zeros."""
        if val == "":
            return None
        low = val.lower()
        if low == "true":
            return True
        if low == "false":
            return False
        # Preserve strings with leading zeros (e.g., ZIP codes "01234")
        if len(val) > 1 and val[0] == "0" and val[1].isdigit():
            return val
        try:
            return int(val)
        except ValueError:
            pass
        try:
            f = float(val)
            return sanitize_excel_write_value(f)
        except ValueError:
            return val

    async def close_workbook(
        self,
        workbook_id: Optional[str] = None,
        save_before_close: bool = False,
    ) -> Dict[str, Any]:
        """Close an in-memory workbook, release resources, and remove temp files."""
        workbook_id = self._resolve_workbook_id(workbook_id)
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        saved_path = None
        if save_before_close:
            if entry["metadata"].get("is_temporary", True):
                raise ValueError(
                    "Cannot save_before_close on an unsaved temporary workbook; call save_workbook(file_path=...) first."
                )
            save_res = await self.save_workbook(workbook_id)
            saved_path = save_res.get("file_path") or str(entry["working_path"])

        async with self._get_wb_lock(workbook_id):
            self.active_workbooks.pop(workbook_id, None)
            try:
                entry["workbook_object"].close()
            except (OSError, AttributeError):
                pass
        self._drop_wb_locks(workbook_id)

        temp_file = entry.get("temp_file")
        if temp_file and temp_file in self._owned_temp_files:
            try:
                if temp_file.exists():
                    temp_file.unlink()
            except OSError:
                pass
            self._owned_temp_files.discard(temp_file)

        return {
            "status": "success",
            "workbook_id": workbook_id,
            "saved_before_close": bool(saved_path),
            "saved_path": saved_path,
        }

    async def list_worksheets(self, workbook_id: str) -> List[str]:
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        return list(entry["workbook_object"].sheetnames)

    async def add_worksheet(
        self,
        workbook_id: str,
        sheet_name: str,
        position: Optional[int] = None,
    ) -> Dict[str, Any]:
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        clean_name = (sheet_name or "").strip()
        if not clean_name or len(clean_name) > 31 or re.search(r"[:\\/?*\[\]]", clean_name):
            raise ValueError(
                f"Invalid Excel worksheet name '{sheet_name}' (must be 1-31 chars and cannot contain : \\ / ? * [ ])"
            )
        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            if any(s.lower() == clean_name.lower() for s in wb.sheetnames):
                raise ValueError(f"Worksheet '{clean_name}' already exists")

            ws = wb.create_sheet(clean_name, position) if position is not None else wb.create_sheet(clean_name)
            self._sync_metadata(entry)
            await self._save_working_copy(entry, sheet_names=ws.title)
            idx = wb.worksheets.index(ws)
            names = list(wb.sheetnames)

        return {
            "status": "success",
            "workbook_id": workbook_id,
            "sheet_name": ws.title,
            "sheet_index": idx,
            "worksheets": names,
        }

    @staticmethod
    def _rewrite_formula_sheet_rename(formula: str, old_name: str, new_name: str) -> str:
        """Rewrite cross-sheet references from old_name! / 'old_name'! to new_name outside string literals."""
        if not isinstance(formula, str) or not formula.startswith("=") or "!" not in formula:
            return formula
        needs_q = (
            not re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", new_name)
            or bool(re.match(r"^[A-Za-z]{1,3}[0-9]+$", new_name))
        )
        repl_ref = f"'{new_name.replace(chr(39), chr(39)*2)}'!" if needs_q else f"{new_name}!"
        old_escaped_q = re.escape(old_name.replace("'", "''"))
        old_escaped_raw = re.escape(old_name)
        token_re = re.compile(r'("(?:""|[^"])*")')
        parts = token_re.split(formula)
        q_pat = re.compile(r"'" + old_escaped_q + r"'!", re.IGNORECASE)
        u_pat = re.compile(r"(^|[=(,+\-*/:; &<>^])" + old_escaped_raw + r"!", re.IGNORECASE)
        for idx in range(0, len(parts), 2):
            seg = q_pat.sub(lambda _m: repl_ref, parts[idx])
            seg = u_pat.sub(lambda m: m.group(1) + repl_ref, seg)
            parts[idx] = seg
        return "".join(parts)

    async def rename_worksheet(
        self,
        workbook_id: str,
        old_name: str,
        new_name: str,
    ) -> Dict[str, Any]:
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        clean_new = (new_name or "").strip()
        if not clean_new or len(clean_new) > 31 or re.search(r"[:\\/?*\[\]]", clean_new):
            raise ValueError(
                f"Invalid Excel worksheet name '{new_name}' (must be 1-31 chars and cannot contain : \\ / ? * [ ])"
            )
        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            resolved_old = resolve_sheet_name(old_name, list(wb.sheetnames))
            if any(s.lower() == clean_new.lower() and s != resolved_old for s in wb.sheetnames):
                raise ValueError(f"Worksheet '{clean_new}' already exists")

            ws = wb[resolved_old]
            affected_sheets: List[str] = [ws.title]
            if resolved_old != clean_new:
                if resolved_old.lower() == clean_new.lower():
                    ws.title = f"_tmp_{uuid.uuid4().hex[:6]}"
                ws.title = clean_new
                affected_sheets = [ws.title]
                for s_ws in wb.worksheets:
                    sheet_rewritten = False
                    for cell_obj in s_ws._cells.values():
                        val = cell_obj.value
                        if isinstance(val, str) and val.startswith("=") and "!" in val:
                            updated = self._rewrite_formula_sheet_rename(val, resolved_old, ws.title)
                            if updated != val:
                                cell_obj.value = updated
                                sheet_rewritten = True
                    if sheet_rewritten and s_ws.title not in affected_sheets:
                        affected_sheets.append(s_ws.title)
                    for dv_obj in getattr(getattr(s_ws, "data_validations", None), "dataValidation", None) or []:
                        for attr_k in ("formula1", "formula2"):
                            fv = getattr(dv_obj, attr_k, None)
                            if isinstance(fv, str) and "!" in fv:
                                had_eq = fv.startswith("=")
                                pref = fv if had_eq else "=" + fv
                                upd = self._rewrite_formula_sheet_rename(pref, resolved_old, ws.title)
                                if upd != pref:
                                    setattr(dv_obj, attr_k, upd if had_eq else upd[1:])
                                    if s_ws.title not in affected_sheets:
                                        affected_sheets.append(s_ws.title)
            if resolved_old != ws.title:
                entry.setdefault("modified_sheets", set()).discard(resolved_old)
                tc_map = getattr(wb, "_m365_threaded_comments", None)
                if isinstance(tc_map, dict) and resolved_old in tc_map:
                    tc_map[ws.title] = tc_map.pop(resolved_old)
                sc_map = getattr(wb, "_m365_scenarios", None)
                if isinstance(sc_map, dict) and resolved_old in sc_map:
                    sc_map[ws.title] = sc_map.pop(resolved_old)
                ext_map = getattr(wb, "_m365_sheet_extensions", None)
                if isinstance(ext_map, dict):
                    ext_affected = rewrite_extensions_sheet_rename(
                        ext_map, resolved_old, ws.title, self._rewrite_formula_sheet_rename
                    )
                    for sh_t in ext_affected:
                        if sh_t not in affected_sheets:
                            affected_sheets.append(sh_t)
            self._sync_metadata(entry)
            await self._save_working_copy(entry, sheet_names=affected_sheets)
            names = list(wb.sheetnames)

        return {
            "status": "success",
            "workbook_id": workbook_id,
            "old_name": resolved_old,
            "new_name": ws.title,
            "worksheets": names,
        }

    async def delete_worksheet(self, workbook_id: str, sheet_name: str) -> Dict[str, Any]:
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            resolved_name = resolve_sheet_name(sheet_name, list(wb.sheetnames))
            if len(wb.worksheets) <= 1:
                raise ValueError("Cannot delete the only remaining worksheet in a workbook")

            del wb[resolved_name]
            entry.setdefault("modified_sheets", set()).discard(resolved_name)
            tc_map = getattr(wb, "_m365_threaded_comments", None)
            if isinstance(tc_map, dict):
                tc_map.pop(resolved_name, None)
            sc_map = getattr(wb, "_m365_scenarios", None)
            if isinstance(sc_map, dict):
                sc_map.pop(resolved_name, None)
            ext_map = getattr(wb, "_m365_sheet_extensions", None)
            if isinstance(ext_map, dict):
                ext_map.pop(resolved_name, None)
            del_low = resolved_name.lower()
            del_q_low = resolved_name.replace("'", "''").lower()
            affected_after_delete: List[str] = []
            for s_ws in wb.worksheets:
                for cell_obj in s_ws._cells.values():
                    val = cell_obj.value
                    if isinstance(val, str) and val.startswith("=") and "!" in val:
                        vlow = val.lower()
                        if f"{del_low}!" in vlow or f"'{del_q_low}'!" in vlow:
                            affected_after_delete.append(s_ws.title)
                            break
            self._sync_metadata(entry)
            await self._save_working_copy(entry, sheet_names=affected_after_delete or None)

        return {
            "status": "success",
            "workbook_id": workbook_id,
            "deleted_sheet": resolved_name,
            "worksheets": list(wb.sheetnames),
            "active_sheet": wb.active.title,
        }

    async def set_active_worksheet(self, workbook_id: str, sheet_name: str) -> Dict[str, Any]:
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        async with self._get_wb_lock(workbook_id):
            wb = entry["workbook_object"]
            resolved_name = resolve_sheet_name(sheet_name, list(wb.sheetnames))
            target_idx = wb.sheetnames.index(resolved_name)
            wb.active = target_idx
            if getattr(wb, "views", None):
                wb.views[0].activeTab = target_idx
            for idx, ws in enumerate(wb._sheets):
                if getattr(ws, "views", None) and getattr(ws.views, "sheetView", None):
                    ws.views.sheetView[0].tabSelected = (idx == target_idx)
            self._sync_metadata(entry)
            await self._save_working_copy(entry)
            active_title = wb.active.title
        return {
            "status": "success",
            "workbook_id": workbook_id,
            "active_sheet": active_title,
        }

    _warned_legacy_live_sync: bool = False

    @classmethod
    def get_live_sync_mode(cls, raw: Optional[str] = None) -> str:
        """Parse M365_MCP_LIVE_SYNC (or legacy OFFICE_MCP_LIVE_SYNC): 'auto' (default) | 'off'."""
        if raw is None:
            env_val = os.environ.get("M365_MCP_LIVE_SYNC")
            if env_val is None or not env_val.strip():
                legacy = os.environ.get("OFFICE_MCP_LIVE_SYNC")
                if legacy is not None and legacy.strip():
                    if not cls._warned_legacy_live_sync:
                        logger.warning(
                            "OFFICE_MCP_LIVE_SYNC is deprecated; rename it to M365_MCP_LIVE_SYNC."
                        )
                        cls._warned_legacy_live_sync = True
                    env_val = legacy
            val = (env_val or "auto").strip().lower()
        else:
            val = raw.strip().lower()
        if not val or val in ("auto", "on", "true", "1", "yes"):
            return "auto"
        if val in ("off", "false", "0", "no", "none"):
            return "off"
        logger.warning(
            f"Unknown M365_MCP_LIVE_SYNC='{val}'. Falling back to 'auto'. Valid values: auto, off."
        )
        return "auto"

    def _quick_save_sanity_warnings(
        self, wb: Workbook, target_sheets: Optional[set[str]] = None
    ) -> List[str]:
        """Fast (~1-2ms) post-build linter run during save_workbook; returns [] when workbook is clean."""
        warnings: List[str] = []
        error_tokens = {"#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"}
        ref_warnings: List[str] = []

        sheet_macro_max: Dict[str, float] = {}
        sheet_macro_min: Dict[str, float] = {}

        for ws in wb.worksheets:
            if target_sheets is not None and ws.title not in target_sheets:
                continue
            lay = analyze_worksheet_layout(ws)
            non_empty = 0
            unformatted_nums = 0
            total_nums = 0
            unformatted_formulas = 0
            total_formulas_ws = 0
            sheet_errors: List[str] = []
            circular_refs: List[str] = []
            invalid_formulas: List[str] = []
            sign_warnings: List[str] = []
            fragile_col_refs: List[str] = []
            max_r = ws.max_row or 0
            max_c = ws.max_column or 0
            # Sparse cell iteration via ws._cells prevents ghost 1,048,576-row hang & empty Cell allocation
            cells_dict = getattr(ws, "_cells", None)
            if isinstance(cells_dict, dict):
                populated_cells = [
                    (r, c, cobj)
                    for (r, c), cobj in sorted(list(cells_dict.items()))
                    if cobj is not None and cobj.value is not None
                ]
            else:
                populated_cells = [
                    (r, c, ws.cell(row=r, column=c))
                    for r in range(1, max_r + 1)
                    for c in range(1, max_c + 1)
                    if ws.cell(row=r, column=c).value is not None
                ]
            for r, c, cell in populated_cells:
                    val = cell.value
                    if val is None:
                        continue
                    non_empty += 1
                    blk = lay.block_at(r, c)
                    if isinstance(val, str):
                        s = val.strip()
                        if s in error_tokens:
                            sheet_errors.append(f"{ws.title}!{cell.coordinate} ({s})")
                        elif s.startswith("="):
                            total_formulas_ws += 1
                            nf = (cell.number_format or "").strip()
                            if not nf or nf == "General":
                                unformatted_formulas += 1
                            ref_warnings.extend(
                                self._inspect_formula_sheet_refs(
                                    wb, s, cell_ref=f"{ws.title}!{cell.coordinate}"
                                )
                            )
                            # Strip quoted string literals before structural formula checks
                            s_no_str = re.sub(r'"[^"]*"', '""', s)
                            # Self-referencing circular formula check (strip cross-sheet refs first so e.g. Summary!B2 = SUM(Assumptions!A1:B2) is not flagged)
                            col_let = get_column_letter(c)
                            if self._has_same_sheet_self_reference(s_no_str, col_let, r):
                                circular_refs.append(f"{ws.title}!{cell.coordinate} ({s})")
                            # Invalid 1-argument NPV(...) check (causes Excel Parameter error -50 on open)
                            if self._has_invalid_1arg_npv(s_no_str):
                                invalid_formulas.append(
                                    f"{ws.title}!{cell.coordinate} ({s} — NPV() requires >=2 arguments: NPV(rate, values))"
                                )
                            # Invalid backslash-escaped \" or standalone single-quoted string literals
                            if has_invalid_excel_formula_quotes(s):
                                invalid_formulas.append(
                                    f"{ws.title}!{cell.coordinate} ({s} — invalid quote syntax in formula)"
                                )
                            # Exponentiation against a non-numeric text header cell (e.g. ^C$6 where C6='Year 1' -> #VALUE!)
                            for exp_m in re.finditer(r"\^\s*\$?([A-Za-z]{1,3})\$?([1-9]\d*)(?![A-Za-z0-9_!])", s_no_str):
                                tgt_val = self._read_sparse_cell_value(ws, exp_m.group(1), exp_m.group(2))
                                if isinstance(tgt_val, str) and not tgt_val.startswith("="):
                                    invalid_formulas.append(
                                        f"{ws.title}!{cell.coordinate} (exponent ^{exp_m.group(1)}{exp_m.group(2)} references text '{tgt_val}' -> #VALUE!; use numeric header 0..N or shift-safe COLUMNS($C$6:C$6))"
                                    )
                            if (blk is None or blk.kind == "DATA_TABLE") and FRAGILE_COLUMN_OFFSET_RE.search(s_no_str):
                                fragile_col_refs.append(f"{ws.title}!{cell.coordinate}")
                            # Blank first-arg discount rate in NPV(X$Y, ...) (classic sensitivity table column shift)
                            for npv_m in re.finditer(r"(?<![A-Za-z0-9_])NPV\s*\(\s*\$?([A-Za-z]{1,3})\$?([1-9]\d*)\s*,", s_no_str, re.IGNORECASE):
                                rate_coord = f"{npv_m.group(1).upper()}{npv_m.group(2)}"
                                if self._read_sparse_cell_value(ws, npv_m.group(1), npv_m.group(2)) is None:
                                    invalid_formulas.append(
                                        f"{ws.title}!{cell.coordinate} (NPV rate {rate_coord} is blank — check column alignment)"
                                    )
                            # Bare $B$N referencing 0/blank alongside Assumptions! when Assumptions!B{N} is a non-zero input
                            if "assumptions!" in s_no_str.lower() and "assumption" not in ws.title.lower():
                                assump_ws = next((sw for sw in wb.worksheets if sw.title.lower() == "assumptions"), None)
                                if assump_ws is not None:
                                    for bare_m in re.finditer(r"(?<![A-Za-z0-9_!'])\$([A-Za-z]{1,3})\$(\d+)(?![A-Za-z0-9_:])", s_no_str):
                                        b_coord = f"{bare_m.group(1).upper()}{bare_m.group(2)}"
                                        same_v = self._read_sparse_cell_value(ws, bare_m.group(1), bare_m.group(2))
                                        assump_v = self._read_sparse_cell_value(assump_ws, bare_m.group(1), bare_m.group(2))
                                        if (same_v is None or same_v == 0) and isinstance(assump_v, (int, float)) and not isinstance(assump_v, bool) and assump_v != 0:
                                            invalid_formulas.append(
                                                f"{ws.title}!{cell.coordinate} (bare '${bare_m.group(1)}${bare_m.group(2)}' is {same_v} on '{ws.title}' while Assumptions!{b_coord}={assump_v} — missing 'Assumptions!' prefix?)"
                                            )
                            # Layout-agnostic cash-flow outflow sign-inversion warning (works on ANY row/col)
                            lcol = blk.label_col if blk is not None else 1
                            if c > lcol:
                                lcell = cells_dict.get((r, lcol)) if isinstance(cells_dict, dict) else ws.cell(row=r, column=lcol)
                                rlbl = str((lcell.value if lcell is not None else "") or "").strip()
                                if rlbl.startswith("-") and re.match(
                                    r"^=\s*(?:'[^']+'!|[A-Za-z_][A-Za-z0-9_]*!)?\$?[A-Za-z]{1,3}\$?\d+$",
                                    s,
                                ):
                                    sign_warnings.append(
                                        f"{ws.title}!{cell.coordinate} ('{rlbl}' has positive direct link '{s}' — cash outflows should normally be negative '=-...')"
                                    )
                    elif isinstance(val, (int, float)) and not isinstance(val, bool):
                        # Skip header rows / account-code columns when checking formatting or magnitude
                        is_hdr_or_code = (
                            blk is not None
                            and (
                                r in blk.header_rows
                                or r in blk.subheader_rows
                                or c <= blk.label_col
                            )
                        )
                        if not is_hdr_or_code:
                            abs_v = abs(val)
                            if abs_v >= 1000 or (0 < abs_v < 1):
                                total_nums += 1
                                nf = (cell.number_format or "").strip()
                                if not nf or nf == "General":
                                    unformatted_nums += 1
                            # Track macro monetary literals per sheet for 1,000x magnitude-mismatch detection
                            lcol = blk.label_col if blk is not None else 1
                            rlbl_low = str(ws.cell(row=r, column=lcol).value or "").strip().lower()
                            if (
                                abs_v >= 5
                                and not is_per_unit_label(rlbl_low)
                                and not any(kw in rlbl_low for kw in NON_CURRENCY_SCALE_KEYWORDS)
                                and not is_pct_label(rlbl_low)
                                and (blk is None or blk.kind != "MATRIX_TABLE")
                            ):
                                sheet_macro_max[ws.title] = max(sheet_macro_max.get(ws.title, 0.0), float(abs_v))
                                prev_min = sheet_macro_min.get(ws.title)
                                sheet_macro_min[ws.title] = float(abs_v) if prev_min is None else min(prev_min, float(abs_v))

            if non_empty == 0:
                warnings.append(f"Worksheet '{ws.title}' is empty.")
            if sheet_errors:
                warnings.append(f"Excel error tokens found: {', '.join(sheet_errors[:5])}.")
            if circular_refs:
                warnings.append(f"Self-referencing circular formulas found: {', '.join(circular_refs[:5])}.")
            if invalid_formulas:
                warnings.append(f"Invalid formula syntax found: {', '.join(invalid_formulas[:5])}.")
            if sign_warnings:
                warnings.append(f"Possible outflow sign error: {', '.join(sign_warnings[:3])}.")
            if fragile_col_refs:
                warnings.append(
                    f"Position-fragile COLUMN()-offset formula(s) on '{ws.title}' ({', '.join(fragile_col_refs[:4])}): "
                    "bare COLUMN()-offset breaks when a margin column is inserted; reference the numeric period header cell (e.g. C$6) or shift-safe COLUMNS($C$6:C$6) instead."
                )
            if (unformatted_nums >= 4 and total_nums > 0 and (unformatted_nums / total_nums) >= 0.8) or (
                unformatted_formulas >= 6 and total_formulas_ws > 0 and (unformatted_formulas / total_formulas_ws) >= 0.8
            ):
                warnings.append(
                    f"Sheet '{ws.title}' has unformatted numeric/formula cells still in 'General' format; "
                    "call batch_format_workbook(auto_color_financial_model=true, auto_fit_columns=true) with currency/percent formats."
                )
            if any(kw in ws.title.lower() for kw in ("chart", "graph")) and len(getattr(ws, "_charts", [])) == 0:
                warnings.append(
                    f"Worksheet '{ws.title}' has 0 charts; call create_chart(...) before finalizing."
                )
            if (
                non_empty >= 4
                and total_formulas_ws == 0
                and any(kw in ws.title.lower() for kw in ("sensitivity", "dcf", "valuation", "cash flow", "income statement", "balance sheet"))
            ):
                warnings.append(
                    f"Worksheet '{ws.title}' has 0 formulas; populate calculated cells with dynamic Excel formulas before saving."
                )
            # Detect exact-share-count (>=1M) mixed with $M-scaled monetary inputs (<10K) on Assumptions
            sparse_ws = ws._cells
            if any(kw in ws.title.lower() for kw in ("assumption", "input", "driver")):
                max_shares = 0.0
                max_money_in = 0.0
                for (r_i, c_i), c_obj in list(sparse_ws.items()):
                    v_i = c_obj.value
                    if isinstance(v_i, (int, float)) and not isinstance(v_i, bool) and abs(v_i) > 0:
                        blk_i = lay.block_at(r_i, c_i)
                        lbl_col = blk_i.label_col if blk_i is not None else max(1, c_i - 1)
                        lbl_cell = sparse_ws.get((r_i, lbl_col))
                        lbl_i = str((lbl_cell.value if lbl_cell is not None else None) or "").strip().lower()
                        if "share" in lbl_i:
                            max_shares = max(max_shares, abs(float(v_i)))
                        elif any(k in lbl_i for k in ("revenue", "debt", "cash", "capex", "lease", "minority", "salvage")):
                            if not is_pct_label(lbl_i):
                                max_money_in = max(max_money_in, abs(float(v_i)))
                if max_shares >= 1_000_000 and 0 < max_money_in < 10_000:
                    warnings.append(
                        f"Magnitude mismatch on '{ws.title}': Diluted Shares is stored as exact count ({int(max_shares):,}) "
                        f"while monetary inputs (max={max_money_in:g}) appear to be in $M — store ALL monetary inputs in exact base currency "
                        f"(e.g. 120000000 instead of 120) so Share Price = Equity / Shares is not off by 1,000,000x."
                    )
            # Flag multi-row numeric/formula tables whose label column (Col A) is completely blank
            for blk in lay.data_blocks():
                if blk.kind == "DATA_TABLE" and (blk.max_row - blk.min_row) >= 4 and blk.max_col >= 3:
                    data_rows_blk = [ri for ri in range(blk.min_row + 1, blk.max_row + 1) if ri not in blk.header_rows]
                    if len(data_rows_blk) >= 4:
                        labeled_cnt = sum(
                            1 for ri in data_rows_blk
                            if (lc_obj := sparse_ws.get((ri, blk.label_col))) is not None and lc_obj.value not in (None, "")
                        )
                        if labeled_cnt == 0:
                            warnings.append(
                                f"Worksheet '{ws.title}' table R{blk.min_row}:R{blk.max_row} has {len(data_rows_blk)} numeric/formula rows "
                                f"with missing row labels in column {get_column_letter(blk.label_col)}."
                            )
            if max_c >= 2 and non_empty >= 4:
                label_cols = {b.label_col for b in lay.data_blocks()} or {1}
                has_long_label = any(
                    c_i in label_cols
                    and (r_i, c_i) not in lay.overflow_banner_cells
                    and len(str(c_obj.value or "")) > 11
                    for (r_i, c_i), c_obj in sparse_ws.items()
                )
                if max_c >= 3 or has_long_label:
                    has_any_width = any(
                        (
                            (cd := ws.column_dimensions.get(get_column_letter(ci))) is not None
                            and cd.width is not None
                        )
                        for ci in range(1, max_c + 1)
                    )
                    if not has_any_width:
                        warnings.append(
                            f"Worksheet '{ws.title}' has no column widths set (labels may clip); "
                            "pass auto_fit_columns=true in batch_format_workbook."
                        )

        # IMP-001 Safeguard: Detect cross-sheet 1,000x / 1,000,000x magnitude mismatch
        # (e.g., Assumptions stored as 25,000,000 while a statement tab hardcodes -25 in $M)
        if len(sheet_macro_max) >= 2:
            overall_max = max(sheet_macro_max.values())
            if overall_max >= 1_000_000:
                for sh_name, sh_max in sheet_macro_max.items():
                    if 5 <= sh_max <= 500 and (overall_max / sh_max) >= 10_000:
                        warnings.append(
                            f"Possible magnitude mismatch: '{sh_name}' has macro numeric literals around {sh_max:g} "
                            f"while another sheet uses full units around {overall_max:,.0f} — verify consistent units!"
                        )

        if ref_warnings:
            warnings.extend(ref_warnings[:5])
        return warnings

    async def save_workbook(
        self,
        workbook_id: Optional[str] = None,
        file_path: Optional[str] = None,
        format: str = "xlsx",
        sheet_name: Optional[str] = None,
        close_after_save: bool = False,
        warnings_scope: str = "modified",
        recalc_after_save: bool = False,
        keep_open: bool = True,
        check_ranges: Optional[List[Dict[str, Any]]] = None,
        assert_checks: Optional[List[Dict[str, Any]]] = None,
    ) -> Dict[str, Any]:
        """Save workbook in-place or to a new path (.xlsx, .xlsm, .csv, .pdf), optionally chaining live Excel recalc & checks.

        Args:
            close_after_save: Close the in-memory workbook handle immediately after saving cleanly.
            warnings_scope: 'modified' (default: lint only session-modified sheets on opened workbooks,
                or all sheets on newly created workbooks), 'all' (lint every sheet), or 'none'.
            recalc_after_save: Chain live Excel recalculation + cache persistence right after saving .xlsx/.xlsm.
            keep_open: When recalc_after_save=True, keep the workbook open in live Excel (True) or close it after recalc (False).
            check_ranges: Optional ranges to read back during recalc_after_save=True.
            assert_checks: Optional declarative tie-out assertions evaluated during recalc_after_save=True.
        """
        scope_norm = str(warnings_scope or "modified").strip().lower()
        if scope_norm not in ("modified", "all", "none"):
            raise ValueError(
                f"Invalid warnings_scope='{warnings_scope}'. Allowed values: 'modified', 'all', 'none'."
            )
        workbook_id = self._resolve_workbook_id(workbook_id)
        entry = self._get_entry(workbook_id)
        workbook_id = entry["metadata"]["workbook_id"]
        wb = entry["workbook_object"]
        fmt = format.lower().lstrip(".")
        if fmt not in ("xlsx", "xlsm", "csv", "pdf"):
            raise ValueError(f"Unsupported format: '{format}'. Supported: xlsx, xlsm, csv, pdf.")
        if recalc_after_save and fmt not in ("xlsx", "xlsm"):
            raise ValueError(
                f"recalc_after_save=True is only supported for 'xlsx' and 'xlsm' saves (got format='{fmt}')."
            )
        if (check_ranges or assert_checks) and not recalc_after_save:
            raise ValueError(
                "check_ranges and assert_checks on save_workbook require recalc_after_save=True."
            )
        if recalc_after_save:
            from utils.config import DEFAULT_CONFIG as _DEF_CFG

            if not _DEF_CFG.get("enable_applescript", True) or self.applescript is None:
                raise RuntimeError(
                    "recalc_after_save=True requires live AppleScript automation (M365_MCP_ENABLE_APPLESCRIPT=true)."
                )

        if file_path:
            save_path = resolve_file_path(file_path, must_exist=False, for_write=True)
        else:
            if entry["metadata"].get("is_temporary", True):
                raise ValueError(
                    "Workbook has no saved path yet; provide file_path to save."
                )
            save_path = assert_safe_write_path(Path(entry["working_path"]))
            if fmt in ("csv", "pdf") and save_path.suffix.lower() != f".{fmt}":
                save_path = assert_safe_write_path(save_path.with_suffix(f".{fmt}"))

        if not save_path.suffix:
            save_path = assert_safe_write_path(
                save_path.with_suffix(f".{fmt}"), raw_input=file_path
            )

        if fmt in ("xlsx", "xlsm"):
            target_ext = save_path.suffix.lower()
            has_vba = bool(entry["metadata"].get("keep_vba") or getattr(wb, "vba_archive", None))
            if target_ext == ".xlsm" and not has_vba:
                raise ValueError(
                    "Cannot save a non-macro workbook as '.xlsm' (Excel rejects .xlsm without a VBA archive). "
                    "Save as format='xlsx' with a '.xlsx' filename."
                )
            if target_ext == ".xlsx" and has_vba:
                raise ValueError(
                    "Workbook contains VBA macros (.xlsm); save with format='xlsm' and a '.xlsm' filename "
                    "so Excel can open it and preserve macros."
                )
        save_path.parent.mkdir(parents=True, exist_ok=True)

        if fmt in ("xlsx", "xlsm"):
            from utils.config import DEFAULT_CONFIG

            live_sync_mode = self.get_live_sync_mode() if DEFAULT_CONFIG.get("enable_applescript", True) else "off"
            reloaded_in_excel = False
            view_restored = False
            live_sync_warning: Optional[str] = None
            open_live_wb: Optional[Dict[str, Any]] = None
            captured_view: Dict[str, Any] = {}
            live_dirty_flag_recalc_only = False

            if live_sync_mode == "auto" or recalc_after_save:
                if self.applescript is not None and DEFAULT_CONFIG.get("enable_applescript", True):
                    try:
                        open_live_wb = await self.applescript.find_open_excel_workbook_by_path(
                            str(save_path)
                        )
                    except (TimeoutError, PermissionError):
                        raise
                    except Exception as exc:
                        live_sync_warning = f"Could not check live Excel open state: {exc}"
                        logger.warning(live_sync_warning)

                if open_live_wb is not None:
                    wb_live_name = open_live_wb.get("name") or save_path.name
                    if not open_live_wb.get("saved", False):
                        has_real_edits = True
                        diff_reason = ""
                        checker = getattr(self.applescript, "has_real_live_excel_edits", None)
                        if callable(checker):
                            has_real_edits, diff_reason = await checker(
                                str(save_path), workbook_name=wb_live_name
                            )
                        if has_real_edits:
                            detail = f" ({diff_reason})" if diff_reason else ""
                            raise RuntimeError(
                                f"File '{wb_live_name}' is currently open in Microsoft Excel with unsaved "
                                f"manual changes{detail}. Save in Excel first (Cmd+S or excel_live_save) before "
                                "running save_workbook so your unsaved edits are not lost."
                            )
                        live_dirty_flag_recalc_only = True
                    try:
                        captured_view = await self.applescript.capture_excel_workbook_view_state(
                            wb_live_name
                        )
                        await self.applescript.close_excel_workbook(
                            workbook_name=wb_live_name, save_changes="no"
                        )
                    except (TimeoutError, PermissionError):
                        raise
                    except Exception as exc:
                        if type(exc).__name__ == "FocusCollisionError":
                            raise
                        live_sync_warning = (
                            f"Excel has '{wb_live_name}' open but could not auto-close it "
                            f"(close & reopen Excel to see updates): {exc}"
                        )
                        logger.warning(live_sync_warning)
                        open_live_wb = None

            async with self._get_wb_lock(workbook_id):
                if workbook_id not in self.active_workbooks:
                    raise ValueError(f"Workbook '{workbook_id}' was closed before save could complete.")
                if scope_norm == "none":
                    lint_targets: Optional[set[str]] = set()
                elif scope_norm == "all" or entry.get("is_new_workbook"):
                    lint_targets = None
                else:
                    lint_targets = set(entry.get("modified_sheets") or set())

                def _prepare_and_save() -> List[str]:
                    warnings_local = (
                        []
                        if (lint_targets is not None and len(lint_targets) == 0)
                        else self._quick_save_sanity_warnings(wb, target_sheets=lint_targets)
                    )
                    atomic_save_via_temp(
                        lambda tmp_p: self._save_workbook_ooxml(wb, tmp_p), save_path
                    )
                    return warnings_local

                sanity_warnings = await asyncio.to_thread(_prepare_and_save)
                entry["working_path"] = save_path
                entry["metadata"]["file_path"] = str(save_path)
                entry["metadata"]["is_temporary"] = False
                entry["dirty"] = False
                entry.setdefault("modified_sheets", set()).clear()
                entry.pop("_eval_cache", None)
            logger.info(f"Saved workbook to {save_path}")

            reopen_timed_out = False
            recalc_result: Optional[Dict[str, Any]] = None
            focus_blocked_recalc = False
            if recalc_after_save:
                if not DEFAULT_CONFIG.get("enable_applescript", True) or self.applescript is None:
                    raise RuntimeError(
                        "recalc_after_save=True requires live AppleScript automation (M365_MCP_ENABLE_APPLESCRIPT=true)."
                    )
                try:
                    recalc_result = await self.applescript.recalc_and_save_live_excel(
                        file_path=str(save_path),
                        check_ranges=check_ranges,
                        assert_checks=assert_checks,
                        close_after=(not bool(keep_open)),
                    )
                    reloaded_in_excel = bool(keep_open)
                    if keep_open and captured_view:
                        reopened_name = recalc_result.get("workbook_name") or save_path.name
                        try:
                            view_restored = await self.applescript.restore_excel_workbook_view_state(
                                reopened_name, captured_view
                            )
                        except Exception as view_exc:
                            logger.warning(f"Non-fatal view-state restore failure after recalc_after_save: {view_exc}")
                except TimeoutError as exc:
                    reopen_timed_out = True
                    live_sync_warning = (
                        f"Saved to disk cleanly, but live Excel recalculation timed out on '{save_path.name}' "
                        f"(likely waiting on a macOS 'Grant Access' or modal dialog): {exc}"
                    )
                    logger.warning(live_sync_warning)
                except Exception as exc:
                    if type(exc).__name__ == "FocusCollisionError":
                        focus_blocked_recalc = True
                        live_sync_warning = (
                            f"Saved to disk cleanly, but skipped live recalculation of '{save_path.name}' "
                            f"to avoid stealing keyboard focus from '{getattr(exc, 'active_document', 'your active workbook')}' "
                            "in Microsoft Excel."
                        )
                        logger.warning(live_sync_warning)
                    else:
                        raise
            elif open_live_wb is not None:
                try:
                    reopen_res = await self.applescript.open_excel_file(
                        str(save_path), read_only=False, activate=False
                    )
                    reloaded_in_excel = True
                    reopened_name = reopen_res.get("workbook_name") or save_path.name
                    if captured_view:
                        view_restored = await self.applescript.restore_excel_workbook_view_state(
                            reopened_name, captured_view
                        )
                except TimeoutError as exc:
                    reopen_timed_out = True
                    live_sync_warning = (
                        f"Saved to disk cleanly, but Microsoft Excel timed out auto-reopening '{save_path.name}' "
                        f"(likely waiting on a macOS 'Grant Access' or modal dialog): {exc}"
                    )
                    logger.warning(live_sync_warning)
                except Exception as exc:
                    if type(exc).__name__ == "FocusCollisionError":
                        live_sync_warning = (
                            f"Saved to disk cleanly, but skipped auto-reopening '{save_path.name}' "
                            f"to avoid stealing keyboard focus from '{getattr(exc, 'active_document', 'your active workbook')}' "
                            "in Microsoft Excel."
                        )
                    else:
                        live_sync_warning = (
                            f"Saved to disk cleanly, but could not auto-reopen in Excel: {exc}"
                        )
                    logger.warning(live_sync_warning)

            out: Dict[str, Any] = {
                "status": "success",
                "workbook_id": workbook_id,
                "file_path": str(save_path),
                "format": fmt,
            }
            if live_dirty_flag_recalc_only:
                out["live_dirty_flag_recalc_only"] = True
            if reloaded_in_excel:
                out["reloaded_in_excel"] = True
                out["view_restored"] = view_restored
            if recalc_result is not None:
                out["recalculated"] = True
                out["live_closed"] = bool(recalc_result.get("closed", False))
                out["error_count"] = recalc_result.get("error_count", 0)
                out["clipped_count"] = recalc_result.get("clipped_count", 0)
                if recalc_result.get("error_cells"):
                    out["error_cells"] = recalc_result["error_cells"]
                if recalc_result.get("clipped_cells"):
                    out["clipped_cells"] = recalc_result["clipped_cells"]
                if "check_results" in recalc_result:
                    out["check_results"] = recalc_result["check_results"]
                if "assertions" in recalc_result:
                    out["assertions"] = recalc_result["assertions"]
            if live_sync_warning:
                out["live_sync_warning"] = live_sync_warning
            if reopen_timed_out or focus_blocked_recalc:
                out["awaiting_user_action"] = True
                out["hint"] = (
                    "HARD STOP IMMEDIATELY: the file saved to disk, but Microsoft Excel is likely waiting on a "
                    "macOS 'Grant Access' / modal dialog or focus clearance. Do NOT run live reads or downstream steps; "
                    "ask the user to resolve Excel and reply 'continue'."
                )
            if sanity_warnings:
                out["sanity_warnings"] = sanity_warnings
                out["warning_count"] = len(sanity_warnings)
                out["attention_required"] = True
                out["next_step"] = "Resolve sanity_warnings (fix formulas, formatting, column widths, or missing charts) BEFORE calling excel_live_open."
            if get_client_project_dir() is not None and not is_within_trusted_project_dir(save_path):
                out["grant_access_notice"] = (
                    "Saved outside the active Project Working Folder; opening this file live in Microsoft Excel "
                    "may prompt the user for macOS Grant Access."
                )
            if close_after_save and not reopen_timed_out and not focus_blocked_recalc:
                await self.close_workbook(workbook_id)
                out["closed_after_save"] = True
            return sanitize_for_json(out)

        if fmt == "csv":
            async with self._get_wb_lock(workbook_id):
                ws = self._get_sheet(entry, sheet_name)
                working_path: Path = entry["working_path"]
                can_read_cache = (
                    not entry.get("dirty")
                    and working_path.exists()
                    and working_path.suffix.lower() in (".xlsx", ".xlsm")
                )

                def _export_csv() -> int:
                    populated = [
                        (r, c)
                        for (r, c), cell_obj in ws._cells.items()
                        if cell_obj.value is not None
                    ]
                    if not populated:
                        atomic_save_via_temp(lambda p: Path(p).write_text("", encoding="utf-8"), save_path)
                        return 0
                    max_r = max(r for r, _ in populated)
                    max_c = max(c for _, c in populated)
                    wb_eval = None
                    ws_eval = None
                    if can_read_cache:
                        try:
                            wb_eval, _ = load_workbook_scenario_safe(
                                working_path, data_only=True, read_only=True
                            )
                            if ws.title in wb_eval.sheetnames:
                                ws_eval = wb_eval[ws.title]
                        except Exception:
                            wb_eval = None
                    try:
                        eval_grid: Dict[tuple[int, int], Any] = {}
                        if ws_eval is not None:
                            for r_idx, row_vals in enumerate(
                                ws_eval.iter_rows(min_row=1, max_row=max_r, min_col=1, max_col=max_c, values_only=True),
                                start=1,
                            ):
                                for c_idx, val in enumerate(row_vals, start=1):
                                    if val is not None:
                                        eval_grid[(r_idx, c_idx)] = val

                        def _save_fn(tmp_p: str) -> None:
                            with open(tmp_p, "w", encoding="utf-8", newline="") as f:
                                writer = csv.writer(f)
                                for r_idx in range(1, max_r + 1):
                                    out_row = []
                                    for c_idx in range(1, max_c + 1):
                                        c_obj = ws._cells.get((r_idx, c_idx))
                                        v = c_obj.value if c_obj is not None else None
                                        if isinstance(v, str) and v.startswith("=") and (r_idx, c_idx) in eval_grid:
                                            v = eval_grid[(r_idx, c_idx)]
                                        out_row.append("" if v is None else v)
                                    writer.writerow(out_row)

                        atomic_save_via_temp(_save_fn, save_path)
                        return max_r
                    finally:
                        if wb_eval is not None:
                            try:
                                wb_eval.close()
                            except (OSError, AttributeError):
                                pass

                rows_exported = await asyncio.to_thread(_export_csv)
            out_csv: Dict[str, Any] = {
                "status": "success",
                "workbook_id": workbook_id,
                "sheet_name": ws.title,
                "file_path": str(save_path),
                "format": "csv",
                "rows_exported": rows_exported,
            }
            if close_after_save:
                await self.close_workbook(workbook_id)
                out_csv["closed_after_save"] = True
            return out_csv

        if fmt == "pdf":
            from utils.config import DEFAULT_CONFIG

            if not DEFAULT_CONFIG.get("enable_applescript", True):
                raise RuntimeError(
                    "PDF export requires Microsoft Excel AppleScript automation, which is disabled "
                    "(M365_MCP_ENABLE_APPLESCRIPT=false). Save as 'xlsx' or 'csv', or enable AppleScript."
                )
            pdf_staging: Optional[Path] = None
            source_for_pdf = Path(entry["working_path"])
            in_trusted_project = is_within_trusted_project_dir(save_path)
            needs_staging = (
                entry.get("dirty")
                or entry["metadata"].get("is_temporary", True)
                or not source_for_pdf.exists()
                or (in_trusted_project and not is_within_trusted_project_dir(source_for_pdf))
            )
            if not needs_staging:
                open_existing = await self.applescript.find_open_excel_workbook_by_path(str(source_for_pdf))
                if open_existing is not None and not open_existing.get("saved", True):
                    wb_pdf_name = open_existing.get("name") or source_for_pdf.name
                    has_real_edits = True
                    diff_reason = ""
                    checker = getattr(self.applescript, "has_real_live_excel_edits", None)
                    if callable(checker):
                        has_real_edits, diff_reason = await checker(
                            str(source_for_pdf), workbook_name=wb_pdf_name
                        )
                    if has_real_edits:
                        detail = f" ({diff_reason})" if diff_reason else ""
                        raise RuntimeError(
                            f"File '{wb_pdf_name}' is currently open in Microsoft Excel "
                            f"with unsaved manual changes{detail}. Save in Excel first (Cmd+S or excel_live_save) before exporting PDF."
                        )
            live_name = ""
            was_already_open = True
            try:
                if needs_staging:
                    ext = ".xlsm" if entry["metadata"].get("keep_vba") else ".xlsx"
                    stage_dir = save_path.parent if in_trusted_project else self.temp_dir
                    stage_prefix = ".m365_pdf_stage_" if in_trusted_project else "pdf_stage_"
                    pdf_staging = stage_dir / f"{stage_prefix}{uuid.uuid4()}{ext}"
                    async with self._get_wb_lock(workbook_id):
                        await asyncio.to_thread(self._save_workbook_ooxml, wb, pdf_staging)
                    source_for_pdf = pdf_staging
                open_res = await self.applescript.open_excel_file(
                    str(source_for_pdf),
                    read_only=not in_trusted_project,
                    activate=False,
                )
                live_name = open_res["workbook_name"]
                was_already_open = bool(open_res.get("already_open"))
                if sheet_name:
                    await self.applescript.activate_live_excel_worksheet(
                        sheet_name=sheet_name, workbook_name=live_name
                    )
                await self.applescript.save_excel_workbook(
                    workbook_name=live_name,
                    file_path=str(save_path),
                    file_format="pdf",
                )
            finally:
                if not was_already_open and live_name:
                    try:
                        await self.applescript.close_excel_workbook(
                            workbook_name=live_name, save_changes="no"
                        )
                    except Exception as exc:
                        logger.debug(f"Cleanup close_excel_workbook skipped for '{live_name}': {exc}")
                if pdf_staging and pdf_staging.exists():
                    try:
                        pdf_staging.unlink()
                    except OSError:
                        pass
            out_pdf: Dict[str, Any] = {
                "status": "success",
                "workbook_id": workbook_id,
                "file_path": str(save_path),
                "format": "pdf",
                "method": "applescript_export",
            }
            if close_after_save:
                await self.close_workbook(workbook_id)
                out_pdf["closed_after_save"] = True
            return out_pdf

        raise ValueError(f"Unsupported format: '{format}'. Supported: xlsx, xlsm, csv, pdf.")

    async def list_workbooks(self) -> List[Dict[str, Any]]:
        return [
            sanitize_for_json(data["metadata"])
            for data in self._visible_entries(self.active_workbooks).values()
        ]
