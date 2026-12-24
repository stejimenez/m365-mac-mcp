"""
Word Controller for Microsoft 365 for Mac MCP (m365-mac-mcp).

Provides full, non-blocking file-level read-write operations for Microsoft Word
(.docx, and .doc via live Word conversion) using python-docx, plus optional
live Word integration (PDF/RTF/TXT export & open-in-app) via AppleScriptBridge.
"""

import asyncio
import atexit
from contextlib import asynccontextmanager
from contextvars import ContextVar
import copy
import io
import re
import shutil
import time
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from lxml import etree

from charts.word_charts import WordChartManager
from integrations.applescript_bridge import AppleScriptBridge
from utils.config import (
    DEFAULT_CONFIG,
    assert_safe_zip_size,
    get_temp_root,
    open_office_template,
    resolve_template_with_profile,
)
from utils.handle_store import HandleLockMixin
from utils.logger import setup_logger
from utils.ooxml_preserve import reconcile_ooxml_package, snapshot_ooxml_package
from utils.validators import (
    assert_safe_write_path,
    atomic_save_via_temp,
    get_client_project_dir,
    is_within_trusted_project_dir,
    normalize_bcp47_language,
    resolve_file_path,
    sanitize_for_json,
)
from utils.word_ooxml import (
    audit_docx_static,
    build_reference_sdt,
    find_or_bookmark_target,
    format_citation_placeholder,
    get_paragraph_bookmark_name,
    insert_block_element_at,
    insert_field_in_paragraph,
    upsert_bibliography_sources,
    wrap_paragraph_with_bookmark,
)

logger = setup_logger(__name__)

_HELD_DOC_LOCKS: ContextVar[frozenset] = ContextVar("_HELD_DOC_LOCKS", default=frozenset())


class WordController(HandleLockMixin):
    """Controller for Word file-level read-write operations with optional live Word hooks."""

    def __init__(self, max_documents: int = 20, applescript: Optional[AppleScriptBridge] = None):
        self.applescript = applescript or AppleScriptBridge()
        self.active_documents: Dict[str, Dict[str, Any]] = {}
        self.max_documents = max_documents
        self.temp_dir = get_temp_root() / "word"
        self.temp_dir.mkdir(parents=True, exist_ok=True)
        self._owned_temp_files: set[Path] = set()
        self.charts = WordChartManager(self)
        self._init_handle_locks()
        atexit.register(self._cleanup_temp_files)

    @asynccontextmanager
    async def _doc_lock(self, document_id: str):
        """Task-local re-entrant document lock so batch_edit holds the handle lock once without deadlocking."""
        held = _HELD_DOC_LOCKS.get()
        if document_id in held:
            yield
            return
        async with self._get_handle_lock(document_id):
            tok = _HELD_DOC_LOCKS.set(held | {document_id})
            try:
                yield
            finally:
                _HELD_DOC_LOCKS.reset(tok)

    def _cleanup_temp_files(self) -> None:
        """Remove controller-owned temporary files on shutdown."""
        for path in list(self._owned_temp_files):
            try:
                if path.exists():
                    path.unlink()
            except OSError:
                pass
            self._owned_temp_files.discard(path)

    def _evict_if_needed(self) -> None:
        """Keep active document count bounded; never silently destroy dirty unsaved documents."""
        def _on_evict(evict_id: str, entry: Dict[str, Any]) -> None:
            temp_path = entry.get("temp_file")
            if temp_path and temp_path in self._owned_temp_files:
                try:
                    if temp_path.exists():
                        temp_path.unlink()
                except OSError:
                    pass
                self._owned_temp_files.discard(temp_path)
            logger.info(f"Evicted in-memory Word document {evict_id} to stay within limit ({self.max_documents})")

        self._evict_clean_handle(
            store=self.active_documents,
            max_items=self.max_documents,
            plural_noun="Word documents",
            save_hint="Call save_document or close_document before opening/creating another document.",
            on_evict=_on_evict,
        )

    def _resolve_document_id(self, document_id: Optional[str]) -> str:
        """Resolve an optional document_id (auto-selects when exactly 1 document is active)."""
        return self._resolve_optional_handle_id(
            store=self.active_documents,
            raw_id=document_id,
            not_found_msg="Document '{hid}' not found. Open or create a document first.",
            empty_msg="No active Word document found. Call create_document or open_document first.",
            multi_msg_fn=lambda: (
                f"Multiple Word documents are active ({len(self._visible_entries(self.active_documents))}). Pass document_id explicitly."
            ),
        )

    def _get_entry(self, document_id: Optional[str]) -> Dict[str, Any]:
        resolved = self._resolve_document_id(document_id)
        return self.active_documents[resolved]

    async def _save_working_copy(self, entry: Dict[str, Any]) -> None:
        """Mark document dirty and defer disk serialization until save_document/export."""
        entry["dirty"] = True

    # ------------------------------------------------------------------
    # Create / Open / Close
    # ------------------------------------------------------------------

    async def create_document(
        self,
        title: str = "New Document",
        template_path: Optional[str] = None,
        add_title_heading: bool = False,
        open_in_word: bool = False,
        template_profile: Optional[str] = None,
        working_dir: Optional[str] = None,
        language: Optional[str] = None,
        defaults: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        """Create a new Word document (.docx)."""
        self._evict_if_needed()
        document_id = str(uuid.uuid4())
        norm_lang = self._normalize_bcp47_language(language) if language is not None else None

        tpl, matched_profile = resolve_template_with_profile(
            template_path,
            default_env_var="M365_MCP_WORD_TEMPLATE",
            allowed_extensions=(".docx", ".dotx"),
            template_profile=template_profile,
            working_dir=working_dir,
        )
        if tpl is not None:
            tpl_source = await asyncio.to_thread(open_office_template, tpl)
            ooxml_snapshot = await asyncio.to_thread(snapshot_ooxml_package, tpl)
            doc = await asyncio.to_thread(Document, tpl_source)
        else:
            ooxml_snapshot = {}
            doc = Document()

        if title:
            doc.core_properties.title = title
            if add_title_heading and title != "New Document":
                doc.add_heading(title, level=1)
        if norm_lang:
            self._set_document_language(doc, norm_lang)

        doc_defaults: Dict[str, Any] = {}
        if defaults and isinstance(defaults, dict):
            doc_defaults = copy.deepcopy(defaults)
            self._apply_document_defaults(doc, doc_defaults)

        temp_file = self.temp_dir / f"{document_id}.docx"
        await asyncio.to_thread(doc.save, str(temp_file))
        self._owned_temp_files.add(temp_file)

        opened_in_app = False
        open_note: Optional[str] = None
        if open_in_word:
            # Opening unnamed /tmp UUID files in sandboxed Microsoft Word triggers macOS
            # "Grant Access" dialogs. Keep the temp file as working fallback and instruct the
            # model to save into the chat's configured workspace folder before opening live.
            open_note = (
                "Ignored open_in_word=True on unnamed temporary file to avoid macOS Word "
                "sandbox 'Grant Access' prompts. Save the document first with save_document into "
                "the chat's configured workspace folder (or ~/Desktop / ~/Documents), then call "
                "word_live_open."
            )
            logger.info(open_note)

        metadata = {
            "document_id": document_id,
            "title": title,
            "file_path": str(temp_file),
            "source_path": None,
            "is_temporary": True,
            "paragraph_count": len(doc.paragraphs),
            "table_count": len(doc.tables),
            "opened_in_word": opened_in_app,
            "created_at": time.time(),
        }
        if tpl is not None:
            metadata["template_used"] = str(tpl)
        if matched_profile is not None:
            metadata["template_profile"] = matched_profile["name"]
        if norm_lang:
            metadata["language"] = norm_lang
        if open_note:
            metadata["note"] = open_note

        self.active_documents[document_id] = {
            "metadata": metadata,
            "docx_object": doc,
            "working_path": temp_file,
            "temp_file": temp_file,
            "dirty": False,
            "defaults": doc_defaults,
            "ooxml_snapshot": ooxml_snapshot,
            "session_id": self._current_session_id(),
        }
        logger.info(f"Created Word document '{title}' ({document_id})")
        return sanitize_for_json(metadata)

    async def open_document(self, file_path: str) -> Dict[str, Any]:
        """Open an existing Word document (.docx, or .doc converted via Word)."""
        self._evict_if_needed()
        resolved = resolve_file_path(file_path, must_exist=True, extensions=[".docx", ".doc", ".dotx"])
        document_id = str(uuid.uuid4())
        temp_file: Optional[Path] = None

        if resolved.suffix.lower() == ".doc":
            if not DEFAULT_CONFIG.get("enable_applescript", True):
                raise RuntimeError(
                    "Opening legacy '.doc' files requires Microsoft Word AppleScript automation, which is disabled "
                    "(M365_MCP_ENABLE_APPLESCRIPT=false). Convert the file to '.docx' or enable AppleScript."
                )
            # Check if the user already has this .doc open in live Word so `save as` never hijacks
            # an open Word window or ignores unsaved manual edits.
            already_open_in_word = False
            if await self.applescript.is_app_running(self.applescript.word_app):
                for ldoc in await self.applescript.list_open_word_documents():
                    if self.applescript._matches_open_word_doc(
                        str(ldoc.get("name") or ""),
                        str(ldoc.get("full_name") or ""),
                        resolved,
                    ):
                        if not ldoc.get("saved", True):
                            raise RuntimeError(
                                f"File '{ldoc.get('name') or resolved.name}' is currently open in Microsoft Word "
                                "with unsaved manual changes. Save in Word first (Cmd+S or word_live_save) before "
                                "opening it via open_document."
                            )
                        already_open_in_word = True
                        break

            # python-docx only reads OOXML (.docx); convert legacy .doc via live Word AppleScript
            converted = self.temp_dir / f"{document_id}_converted.docx"
            staged_doc: Optional[Path] = None
            source_doc = resolved
            if already_open_in_word:
                staged_doc = self.temp_dir / f"{document_id}_source.doc"
                await asyncio.to_thread(shutil.copy2, resolved, staged_doc)
                source_doc = staged_doc

            live_name = ""
            was_already_open = False
            try:
                open_res = await self.applescript.open_word_file(str(source_doc), read_only=True, activate=False)
                live_name = open_res["document_name"]
                was_already_open = bool(open_res.get("already_open"))
                await self.applescript.save_word_document(
                    document_name=live_name,
                    file_path=str(converted),
                    file_format="docx",
                )
                doc = await asyncio.to_thread(Document, str(converted))
            except BaseException:
                if converted.exists():
                    try:
                        converted.unlink()
                    except OSError:
                        pass
                raise
            finally:
                if live_name and not was_already_open:
                    try:
                        await self.applescript.close_word_document(document_name=live_name, save_changes="no")
                    except Exception as exc:
                        logger.debug(f"Cleanup close_word_document skipped for '{live_name}': {exc}")
                if staged_doc is not None and staged_doc.exists():
                    try:
                        staged_doc.unlink()
                    except OSError:
                        pass
            working_path = converted
            temp_file = converted
            self._owned_temp_files.add(converted)
            ooxml_snapshot = await asyncio.to_thread(snapshot_ooxml_package, converted)
        elif resolved.suffix.lower() == ".dotx":
            tpl_source = await asyncio.to_thread(open_office_template, resolved)
            ooxml_snapshot = await asyncio.to_thread(snapshot_ooxml_package, resolved)
            doc = await asyncio.to_thread(Document, tpl_source)
            staged_tpl = self.temp_dir / f"{document_id}_template.docx"
            try:
                await asyncio.to_thread(doc.save, str(staged_tpl))
            except BaseException:
                if staged_tpl.exists():
                    try:
                        staged_tpl.unlink()
                    except OSError:
                        pass
                raise
            working_path = staged_tpl
            temp_file = staged_tpl
            self._owned_temp_files.add(staged_tpl)
        else:
            assert_safe_zip_size(resolved)
            ooxml_snapshot = await asyncio.to_thread(snapshot_ooxml_package, resolved)
            doc = await asyncio.to_thread(Document, str(resolved))
            working_path = resolved

        title = doc.core_properties.title or resolved.stem
        metadata = {
            "document_id": document_id,
            "title": title,
            "file_path": str(resolved),
            "source_path": str(resolved),
            "is_temporary": resolved.suffix.lower() in (".doc", ".dotx"),
            "paragraph_count": len(doc.paragraphs),
            "table_count": len(doc.tables),
            "opened_at": time.time(),
        }

        self.active_documents[document_id] = {
            "metadata": metadata,
            "docx_object": doc,
            "working_path": working_path,
            "temp_file": temp_file,
            "dirty": False,
            "ooxml_snapshot": ooxml_snapshot,
            "session_id": self._current_session_id(),
        }
        logger.info(f"Opened Word document '{resolved}' ({document_id})")
        return sanitize_for_json(metadata)

    async def close_document(
        self,
        document_id: Optional[str] = None,
        save_before_close: bool = False,
    ) -> Dict[str, Any]:
        """Close an in-memory Word document and clean up any temporary file."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        saved_path = None
        if save_before_close:
            if entry["metadata"].get("is_temporary", True):
                raise ValueError(
                    "Cannot save_before_close on an unsaved temporary Word document; call save_document(file_path=...) first."
                )
            save_res = await self.save_document(document_id=document_id, format="docx")
            saved_path = save_res.get("file_path") or str(entry["working_path"])

        async with self._get_handle_lock(document_id):
            self.active_documents.pop(document_id, None)
        self._drop_handle_locks(document_id)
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
            "document_id": document_id,
            "saved_before_close": bool(saved_path),
            "saved_path": saved_path,
        }

    # ------------------------------------------------------------------
    # Reading
    # ------------------------------------------------------------------

    async def read_document(
        self,
        document_id: Optional[str] = None,
        include_tables: bool = True,
        include_styles: bool = False,
        include_metadata: bool = True,
        include_full_text: bool = False,
        max_paragraphs: int = 200,
        start_paragraph: int = 0,
        outline_only: bool = False,
    ) -> Dict[str, Any]:
        """Read indexed paragraphs, tables, styles, and metadata, or pass outline_only=True for a compact structural skeleton."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        start_idx = max(0, int(start_paragraph))
        para_cap = max(1, int(max_paragraphs))

        async with self._get_handle_lock(document_id):
            if document_id not in self.active_documents:
                raise ValueError(f"Document '{document_id}' was closed before read completed.")
            doc = entry["docx_object"]

            total_paras = len(doc.paragraphs)
            if outline_only:
                headings: List[Dict[str, Any]] = []
                captions: List[Dict[str, Any]] = []
                section_breaks: List[int] = []
                empty_page_breaks: List[int] = []
                for idx, para in enumerate(doc.paragraphs):
                    st_name = (para.style.name if para.style else "Normal") or "Normal"
                    txt = (para.text or "").strip()
                    p_el = para._p
                    bm = get_paragraph_bookmark_name(para)
                    if st_name.startswith("Heading") or st_name == "Title":
                        lvl = 0 if st_name == "Title" else (
                            int(st_name.split()[-1]) if st_name.split()[-1].isdigit() else 1
                        )
                        h_item: Dict[str, Any] = {"index": idx, "level": lvl, "text": txt}
                        if bm:
                            h_item["bookmark_name"] = bm
                        headings.append(h_item)
                    elif st_name == "Caption":
                        c_item: Dict[str, Any] = {"index": idx, "text": txt}
                        if bm:
                            c_item["bookmark_name"] = bm
                        captions.append(c_item)
                    ppr = p_el.find(qn("w:pPr"))
                    if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
                        section_breaks.append(idx)
                    has_page_br = any(
                        br.get(qn("w:type")) == "page" for br in p_el.findall(f".//{qn('w:br')}")
                    )
                    if has_page_br and not txt and p_el.find(f".//{qn('w:drawing')}") is None:
                        empty_page_breaks.append(idx)

                tables_outline = []
                for t_idx, table in enumerate(doc.tables):
                    hdr_preview = [c.text.strip()[:30] for c in table.rows[0].cells[:6]] if table.rows else []
                    tables_outline.append(
                        {
                            "table_index": t_idx,
                            "rows": len(table.rows),
                            "columns": len(table.columns),
                            "header_preview": hdr_preview,
                        }
                    )

                charts_outline = []
                try:
                    chart_res = await self.charts.list_charts(document_id=document_id)
                    for ch in chart_res.get("charts") or []:
                        charts_outline.append(
                            {
                                "chart_id": ch.get("chart_id"),
                                "chart_type": ch.get("chart_type"),
                                "title": ch.get("title"),
                            }
                        )
                except Exception as exc:
                    logger.debug(f"Outline chart scan skipped: {exc}")

                return sanitize_for_json(
                    {
                        "status": "success",
                        "document_id": document_id,
                        "file_path": entry["metadata"]["file_path"],
                        "outline_only": True,
                        "paragraph_count": total_paras,
                        "section_count": len(doc.sections),
                        "table_count": len(doc.tables),
                        "chart_count": len(charts_outline),
                        "headings": headings,
                        "captions": captions,
                        "tables": tables_outline,
                        "charts": charts_outline,
                        "section_breaks": section_breaks,
                        "empty_page_breaks": empty_page_breaks,
                    }
                )

            end_idx = min(total_paras, start_idx + para_cap)

            paragraphs = []
            for idx in range(start_idx, end_idx):
                para = doc.paragraphs[idx]
                style_name = para.style.name if para.style else "Normal"
                item: Dict[str, Any] = {
                    "index": idx,
                    "text": para.text,
                }
                if style_name and style_name != "Normal":
                    item["style"] = style_name
                paragraphs.append(item)

            truncated = end_idx < total_paras
            result: Dict[str, Any] = {
                "status": "success",
                "document_id": document_id,
                "file_path": entry["metadata"]["file_path"],
                "paragraph_count": total_paras,
                "paragraphs": paragraphs,
            }
            if truncated or start_idx > 0:
                result["returned_paragraphs"] = len(paragraphs)
                result["start_paragraph"] = start_idx
            if truncated:
                result["truncated"] = True
                result["pagination_hint"] = (
                    f"Showing paragraphs {start_idx}..{end_idx - 1} of {total_paras}. "
                    f"Pass start_paragraph={end_idx} to read the next slice."
                )
            if include_full_text:
                result["full_text"] = "\n".join(p["text"] for p in paragraphs)

            if include_tables:
                tables = []
                max_tbl_rows = 100
                for t_idx, table in enumerate(doc.tables):
                    total_t_rows = len(table.rows)
                    rows_data = [
                        [cell.text for cell in row.cells]
                        for row in table.rows[:max_tbl_rows]
                    ]
                    tbl_entry: Dict[str, Any] = {
                        "table_index": t_idx,
                        "rows": total_t_rows,
                        "columns": len(table.columns),
                        "data": rows_data,
                    }
                    if total_t_rows > max_tbl_rows:
                        tbl_entry["truncated"] = True
                        tbl_entry["returned_rows"] = len(rows_data)
                    if table.style and table.style.name:
                        tbl_entry["style"] = table.style.name
                    tables.append(tbl_entry)
                result["table_count"] = len(tables)
                if tables:
                    result["tables"] = tables

            if include_styles:
                result["available_styles"] = sorted(
                    {s.name for s in doc.styles if s.name}
                )

            if include_metadata:
                cp = doc.core_properties
                raw_props = {
                    "title": cp.title or "",
                    "author": cp.author or "",
                    "subject": cp.subject or "",
                    "keywords": cp.keywords or "",
                    "comments": cp.comments or "",
                    "created": cp.created,
                    "modified": cp.modified,
                    "last_modified_by": cp.last_modified_by or "",
                }
                props = {k: v for k, v in raw_props.items() if v not in (None, "")}
                if props:
                    result["properties"] = props

        return sanitize_for_json(result)

    # ------------------------------------------------------------------
    # Writing & Editing
    # ------------------------------------------------------------------

    async def add_heading(
        self,
        document_id: Optional[str] = None,
        text: str = "",
        level: int = 1,
        style: Optional[str] = None,
        formatting: Optional[Dict[str, Any]] = None,
        bookmark_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Add a heading to a document with optional explicit formatting and auto-bookmark."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]
            clamped_level = max(0, min(9, int(level)))

            heading = doc.add_heading(text, level=clamped_level)
            if style:
                try:
                    heading.style = style
                except Exception as exc:
                    logger.warning(f"Could not apply heading style '{style}': {exc}")

            eff_fmt = dict(formatting) if formatting else {}
            if "keep_with_next" not in eff_fmt:
                eff_fmt["keep_with_next"] = True
            self._apply_paragraph_formatting(heading, eff_fmt)

            bm_name = wrap_paragraph_with_bookmark(
                doc, heading, bookmark_name=bookmark_name, prefix=f"_Ref_h{clamped_level}_"
            )

            entry["metadata"]["paragraph_count"] = len(doc.paragraphs)
            await self._save_working_copy(entry)
            para_idx = len(doc.paragraphs) - 1
            style_name = heading.style.name if heading.style else style

        return {
            "status": "success",
            "document_id": document_id,
            "paragraph_index": para_idx,
            "type": "heading",
            "level": clamped_level,
            "style": style_name,
            "char_count": len(text or ""),
            "bookmark_name": bm_name,
        }

    async def add_paragraph(
        self,
        document_id: Optional[str] = None,
        text: str = "",
        style: Optional[str] = None,
        formatting: Optional[Dict[str, Any]] = None,
        runs: Optional[List[Dict[str, Any]]] = None,
        parse_markdown: bool = True,
        callout: Optional[Any] = None,
    ) -> Dict[str, Any]:
        """Append a formatted paragraph (inline runs, **bold**/*italic*, or shaded KPI callout box)."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]

            if callout:
                spec = callout if isinstance(callout, dict) else {}
                tbl_idx = self._build_callout_box(
                    doc,
                    text=text,
                    runs=runs,
                    parse_markdown=parse_markdown,
                    formatting=formatting,
                    spec=spec,
                )
                entry["metadata"]["table_count"] = len(doc.tables)
                await self._save_working_copy(entry)
                return {
                    "status": "success",
                    "document_id": document_id,
                    "type": "callout",
                    "table_index": tbl_idx,
                    "title": spec.get("title"),
                }

            paragraph = doc.add_paragraph()
            if style:
                try:
                    paragraph.style = style
                except Exception as exc:
                    logger.warning(f"Could not apply paragraph style '{style}': {exc}")

            has_mixed = self._write_inline_runs(
                paragraph, text=text, runs=runs, parse_markdown=parse_markdown
            )
            use_defaults = (not style) or (str(style).strip().lower() == "normal")
            eff_fmt = self._merge_body_defaults(entry.get("defaults"), formatting) if use_defaults else formatting
            if eff_fmt:
                self._apply_paragraph_formatting(
                    paragraph, eff_fmt, preserve_run_overrides=has_mixed
                )

            entry["metadata"]["paragraph_count"] = len(doc.paragraphs)
            await self._save_working_copy(entry)
            para_idx = len(doc.paragraphs) - 1
            style_name = paragraph.style.name if paragraph.style else style
            char_cnt = len(paragraph.text or "")

        return {
            "status": "success",
            "document_id": document_id,
            "paragraph_index": para_idx,
            "type": "paragraph",
            "style": style_name,
            "char_count": char_cnt,
        }

    async def insert_paragraph(
        self,
        document_id: Optional[str] = None,
        index: int = 0,
        text: str = "",
        style: Optional[str] = None,
        formatting: Optional[Dict[str, Any]] = None,
        runs: Optional[List[Dict[str, Any]]] = None,
        parse_markdown: bool = True,
    ) -> Dict[str, Any]:
        """Insert a paragraph before the given 0-based paragraph index (or at end)."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]

            if index < 0 or index >= len(doc.paragraphs):
                paragraph = doc.add_paragraph()
                inserted_index = len(doc.paragraphs) - 1
            else:
                paragraph = doc.paragraphs[index].insert_paragraph_before()
                inserted_index = index

            if style:
                try:
                    paragraph.style = style
                except Exception as exc:
                    logger.warning(f"Could not apply style '{style}': {exc}")

            has_mixed = self._write_inline_runs(
                paragraph, text=text, runs=runs, parse_markdown=parse_markdown
            )
            use_defaults = (not style) or (str(style).strip().lower() == "normal")
            eff_fmt = self._merge_body_defaults(entry.get("defaults"), formatting) if use_defaults else formatting
            if eff_fmt:
                self._apply_paragraph_formatting(
                    paragraph, eff_fmt, preserve_run_overrides=has_mixed
                )

            entry["metadata"]["paragraph_count"] = len(doc.paragraphs)
            await self._save_working_copy(entry)
            style_name = paragraph.style.name if paragraph.style else style
            char_cnt = len(paragraph.text or "")

        return {
            "status": "success",
            "document_id": document_id,
            "paragraph_index": inserted_index,
            "style": style_name,
            "char_count": char_cnt,
        }

    async def replace_text(
        self,
        document_id: Optional[str] = None,
        find_text: str = "",
        replace_text: str = "",
        match_case: bool = True,
        include_tables: bool = True,
    ) -> Dict[str, Any]:
        """Replace occurrences of text across paragraphs and (optionally) tables."""
        if not find_text:
            raise ValueError("find_text cannot be empty")
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)

        flags = 0 if match_case else re.IGNORECASE
        pattern = re.compile(re.escape(find_text), flags)

        def _literal_repl(_match: re.Match) -> str:
            return replace_text

        def _replace_in_paragraph(para) -> int:
            full_text = para.text
            if not full_text:
                return 0
            full_count = len(pattern.findall(full_text))
            if full_count == 0:
                return 0
            run_count = sum(len(pattern.findall(r.text)) for r in para.runs if r.text)
            # Fast path: every occurrence sits cleanly inside a single run (preserves run formatting)
            if run_count == full_count and para.runs:
                count = 0
                for run in para.runs:
                    if run.text and pattern.search(run.text):
                        new_txt, n = pattern.subn(_literal_repl, run.text)
                        run.text = new_txt
                        count += n
                return count
            # Cross-run match (alone or mixed with single-run matches): replace across merged paragraph text
            new_txt, n = pattern.subn(_literal_repl, full_text)
            if para.runs:
                para.runs[0].text = new_txt
                for r in para.runs[1:]:
                    r.text = ""
            else:
                para.text = new_txt
            return n

        async with self._doc_lock(document_id):
            doc = entry["docx_object"]
            replacements = 0
            for para in doc.paragraphs:
                replacements += _replace_in_paragraph(para)

            if include_tables:
                for table in doc.tables:
                    seen_tc: set[Any] = set()
                    for row in table.rows:
                        for cell in row.cells:
                            if cell._tc in seen_tc:
                                continue
                            seen_tc.add(cell._tc)
                            for para in cell.paragraphs:
                                replacements += _replace_in_paragraph(para)

            if replacements > 0:
                await self._save_working_copy(entry)

        return {
            "status": "success",
            "document_id": document_id,
            "find_text": find_text,
            "replace_text": replace_text,
            "replacements": replacements,
        }

    async def delete_paragraph(self, document_id: Optional[str] = None, index: int = 0) -> Dict[str, Any]:
        """Delete a paragraph by its 0-based index."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]

            if index < 0 or index >= len(doc.paragraphs):
                raise IndexError(
                    f"Paragraph index {index} out of range (0..{len(doc.paragraphs) - 1})"
                )

            para = doc.paragraphs[index]
            deleted_text = para.text
            p_elem = para._element
            p_elem.getparent().remove(p_elem)

            remaining = len(doc.paragraphs)
            entry["metadata"]["paragraph_count"] = remaining
            await self._save_working_copy(entry)

        return {
            "status": "success",
            "document_id": document_id,
            "deleted_index": index,
            "deleted_text": deleted_text,
            "remaining_paragraphs": remaining,
        }

    async def format_paragraph(
        self,
        document_id: Optional[str] = None,
        index: int = 0,
        formatting: Optional[Dict[str, Any]] = None,
        style: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Apply explicit style and formatting to an existing paragraph by 0-based index."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]

            if index < 0 or index >= len(doc.paragraphs):
                raise IndexError(
                    f"Paragraph index {index} out of range (0..{len(doc.paragraphs) - 1})"
                )

            para = doc.paragraphs[index]
            if style:
                try:
                    para.style = style
                except Exception as exc:
                    logger.warning(f"Could not apply style '{style}': {exc}")

            if formatting:
                self._apply_paragraph_formatting(para, formatting)

            await self._save_working_copy(entry)
            style_name = para.style.name if para.style else style

        return {
            "status": "success",
            "document_id": document_id,
            "paragraph_index": index,
            "style": style_name,
        }

    async def add_list(
        self,
        document_id: Optional[str] = None,
        items: Optional[List[Any]] = None,
        list_type: str = "bullet",
        style: Optional[str] = None,
        formatting: Optional[Dict[str, Any]] = None,
        parse_markdown: bool = True,
    ) -> Dict[str, Any]:
        """Add a bulleted or numbered list (supports **bold**/*italic* or per-item run dicts)."""
        items = items or []
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]

            eff_fmt = self._merge_body_defaults(entry.get("defaults"), formatting)
            target_style = style or ("List Number" if list_type == "number" else "List Bullet")
            for item in items:
                fallback_prefix = ""
                try:
                    para = doc.add_paragraph(style=target_style)
                except Exception:
                    fallback_prefix = "• " if list_type != "number" else ""
                    para = doc.add_paragraph()

                if isinstance(item, list):
                    item_runs = (
                        [{"text": fallback_prefix}] + item if fallback_prefix else item
                    )
                    has_mixed = self._write_inline_runs(
                        para, runs=item_runs, parse_markdown=False
                    )
                elif isinstance(item, dict) and "runs" in item:
                    raw_runs = item["runs"]
                    item_runs = (
                        [{"text": fallback_prefix}] + raw_runs if fallback_prefix else raw_runs
                    )
                    has_mixed = self._write_inline_runs(
                        para, runs=item_runs, parse_markdown=False
                    )
                else:
                    raw_txt = f"{fallback_prefix}{item}"
                    has_mixed = self._write_inline_runs(
                        para, text=raw_txt, parse_markdown=parse_markdown
                    )

                if eff_fmt:
                    self._apply_paragraph_formatting(
                        para, eff_fmt, preserve_run_overrides=has_mixed
                    )

            entry["metadata"]["paragraph_count"] = len(doc.paragraphs)
            await self._save_working_copy(entry)

        return {
            "status": "success",
            "document_id": document_id,
            "type": "list",
            "list_type": list_type,
            "item_count": len(items),
        }

    async def add_table(
        self,
        document_id: Optional[str] = None,
        rows: int = 0,
        columns: int = 0,
        data: Optional[List[List[Any]]] = None,
        style: Optional[str] = None,
        column_widths: Optional[List[float]] = None,
        header_formatting: Optional[Dict[str, Any]] = None,
        body_formatting: Optional[Dict[str, Any]] = None,
        alternating_row_color: Optional[str] = None,
        borders: Optional[Dict[str, Any]] = None,
        cell_padding: Optional[Dict[str, float]] = None,
        repeat_header: bool = False,
        table_alignment: Optional[str] = None,
        column_alignments: Optional[List[str]] = None,
        subtotal_rows: Optional[List[int]] = None,
        total_rows: Optional[List[int]] = None,
        accounting_style: Optional[Dict[str, Any]] = None,
        cant_split_rows: bool = True,
        caption: Optional[str] = None,
        caption_label: str = "Table",
        caption_position: str = "above",
        bookmark_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Add a table to a document and optionally populate, style, caption, and auto-bookmark it."""
        if data:
            if not rows or rows <= 0:
                rows = len(data)
            if not columns or columns <= 0:
                columns = max((len(r) for r in data if isinstance(r, (list, tuple))), default=0)
        if rows <= 0 or columns <= 0:
            raise ValueError("rows and columns must be positive integers")

        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        caption_bm: Optional[str] = None
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]

            t_def = self._merge_table_defaults(
                entry.get("defaults"),
                style=style,
                header_formatting=header_formatting,
                body_formatting=body_formatting,
                alternating_row_color=alternating_row_color,
                borders=borders,
                cell_padding=cell_padding,
                repeat_header=repeat_header,
                table_alignment=table_alignment,
                cant_split_rows=cant_split_rows,
            )

            cap_pos = str(caption_position or "above").strip().lower()
            if caption and cap_pos == "above":
                cap_p = self._append_caption_paragraph(
                    doc,
                    label=caption_label,
                    text=caption,
                    keep_with_next=True,
                    bookmark_name=bookmark_name,
                )
                caption_bm = getattr(cap_p, "_m365_bookmark_name", None)
                self._enable_update_fields_on_open(doc)

            table = doc.add_table(rows=rows, cols=columns)
            if t_def["style"]:
                try:
                    table.style = t_def["style"]
                except Exception as exc:
                    logger.warning(f"Could not apply table style '{t_def['style']}': {exc}")

            if data:
                for r_idx, row_data in enumerate(data[:rows]):
                    for c_idx, cell_val in enumerate(row_data[:columns]):
                        table.cell(r_idx, c_idx).text = "" if cell_val is None else str(cell_val)

            if any(
                x is not None and x is not False
                for x in (
                    column_widths,
                    t_def["header_formatting"],
                    t_def["body_formatting"],
                    t_def["alternating_row_color"],
                    t_def["borders"],
                    t_def["cell_padding"],
                    t_def["repeat_header"],
                    t_def["table_alignment"],
                    column_alignments,
                    subtotal_rows,
                    total_rows,
                    accounting_style,
                    t_def["cant_split_rows"],
                )
            ):
                self._apply_table_styling(
                    table,
                    column_widths=column_widths,
                    header_formatting=t_def["header_formatting"],
                    body_formatting=t_def["body_formatting"],
                    alternating_row_color=t_def["alternating_row_color"],
                    borders=t_def["borders"],
                    cell_padding=t_def["cell_padding"],
                    repeat_header=t_def["repeat_header"],
                    table_alignment=t_def["table_alignment"],
                    column_alignments=column_alignments,
                    subtotal_rows=subtotal_rows,
                    total_rows=total_rows,
                    accounting_style=accounting_style,
                    cant_split_rows=t_def["cant_split_rows"],
                )

            if caption and cap_pos != "above":
                cap_p = self._append_caption_paragraph(
                    doc,
                    label=caption_label,
                    text=caption,
                    keep_with_next=False,
                    bookmark_name=bookmark_name,
                )
                caption_bm = getattr(cap_p, "_m365_bookmark_name", None)
                self._enable_update_fields_on_open(doc)

            entry["metadata"]["table_count"] = len(doc.tables)
            entry["metadata"]["paragraph_count"] = len(doc.paragraphs)
            await self._save_working_copy(entry)
            table_idx = len(doc.tables) - 1

        out: Dict[str, Any] = {
            "status": "success",
            "document_id": document_id,
            "table_index": table_idx,
            "rows": rows,
            "columns": columns,
            "has_data": bool(data),
            "styled": True,
        }
        if caption_bm:
            out["bookmark_name"] = caption_bm
        return out

    async def format_table(
        self,
        document_id: Optional[str] = None,
        table_index: int = 0,
        style: Optional[str] = None,
        column_widths: Optional[List[float]] = None,
        header_formatting: Optional[Dict[str, Any]] = None,
        body_formatting: Optional[Dict[str, Any]] = None,
        alternating_row_color: Optional[str] = None,
        borders: Optional[Dict[str, Any]] = None,
        cell_padding: Optional[Dict[str, float]] = None,
        repeat_header: bool = False,
        table_alignment: Optional[str] = None,
        column_alignments: Optional[List[str]] = None,
        subtotal_rows: Optional[List[int]] = None,
        total_rows: Optional[List[int]] = None,
        accounting_style: Optional[Dict[str, Any]] = None,
        cant_split_rows: bool = True,
    ) -> Dict[str, Any]:
        """Apply explicit styling, shading, borders, accounting rows, padding, and widths to an existing table."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]

            if table_index < 0 or table_index >= len(doc.tables):
                raise IndexError(f"table_index {table_index} out of range (0..{len(doc.tables) - 1})")
            table = doc.tables[table_index]

            if style:
                try:
                    table.style = style
                except Exception as exc:
                    logger.warning(f"Could not apply table style '{style}': {exc}")

            self._apply_table_styling(
                table,
                column_widths=column_widths,
                header_formatting=header_formatting,
                body_formatting=body_formatting,
                alternating_row_color=alternating_row_color,
                borders=borders,
                cell_padding=cell_padding,
                repeat_header=repeat_header,
                table_alignment=table_alignment,
                column_alignments=column_alignments,
                subtotal_rows=subtotal_rows,
                total_rows=total_rows,
                accounting_style=accounting_style,
                cant_split_rows=cant_split_rows,
            )

            await self._save_working_copy(entry)
            n_rows = len(table.rows)
            n_cols = len(table.columns)

        return {
            "status": "success",
            "document_id": document_id,
            "table_index": table_index,
            "rows": n_rows,
            "columns": n_cols,
        }

    async def update_table_cell(
        self,
        document_id: Optional[str] = None,
        table_index: int = 0,
        row: int = 0,
        column: int = 0,
        text: str = "",
        formatting: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        """Update the text (and optional formatting) of a specific table cell (0-based indices)."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]

            if table_index < 0 or table_index >= len(doc.tables):
                raise IndexError(f"table_index {table_index} out of range (0..{len(doc.tables) - 1})")
            table = doc.tables[table_index]
            if row < 0 or row >= len(table.rows):
                raise IndexError(f"row {row} out of range (0..{len(table.rows) - 1})")
            if column < 0 or column >= len(table.columns):
                raise IndexError(f"column {column} out of range (0..{len(table.columns) - 1})")

            cell = table.cell(row, column)
            cell.text = "" if text is None else str(text)
            if formatting:
                self._apply_cell_formatting(cell, formatting)
            await self._save_working_copy(entry)

        return {
            "status": "success",
            "document_id": document_id,
            "table_index": table_index,
            "row": row,
            "column": column,
            "text": text,
        }

    async def set_document_properties(
        self,
        document_id: Optional[str] = None,
        title: Optional[str] = None,
        author: Optional[str] = None,
        subject: Optional[str] = None,
        comments: Optional[str] = None,
        language: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Update document core metadata properties and optional OOXML proofing language."""
        norm_lang = self._normalize_bcp47_language(language) if language is not None else None
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._get_handle_lock(document_id):
            doc = entry["docx_object"]
            cp = doc.core_properties
            if title is not None:
                cp.title = title
                entry["metadata"]["title"] = title
            if author is not None:
                cp.author = author
            if subject is not None:
                cp.subject = subject
            if comments is not None:
                cp.comments = comments
            if norm_lang is not None:
                self._set_document_language(doc, norm_lang)
                entry["metadata"]["language"] = norm_lang
            await self._save_working_copy(entry)
            props_out = {
                "title": cp.title or "",
                "author": cp.author or "",
                "subject": cp.subject or "",
                "comments": cp.comments or "",
                "language": cp.language or "",
            }
        return {
            "status": "success",
            "document_id": document_id,
            "properties": props_out,
        }

    # ------------------------------------------------------------------
    # Images, Layout (Headers/Footers/Sections/Breaks), References (TOC/Captions)
    # ------------------------------------------------------------------

    async def add_image(
        self,
        document_id: Optional[str] = None,
        image_path: str = "",
        width: Optional[float] = None,
        height: Optional[float] = None,
        alignment: str = "center",
        location: str = "body",
        section_index: int = -1,
        caption: Optional[str] = None,
        caption_label: str = "Figure",
        caption_position: str = "below",
        bookmark_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Insert a PNG/JPG/GIF/BMP/TIFF image into the Word body, cover page, or running header/footer."""
        if not image_path or not str(image_path).strip():
            raise ValueError("image_path is required")
        resolved_img = resolve_file_path(
            image_path,
            must_exist=True,
            extensions=[".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"],
        )
        loc = str(location or "body").strip().lower()
        valid_locs = {"body", "header", "footer", "first_page_header", "first_page_footer"}
        if loc not in valid_locs:
            raise ValueError(f"Invalid location '{location}'. Use one of {sorted(valid_locs)}.")

        if width is not None and float(width) <= 0:
            raise ValueError("width must be a positive number of inches")
        if height is not None and float(height) <= 0:
            raise ValueError("height must be a positive number of inches")

        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        caption_bm: Optional[str] = None
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]
            w_arg = Inches(float(width)) if width is not None else None
            h_arg = Inches(float(height)) if height is not None else None

            if loc == "body":
                if caption and str(caption_position).strip().lower() == "above":
                    cap_p = self._append_caption_paragraph(
                        doc,
                        label=caption_label,
                        text=caption,
                        keep_with_next=True,
                        bookmark_name=bookmark_name,
                    )
                    caption_bm = getattr(cap_p, "_m365_bookmark_name", None)
                para = doc.add_paragraph()
                self._apply_paragraph_formatting(
                    para,
                    {
                        "alignment": alignment,
                        "keep_with_next": bool(caption and str(caption_position).strip().lower() != "above"),
                    },
                )
                run = para.add_run()
                await asyncio.to_thread(run.add_picture, str(resolved_img), width=w_arg, height=h_arg)
                if caption:
                    if str(caption_position).strip().lower() != "above":
                        cap_p = self._append_caption_paragraph(
                            doc,
                            label=caption_label,
                            text=caption,
                            keep_with_next=False,
                            bookmark_name=bookmark_name,
                        )
                        caption_bm = getattr(cap_p, "_m365_bookmark_name", None)
                    self._enable_update_fields_on_open(doc)
                entry["metadata"]["paragraph_count"] = len(doc.paragraphs)
            else:
                sec = self._resolve_section(doc, section_index)
                if loc in ("first_page_header", "first_page_footer"):
                    sec.different_first_page_header_footer = True
                container = getattr(sec, loc)
                container.is_linked_to_previous = False
                para = container.paragraphs[0] if (len(container.paragraphs) == 1 and not container.paragraphs[0].text) else container.add_paragraph()
                self._apply_paragraph_formatting(para, {"alignment": alignment})
                run = para.add_run()
                await asyncio.to_thread(run.add_picture, str(resolved_img), width=w_arg, height=h_arg)

            await self._save_working_copy(entry)

        out: Dict[str, Any] = {
            "status": "success",
            "document_id": document_id,
            "image_path": str(resolved_img),
            "location": loc,
            "width_inches": width,
            "height_inches": height,
            "has_caption": bool(caption and loc == "body"),
        }
        if caption_bm:
            out["bookmark_name"] = caption_bm
        return out

    async def configure_layout(
        self,
        document_id: Optional[str] = None,
        section_index: int = -1,
        orientation: Optional[str] = None,
        margins: Optional[Dict[str, float]] = None,
        page_width: Optional[float] = None,
        page_height: Optional[float] = None,
        different_first_page_header_footer: Optional[bool] = None,
        header: Optional[Any] = None,
        footer: Optional[Any] = None,
        first_page_header: Optional[Any] = None,
        first_page_footer: Optional[Any] = None,
        add_page_break: bool = False,
        add_section_break: Optional[str] = None,
        defaults: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        """Configure page setup, Portrait/Landscape sections, explicit breaks, headers/footers, and document defaults."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]

            if defaults and isinstance(defaults, dict):
                cur_def = entry.setdefault("defaults", {})
                for k_def, v_def in defaults.items():
                    if k_def == "table_preset" and isinstance(v_def, dict) and isinstance(cur_def.get("table_preset"), dict):
                        cur_def["table_preset"].update(copy.deepcopy(v_def))
                    else:
                        cur_def[k_def] = copy.deepcopy(v_def)
                self._apply_document_defaults(doc, cur_def)

            if add_page_break:
                doc.add_page_break()

            if add_section_break:
                sb_map = {
                    "new_page": WD_SECTION.NEW_PAGE,
                    "continuous": WD_SECTION.CONTINUOUS,
                    "even_page": WD_SECTION.EVEN_PAGE,
                    "odd_page": WD_SECTION.ODD_PAGE,
                }
                sb_key = str(add_section_break).strip().lower()
                if sb_key not in sb_map:
                    raise ValueError(f"Invalid add_section_break '{add_section_break}'. Use one of {sorted(sb_map)}.")
                prev_sec_for_width = doc.sections[-1]
                old_printable_dxa = self._section_printable_dxa(prev_sec_for_width)
                old_page_dxa = self._section_page_width_dxa(prev_sec_for_width)
                sec = doc.add_section(sb_map[sb_key])
                sec_idx_out = len(doc.sections) - 1
            else:
                sec = self._resolve_section(doc, section_index)
                n_secs = len(doc.sections)
                sec_idx_out = n_secs + section_index if section_index < 0 else section_index
                old_printable_dxa = self._section_printable_dxa(sec)
                old_page_dxa = self._section_page_width_dxa(sec)

            if orientation is not None:
                o_key = str(orientation).strip().lower()
                if o_key not in ("portrait", "landscape"):
                    raise ValueError("orientation must be 'portrait' or 'landscape'")
                target_orient = WD_ORIENT.LANDSCAPE if o_key == "landscape" else WD_ORIENT.PORTRAIT
                cur_w = sec.page_width
                cur_h = sec.page_height
                sec.orientation = target_orient
                if target_orient == WD_ORIENT.LANDSCAPE and cur_w and cur_h and cur_w < cur_h:
                    sec.page_width, sec.page_height = cur_h, cur_w
                elif target_orient == WD_ORIENT.PORTRAIT and cur_w and cur_h and cur_w > cur_h:
                    sec.page_width, sec.page_height = cur_h, cur_w

            if page_width is not None:
                sec.page_width = Inches(float(page_width))
            if page_height is not None:
                sec.page_height = Inches(float(page_height))

            if margins and isinstance(margins, dict):
                if margins.get("top") is not None:
                    sec.top_margin = Inches(float(margins["top"]))
                if margins.get("bottom") is not None:
                    sec.bottom_margin = Inches(float(margins["bottom"]))
                if margins.get("left") is not None:
                    sec.left_margin = Inches(float(margins["left"]))
                if margins.get("right") is not None:
                    sec.right_margin = Inches(float(margins["right"]))

            if different_first_page_header_footer is not None:
                sec.different_first_page_header_footer = bool(different_first_page_header_footer)
            elif first_page_header is not None or first_page_footer is not None:
                sec.different_first_page_header_footer = True

            fields_added = False
            explicit_slots: set[str] = set()
            for slot_name, slot_spec in (
                ("header", header),
                ("footer", footer),
                ("first_page_header", first_page_header),
                ("first_page_footer", first_page_footer),
            ):
                if slot_spec is not None:
                    explicit_slots.add(slot_name)
                    slot_obj = getattr(sec, slot_name)
                    used_fields = await self._populate_header_footer(
                        slot_obj, slot_spec, is_header=("header" in slot_name), section=sec
                    )
                    fields_added = fields_added or used_fields

            # Auto-widen/narrow inherited or existing headers/footers when printable or page width changes
            # (e.g. Portrait letterhead .dotx -> Landscape wide-table section -> Portrait return)
            new_printable_dxa = self._section_printable_dxa(sec)
            new_page_dxa = self._section_page_width_dxa(sec)
            if (
                (old_printable_dxa > 0 and new_printable_dxa > 0 and abs(new_printable_dxa - old_printable_dxa) > 20)
                or (old_page_dxa > 0 and new_page_dxa > 0 and abs(new_page_dxa - old_page_dxa) > 20)
            ):
                for slot_name in ("header", "footer", "first_page_header", "first_page_footer"):
                    if slot_name in explicit_slots:
                        continue
                    if slot_name.startswith("first_page_") and not sec.different_first_page_header_footer:
                        continue
                    slot_obj = getattr(sec, slot_name)
                    if slot_obj.is_linked_to_previous and sec_idx_out > 0:
                        self._clone_and_resize_header_footer(
                            doc,
                            sec_idx_out,
                            slot_name,
                            old_printable_dxa,
                            new_printable_dxa,
                            old_page_dxa=old_page_dxa,
                            new_page_dxa=new_page_dxa,
                        )
                    elif not slot_obj.is_linked_to_previous:
                        self._resize_hf_element_widths(
                            slot_obj._element,
                            old_printable_dxa,
                            new_printable_dxa,
                            old_page_dxa=old_page_dxa,
                            new_page_dxa=new_page_dxa,
                        )

            if fields_added:
                self._enable_update_fields_on_open(doc)

            entry["metadata"]["paragraph_count"] = len(doc.paragraphs)
            await self._save_working_copy(entry)
            sec_count = len(doc.sections)
            orient_out = "landscape" if sec.orientation == WD_ORIENT.LANDSCAPE else "portrait"
            printable_w_in = round(new_printable_dxa / 1440.0, 2) if new_printable_dxa > 0 else None
            ph = getattr(sec, "page_height", None) or Inches(11.0)
            tm = getattr(sec, "top_margin", None) or Inches(1.0)
            bm = getattr(sec, "bottom_margin", None) or Inches(1.0)
            printable_h_in = round(max(0, int(ph) - int(tm) - int(bm)) / 914400.0, 2)

        return {
            "status": "success",
            "document_id": document_id,
            "section_index": sec_idx_out,
            "section_count": sec_count,
            "orientation": orient_out,
            "printable_width_inches": printable_w_in,
            "printable_height_inches": printable_h_in,
            "different_first_page_header_footer": bool(sec.different_first_page_header_footer),
            "page_break_added": bool(add_page_break),
            "section_break_added": add_section_break,
        }

    async def add_reference(
        self,
        document_id: Optional[str] = None,
        kind: str = "toc",
        title: Optional[str] = None,
        min_level: int = 1,
        max_level: int = 3,
        toc_style: str = "automatic_2",
        include_hyperlinks: bool = True,
        show_page_numbers: bool = True,
        label: Optional[str] = None,
        caption_text: Optional[str] = None,
        keep_with_next: bool = True,
        formatting: Optional[Dict[str, Any]] = None,
        paragraph_index: Optional[int] = None,
        match_text: Optional[str] = None,
        replace_match: bool = False,
        bookmark_name: Optional[str] = None,
        target_bookmark: Optional[str] = None,
        target_text: Optional[str] = None,
        ref_format: str = "label_and_number",
        citation_tag: Optional[str] = None,
        citation_pages: Optional[str] = None,
        suppress_author: bool = False,
        suppress_year: bool = False,
        suppress_title: bool = False,
        source: Optional[Dict[str, Any]] = None,
        sources: Optional[List[Dict[str, Any]]] = None,
        bibliography_style: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Insert native Word TOC (<w:sdt>), Table of Figures/Illustrations/Tables/Equations, auto-bookmarked caption, cross-reference (REF/PAGEREF), citation (CITATION), or Bibliography (<w:sdt> + customXml b:Sources)."""
        k = str(kind or "toc").strip().lower()
        valid_kinds = {
            "toc",
            "table_of_figures",
            "table_of_illustrations",
            "table_of_tables",
            "table_of_equations",
            "caption",
            "cross_reference",
            "citation",
            "bibliography",
        }
        if k not in valid_kinds:
            raise ValueError(f"Invalid reference kind '{kind}'. Use one of {sorted(valid_kinds)}.")

        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]
            result_extra: Dict[str, Any] = {}

            if k == "caption":
                eff_label = str(label).strip() if (label is not None and str(label).strip()) else "Figure"
                if not caption_text:
                    raise ValueError("caption_text is required when kind='caption'")
                para = self._append_caption_paragraph(
                    doc,
                    label=eff_label,
                    text=caption_text,
                    keep_with_next=keep_with_next,
                    formatting=formatting,
                    bookmark_name=bookmark_name,
                )
                result_extra["label"] = eff_label
                result_extra["bookmark_name"] = getattr(para, "_m365_bookmark_name", None)
                para_idx = len(doc.paragraphs) - 1

            elif k == "cross_reference":
                eff_fmt = str(ref_format or "label_and_number").strip().lower()
                valid_rf = {"label_and_number", "entire_caption", "text", "page_number", "above_below"}
                if eff_fmt not in valid_rf:
                    raise ValueError(f"Invalid ref_format '{ref_format}'. Use one of {sorted(valid_rf)}.")
                eff_bm, ph_text = find_or_bookmark_target(
                    doc,
                    target_bookmark=target_bookmark,
                    target_text=target_text,
                    ref_format=eff_fmt,
                )
                h_flag = " \\h" if include_hyperlinks else ""
                if eff_fmt == "page_number":
                    instr = f" PAGEREF {eff_bm}{h_flag} "
                    placeholder = "1"
                elif eff_fmt == "above_below":
                    instr = f" REF {eff_bm} \\p{h_flag} "
                    placeholder = "above"
                else:
                    instr = f" REF {eff_bm}{h_flag} "
                    placeholder = ph_text

                if paragraph_index is None and not match_text:
                    target_para = doc.add_paragraph()
                    if formatting:
                        self._apply_paragraph_formatting(target_para, formatting)
                    para_idx = len(doc.paragraphs) - 1
                else:
                    n_p = len(doc.paragraphs)
                    if n_p == 0:
                        raise ValueError("Document has no paragraphs to anchor a cross_reference.")
                    idx_raw = -1 if paragraph_index is None else int(paragraph_index)
                    para_idx = n_p + idx_raw if idx_raw < 0 else idx_raw
                    if para_idx < 0 or para_idx >= n_p:
                        raise IndexError(f"paragraph_index {paragraph_index} out of range (0..{n_p - 1})")
                    target_para = doc.paragraphs[para_idx]

                insert_field_in_paragraph(
                    target_para,
                    instr,
                    placeholder=placeholder,
                    match_text=match_text,
                    replace_match=replace_match,
                    dirty=True,
                )
                result_extra["target_bookmark"] = eff_bm
                result_extra["ref_format"] = eff_fmt
                result_extra["placeholder"] = placeholder

            elif k == "citation":
                src_batch: List[Dict[str, Any]] = []
                if source and isinstance(source, dict):
                    src_batch.append(source)
                if sources and isinstance(sources, list):
                    src_batch.extend(sources)
                registered_tags: List[str] = []
                if src_batch:
                    registered_tags = upsert_bibliography_sources(
                        doc, src_batch, style=bibliography_style
                    )
                eff_tag = (
                    str(citation_tag).strip()
                    if (citation_tag and str(citation_tag).strip())
                    else (registered_tags[0] if registered_tags else "")
                )
                if not eff_tag:
                    raise ValueError(
                        "Provide citation_tag (or a source dict with 'tag') when kind='citation'."
                    )
                eff_tag = re.sub(r"\s+", "_", eff_tag)
                switches = ["\\l 1033"]
                if citation_pages and str(citation_pages).strip():
                    safe_pg = str(citation_pages).replace('"', "").strip()
                    switches.append(f'\\p "{safe_pg}"')
                if suppress_author:
                    switches.append("\\n")
                if suppress_year:
                    switches.append("\\y")
                if suppress_title:
                    switches.append("\\t")
                instr = f" CITATION {eff_tag} {' '.join(switches)} "
                placeholder = format_citation_placeholder(
                    doc,
                    eff_tag,
                    pages=citation_pages,
                    suppress_author=suppress_author,
                    suppress_year=suppress_year,
                )

                if paragraph_index is None and not match_text:
                    target_para = doc.add_paragraph()
                    if formatting:
                        self._apply_paragraph_formatting(target_para, formatting)
                    para_idx = len(doc.paragraphs) - 1
                else:
                    n_p = len(doc.paragraphs)
                    if n_p == 0:
                        raise ValueError("Document has no paragraphs to anchor a citation.")
                    idx_raw = -1 if paragraph_index is None else int(paragraph_index)
                    para_idx = n_p + idx_raw if idx_raw < 0 else idx_raw
                    if para_idx < 0 or para_idx >= n_p:
                        raise IndexError(f"paragraph_index {paragraph_index} out of range (0..{n_p - 1})")
                    target_para = doc.paragraphs[para_idx]

                insert_field_in_paragraph(
                    target_para,
                    instr,
                    placeholder=placeholder,
                    match_text=match_text,
                    replace_match=replace_match,
                    dirty=True,
                )
                result_extra["citation_tag"] = eff_tag
                result_extra["placeholder"] = placeholder
                if registered_tags:
                    result_extra["sources_registered"] = registered_tags

            elif k == "bibliography":
                src_batch = []
                if source and isinstance(source, dict):
                    src_batch.append(source)
                if sources and isinstance(sources, list):
                    src_batch.extend(sources)
                registered_tags = []
                if src_batch:
                    registered_tags = upsert_bibliography_sources(
                        doc, src_batch, style=bibliography_style
                    )
                elif bibliography_style:
                    upsert_bibliography_sources(doc, [], style=bibliography_style)

                heading_title = title if title is not None else "Bibliography"
                sdt = build_reference_sdt(
                    doc,
                    title=heading_title or None,
                    instr=" BIBLIOGRAPHY ",
                    placeholder="Right-click and select Update Field (or run word_live_update_fields) to populate Bibliography.",
                    gallery="Bibliographies",
                )
                para_idx = insert_block_element_at(doc, sdt, paragraph_index=paragraph_index)
                result_extra["title"] = heading_title
                result_extra["bibliography_style"] = bibliography_style or "APA"
                if registered_tags:
                    result_extra["sources_registered"] = registered_tags

            else:
                # toc, table_of_figures, table_of_illustrations, table_of_tables, table_of_equations
                h_flag = " \\h" if include_hyperlinks else ""
                n_flag = "" if show_page_numbers else " \\n"

                if k == "toc":
                    lo = max(1, min(9, int(min_level)))
                    hi = max(lo, min(9, int(max_level)))
                    ts_key = str(toc_style or "automatic_2").strip().lower()
                    default_toc_title = "Contents" if ts_key == "automatic_1" else "Table of Contents"
                    heading_title = title if title is not None else default_toc_title
                    instr = f' TOC \\o "{lo}-{hi}"{h_flag} \\z \\u{n_flag} '
                    placeholder = "Right-click and select Update Field (or run word_live_update_fields) to populate Table of Contents."
                    result_extra["toc_style"] = ts_key
                    result_extra["levels"] = f"{lo}-{hi}"
                else:
                    default_lbl_map = {
                        "table_of_figures": "Figure",
                        "table_of_illustrations": "Figure",
                        "table_of_tables": "Table",
                        "table_of_equations": "Equation",
                    }
                    default_title_map = {
                        "table_of_figures": "Table of Figures",
                        "table_of_illustrations": "Table of Illustrations",
                        "table_of_tables": "Table of Tables",
                        "table_of_equations": "Table of Equations",
                    }
                    eff_label = (
                        str(label).strip()
                        if (label is not None and str(label).strip())
                        else default_lbl_map[k]
                    )
                    heading_title = title if title is not None else default_title_map[k]
                    safe_lbl = eff_label.replace('"', "")
                    instr = f' TOC{h_flag} \\z \\c "{safe_lbl}"{n_flag} '
                    placeholder = f"Update fields to populate Table of {safe_lbl}s."
                    result_extra["label"] = eff_label

                sdt = build_reference_sdt(
                    doc,
                    title=heading_title or None,
                    instr=instr,
                    placeholder=placeholder,
                    gallery="Table of Contents",
                )
                para_idx = insert_block_element_at(doc, sdt, paragraph_index=paragraph_index)
                result_extra["sdt_wrapped"] = True
                result_extra["title"] = heading_title

            self._enable_update_fields_on_open(doc)
            entry["metadata"]["paragraph_count"] = len(doc.paragraphs)
            await self._save_working_copy(entry)

        out: Dict[str, Any] = {
            "status": "success",
            "document_id": document_id,
            "kind": k,
            "paragraph_index": para_idx,
            "update_fields_on_open": True,
        }
        out.update(result_extra)
        return out

    # ------------------------------------------------------------------
    # Native Word Footnotes (ISO/IEC 29500-1 §17.11)
    # ------------------------------------------------------------------

    async def add_footnote(
        self,
        document_id: Optional[str] = None,
        text: str = "",
        paragraph_index: int = -1,
        match_text: Optional[str] = None,
        table_index: Optional[int] = None,
        row: Optional[int] = None,
        column: Optional[int] = None,
        cell_paragraph_index: int = -1,
        parse_markdown: bool = True,
        formatting: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        """Insert a native OOXML Word footnote (word/footnotes.xml + superscript <w:footnoteReference>)."""
        fn_text = "" if text is None else str(text)
        if not fn_text.strip():
            raise ValueError("Footnote text must be non-empty.")

        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        async with self._doc_lock(document_id):
            doc = entry["docx_object"]
            location = "body"
            resolved_para_idx: int

            if table_index is not None:
                if row is None or column is None:
                    raise ValueError("row and column are required when table_index is provided.")
                if table_index < 0 or table_index >= len(doc.tables):
                    raise IndexError(f"table_index {table_index} out of range (0..{len(doc.tables) - 1})")
                tbl = doc.tables[table_index]
                r_idx = len(tbl.rows) + row if row < 0 else row
                c_idx = len(tbl.columns) + column if column < 0 else column
                if r_idx < 0 or r_idx >= len(tbl.rows):
                    raise IndexError(f"row {row} out of range (0..{len(tbl.rows) - 1})")
                if c_idx < 0 or c_idx >= len(tbl.columns):
                    raise IndexError(f"column {column} out of range (0..{len(tbl.columns) - 1})")
                cell = tbl.cell(r_idx, c_idx)
                n_cp = len(cell.paragraphs)
                resolved_para_idx = n_cp + cell_paragraph_index if cell_paragraph_index < 0 else cell_paragraph_index
                if resolved_para_idx < 0 or resolved_para_idx >= n_cp:
                    raise IndexError(f"cell_paragraph_index {cell_paragraph_index} out of range (0..{n_cp - 1})")
                target_para = cell.paragraphs[resolved_para_idx]
                location = "table"
            else:
                n_p = len(doc.paragraphs)
                if n_p == 0:
                    raise ValueError("Document has no paragraphs to anchor a footnote. Add a paragraph first.")
                resolved_para_idx = n_p + paragraph_index if paragraph_index < 0 else paragraph_index
                if resolved_para_idx < 0 or resolved_para_idx >= n_p:
                    raise IndexError(f"paragraph_index {paragraph_index} out of range (0..{n_p - 1})")
                target_para = doc.paragraphs[resolved_para_idx]

            # Validate match_text before mutating footnotes.xml so failures remain atomic
            if match_text is not None and match_text != "":
                if match_text not in (target_para.text or ""):
                    raise ValueError(
                        f"match_text '{match_text}' not found in target paragraph ({location} index {resolved_para_idx})."
                    )

            fn_part, fn_root, is_xml_part = self._get_or_create_footnotes_part(doc)
            existing_ids: List[int] = [0]
            for fn_el in fn_root.findall(qn("w:footnote")):
                raw_id = fn_el.get(qn("w:id"))
                if raw_id is not None and raw_id.lstrip("-").isdigit():
                    existing_ids.append(int(raw_id))
            next_id = max(existing_ids) + 1

            self._ensure_footnote_styles(doc)
            self._ensure_settings_footnote_pr(doc)

            # Build <w:footnote w:id="{next_id}">
            doc_lang = entry["metadata"].get("language") or (doc.core_properties.language or None)
            fn_node = etree.SubElement(fn_root, qn("w:footnote"))
            fn_node.set(qn("w:id"), str(next_id))
            fn_p = etree.SubElement(fn_node, qn("w:p"))
            fn_ppr = etree.SubElement(fn_p, qn("w:pPr"))
            fn_pstyle = etree.SubElement(fn_ppr, qn("w:pStyle"))
            fn_pstyle.set(qn("w:val"), "FootnoteText")
            fn_align = (entry.get("defaults") or {}).get("footnote_alignment")
            if formatting and isinstance(formatting, dict) and formatting.get("alignment"):
                fn_align = formatting["alignment"]
            if fn_align:
                self._set_xml_paragraph_alignment(fn_ppr, str(fn_align))

            # Leading <w:footnoteRef/> mark
            ref_r = etree.SubElement(fn_p, qn("w:r"))
            ref_rpr = etree.SubElement(ref_r, qn("w:rPr"))
            ref_rstyle = etree.SubElement(ref_rpr, qn("w:rStyle"))
            ref_rstyle.set(qn("w:val"), "FootnoteReference")
            etree.SubElement(ref_r, qn("w:footnoteRef"))

            # Space separator after footnote number
            sp_r = etree.SubElement(fn_p, qn("w:r"))
            sp_t = etree.SubElement(sp_r, qn("w:t"))
            sp_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            sp_t.text = " "

            # Append formatted/markdown text runs into fn_p
            self._append_ooxml_text_runs(
                fn_p,
                fn_text,
                parse_markdown=parse_markdown,
                formatting=formatting,
                language=doc_lang,
            )

            if not is_xml_part:
                fn_part._blob = etree.tostring(
                    fn_root, xml_declaration=True, encoding="UTF-8", standalone=True
                )

            # Insert superscript <w:footnoteReference w:id="{next_id}"/> into anchor paragraph
            self._insert_footnote_reference_in_paragraph(
                target_para, next_id, match_text=match_text
            )

            await self._save_working_copy(entry)

        return {
            "status": "success",
            "document_id": document_id,
            "footnote_id": next_id,
            "location": location,
            "paragraph_index": resolved_para_idx,
            "anchored_after": match_text,
        }

    # ------------------------------------------------------------------
    # Atomic Batch Edit, Hybrid Layout Audit & Document Defaults
    # ------------------------------------------------------------------

    async def batch_edit(
        self,
        operations: List[Dict[str, Any]],
        document_id: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Execute an ordered list of Word authoring/layout/reference operations in 1 call with atomic rollback on error."""
        if not isinstance(operations, list) or not operations:
            raise ValueError("operations must be a non-empty list of operation dicts.")

        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)

        op_dispatch = {
            "add_heading": self.add_heading,
            "add_paragraph": self.add_paragraph,
            "insert_paragraph": self.insert_paragraph,
            "delete_paragraph": self.delete_paragraph,
            "format_paragraph": self.format_paragraph,
            "add_list": self.add_list,
            "add_table": self.add_table,
            "format_table": self.format_table,
            "add_image": self.add_image,
            "add_image_to_document": self.add_image,
            "configure_layout": self.configure_layout,
            "configure_document_layout": self.configure_layout,
            "add_reference": self.add_reference,
            "add_document_reference": self.add_reference,
            "add_footnote": self.add_footnote,
            "replace_text": self.replace_text,
            "replace_document_text": self.replace_text,
        }

        async with self._doc_lock(document_id):
            # Snapshot pre-batch document + metadata + defaults in memory for 100% atomic rollback
            snap_buf = io.BytesIO()
            await asyncio.to_thread(entry["docx_object"].save, snap_buf)
            snap_buf.seek(0)
            prev_meta = copy.deepcopy(entry["metadata"])
            prev_defaults = copy.deepcopy(entry.get("defaults") or {})
            prev_dirty = bool(entry.get("dirty", False))

            results: List[Dict[str, Any]] = []
            bookmarks_created: List[str] = []

            try:
                for idx, raw_op in enumerate(operations):
                    if not isinstance(raw_op, dict):
                        raise ValueError(f"Operation at index {idx} must be a JSON object/dict.")
                    op_name = str(
                        raw_op.get("op") or raw_op.get("action") or raw_op.get("type") or ""
                    ).strip().lower()
                    handler = op_dispatch.get(op_name)
                    if handler is None:
                        raise ValueError(
                            f"Unknown op '{op_name}' at index {idx}. Supported ops: {sorted(op_dispatch.keys())}"
                        )
                    kwargs = {
                        k: v
                        for k, v in raw_op.items()
                        if k not in ("op", "action", "type", "document_id")
                    }
                    try:
                        res = await handler(document_id=document_id, **kwargs)
                    except Exception as exc:
                        raise RuntimeError(f"__BATCH_OP_ERR__:{idx}:{op_name}:{exc}") from exc

                    # Keep per-op receipt compact
                    compact: Dict[str, Any] = {"index": idx, "op": op_name}
                    for keep_k in (
                        "paragraph_index",
                        "table_index",
                        "footnote_id",
                        "bookmark_name",
                        "target_bookmark",
                        "citation_tag",
                        "kind",
                        "replacements",
                        "item_count",
                        "deleted_index",
                        "section_index",
                        "orientation",
                    ):
                        if keep_k in res and res[keep_k] is not None:
                            compact[keep_k] = res[keep_k]
                    if res.get("bookmark_name"):
                        bookmarks_created.append(str(res["bookmark_name"]))
                    results.append(compact)
            except asyncio.CancelledError:
                snap_buf.seek(0)
                entry["docx_object"] = Document(snap_buf)
                entry["metadata"] = prev_meta
                entry["defaults"] = prev_defaults
                entry["dirty"] = prev_dirty
                raise
            except Exception as exc:
                # Atomic rollback to pre-batch snapshot so zero partial edits survive
                snap_buf.seek(0)
                entry["docx_object"] = await asyncio.to_thread(Document, snap_buf)
                entry["metadata"] = prev_meta
                entry["defaults"] = prev_defaults
                entry["dirty"] = prev_dirty

                msg = str(exc)
                if msg.startswith("__BATCH_OP_ERR__:"):
                    _, f_idx_s, f_op, f_err = msg.split(":", 3)
                    return {
                        "status": "error",
                        "action": "word_batch_edit",
                        "document_id": document_id,
                        "rolled_back": True,
                        "failed_index": int(f_idx_s),
                        "failed_op": f_op,
                        "error": f_err,
                        "hint": f"Fix operation #{f_idx_s} ('{f_op}') and retry; no partial edits were applied.",
                    }
                return {
                    "status": "error",
                    "action": "word_batch_edit",
                    "document_id": document_id,
                    "rolled_back": True,
                    "error": msg,
                    "hint": "Check operation names and arguments; no partial edits were applied.",
                }

            doc = entry["docx_object"]
            entry["metadata"]["paragraph_count"] = len(doc.paragraphs)
            entry["metadata"]["table_count"] = len(doc.tables)
            await self._save_working_copy(entry)

        out: Dict[str, Any] = {
            "status": "success",
            "document_id": document_id,
            "operations_completed": len(results),
            "paragraph_count": entry["metadata"]["paragraph_count"],
            "table_count": entry["metadata"]["table_count"],
            "results": results,
        }
        if bookmarks_created:
            out["bookmarks_created"] = bookmarks_created
        return sanitize_for_json(out)

    async def audit_layout(
        self,
        file_path: Optional[str] = None,
        document_id: Optional[str] = None,
        static_only: bool = False,
    ) -> Dict[str, Any]:
        """Run deterministic pagination, blank-page, orphan-table, break, and chart-axis audit on a .docx file."""
        temp_stage: Optional[Path] = None
        is_temp_doc = False
        target_path: Path

        if file_path and str(file_path).strip():
            target_path = resolve_file_path(file_path, must_exist=True, extensions=[".docx", ".dotx"])
        else:
            doc_id = self._resolve_document_id(document_id)
            entry = self._get_entry(doc_id)
            w_path = Path(entry["working_path"])
            is_temp_doc = bool(entry["metadata"].get("is_temporary", True))
            if entry.get("dirty") or not w_path.exists():
                temp_stage = self.temp_dir / f"audit_stage_{uuid.uuid4()}.docx"
                async with self._doc_lock(doc_id):
                    await asyncio.to_thread(entry["docx_object"].save, str(temp_stage))
                target_path = temp_stage
            else:
                target_path = w_path

        try:
            static_res = await asyncio.to_thread(audit_docx_static, target_path)
            out: Dict[str, Any] = {
                "status": "success",
                "file_path": str(target_path),
                "mode": "static_only" if static_only else "hybrid",
                **static_res,
            }
            if not static_only:
                if temp_stage is not None or is_temp_doc:
                    out["live_audit_skipped"] = (
                        "Document is unsaved or temporary (located in internal temp dir); save_document to a normal folder "
                        "first to run live Word pagination audit without macOS Grant Access dialogs."
                    )
                    out["mode"] = "static_only"
                elif not DEFAULT_CONFIG.get("enable_applescript", True):
                    out["live_audit_skipped"] = (
                        "AppleScript automation is disabled (M365_MCP_ENABLE_APPLESCRIPT=false)."
                    )
                    out["mode"] = "static_only"
                else:
                    live_res = await self.applescript.audit_word_layout_live(
                        str(target_path), close_if_opened=True
                    )
                    out.update(live_res)
            return sanitize_for_json(out)
        finally:
            if temp_stage and temp_stage.exists():
                try:
                    temp_stage.unlink()
                except OSError:
                    pass

    @classmethod
    def _set_xml_paragraph_alignment(cls, ppr_el, alignment: str) -> None:
        """Set <w:jc w:val='...'/> in valid ISO/IEC 29500-1 CT_PPr sequence order."""
        align_map = {
            "left": "left",
            "center": "center",
            "right": "right",
            "justify": "both",
            "both": "both",
        }
        val = align_map.get(str(alignment or "").strip().lower())
        if not val:
            return
        jc = ppr_el.find(qn("w:jc"))
        if jc is None:
            jc = OxmlElement("w:jc")
            cls._insert_child_ordered(ppr_el, jc, cls._P_PR_ORDER)
        jc.set(qn("w:val"), val)

    def _apply_document_defaults(self, doc, defaults: Dict[str, Any]) -> None:
        """Apply global document defaults to Normal style, FootnoteText style, and existing word/footnotes.xml paragraphs."""
        if not isinstance(defaults, dict):
            return

        # 1. Body / Normal style defaults
        try:
            normal_st = doc.styles["Normal"]
        except Exception:
            normal_st = None
        if normal_st is not None:
            align_map = {
                "left": WD_ALIGN_PARAGRAPH.LEFT,
                "center": WD_ALIGN_PARAGRAPH.CENTER,
                "right": WD_ALIGN_PARAGRAPH.RIGHT,
                "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
                "both": WD_ALIGN_PARAGRAPH.JUSTIFY,
            }
            if defaults.get("body_alignment"):
                al = align_map.get(str(defaults["body_alignment"]).strip().lower())
                if al is not None:
                    normal_st.paragraph_format.alignment = al
            if defaults.get("font_name") or defaults.get("font_family"):
                normal_st.font.name = str(defaults.get("font_name") or defaults.get("font_family"))
            if defaults.get("font_size") is not None:
                normal_st.font.size = Pt(float(defaults["font_size"]))
            if defaults.get("line_spacing") is not None:
                normal_st.paragraph_format.line_spacing = float(defaults["line_spacing"])
            if defaults.get("space_after") is not None:
                normal_st.paragraph_format.space_after = Pt(float(defaults["space_after"]))
            if defaults.get("space_before") is not None:
                normal_st.paragraph_format.space_before = Pt(float(defaults["space_before"]))

        # 2. Footnote alignment -> FootnoteText style + all existing footnote paragraphs in word/footnotes.xml
        fn_align = defaults.get("footnote_alignment")
        if fn_align:
            self._ensure_footnote_styles(doc)
            styles_el = doc.styles.element
            for st in styles_el.findall(qn("w:style")):
                if st.get(qn("w:styleId")) == "FootnoteText":
                    st_ppr = st.find(qn("w:pPr"))
                    if st_ppr is None:
                        st_ppr = OxmlElement("w:pPr")
                        # ISO/IEC 29500-1 §17.7.4.17 CT_Style: <w:pPr> precedes <w:rPr> / <w:tblPr> / <w:trPr> / <w:tcPr>
                        trailing_style_tags = {
                            qn("w:rPr"),
                            qn("w:tblPr"),
                            qn("w:trPr"),
                            qn("w:tcPr"),
                            qn("w:tblStylePr"),
                        }
                        inserted_ppr = False
                        for s_idx, s_child in enumerate(st):
                            if s_child.tag in trailing_style_tags:
                                st.insert(s_idx, st_ppr)
                                inserted_ppr = True
                                break
                        if not inserted_ppr:
                            st.append(st_ppr)
                    self._set_xml_paragraph_alignment(st_ppr, str(fn_align))
                    break

            for rel in doc.part.rels.values():
                if rel.reltype == RELATIONSHIP_TYPE.FOOTNOTES:
                    fn_part = rel.target_part
                    is_xml_part = hasattr(fn_part, "_element") and fn_part._element is not None
                    fn_root = fn_part._element if is_xml_part else etree.fromstring(fn_part.blob)
                    for fn_node in fn_root.findall(qn("w:footnote")):
                        if fn_node.get(qn("w:id")) in ("-1", "0"):
                            continue
                        for fp in fn_node.findall(qn("w:p")):
                            fp_pr = fp.find(qn("w:pPr"))
                            if fp_pr is None:
                                fp_pr = etree.Element(qn("w:pPr"))
                                fp.insert(0, fp_pr)
                            self._set_xml_paragraph_alignment(fp_pr, str(fn_align))
                    if not is_xml_part:
                        fn_part._blob = etree.tostring(
                            fn_root, xml_declaration=True, encoding="UTF-8", standalone=True
                        )
                    break

    @staticmethod
    def _merge_body_defaults(
        defaults: Optional[Dict[str, Any]], formatting: Optional[Dict[str, Any]]
    ) -> Optional[Dict[str, Any]]:
        """Merge document-level body defaults underneath per-paragraph formatting."""
        if not defaults or not isinstance(defaults, dict):
            return formatting
        base: Dict[str, Any] = {}
        if defaults.get("body_alignment"):
            base["alignment"] = defaults["body_alignment"]
        for k in ("font_name", "font_family", "font_size", "color", "line_spacing", "space_before", "space_after"):
            if defaults.get(k) is not None:
                base[k] = defaults[k]
        if formatting and isinstance(formatting, dict):
            base.update(formatting)
        return base or None

    @staticmethod
    def _merge_table_defaults(
        defaults: Optional[Dict[str, Any]],
        *,
        style: Optional[str],
        header_formatting: Optional[Dict[str, Any]],
        body_formatting: Optional[Dict[str, Any]],
        alternating_row_color: Optional[str],
        borders: Optional[Dict[str, Any]],
        cell_padding: Optional[Dict[str, float]],
        repeat_header: bool,
        table_alignment: Optional[str],
        cant_split_rows: bool,
    ) -> Dict[str, Any]:
        """Merge document-level table_preset defaults underneath explicit add_table parameters."""
        preset = (defaults or {}).get("table_preset") if isinstance(defaults, dict) else None
        if not isinstance(preset, dict):
            preset = {}

        def _merge_dict(base_d: Any, override_d: Optional[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
            if not isinstance(base_d, dict):
                return override_d
            merged = copy.deepcopy(base_d)
            if override_d:
                merged.update(override_d)
            return merged

        return {
            "style": style if style is not None else preset.get("style"),
            "header_formatting": _merge_dict(preset.get("header_formatting"), header_formatting),
            "body_formatting": _merge_dict(preset.get("body_formatting"), body_formatting),
            "alternating_row_color": (
                alternating_row_color
                if alternating_row_color is not None
                else preset.get("alternating_row_color")
            ),
            "borders": _merge_dict(preset.get("borders"), borders),
            "cell_padding": _merge_dict(preset.get("cell_padding"), cell_padding),
            "repeat_header": repeat_header or bool(preset.get("repeat_header", False)),
            "table_alignment": (
                table_alignment if table_alignment is not None else preset.get("table_alignment")
            ),
            "cant_split_rows": (
                cant_split_rows
                if cant_split_rows is not True
                else bool(preset.get("cant_split_rows", True))
            ),
        }

    # ------------------------------------------------------------------
    # Footnote, Language & Section Header/Footer Auto-Width Helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _normalize_bcp47_language(raw: Optional[str]) -> Optional[str]:
        return normalize_bcp47_language(raw)

    @classmethod
    def _set_document_language(cls, doc, lang: str) -> None:
        """Set Word core language, styles.xml docDefaults/Normal w:lang, and update existing w:lang overrides."""
        doc.core_properties.language = lang
        styles_el = doc.styles.element

        # 1. <w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="..."/>
        doc_defaults = styles_el.find(qn("w:docDefaults"))
        if doc_defaults is None:
            doc_defaults = OxmlElement("w:docDefaults")
            styles_el.insert(0, doc_defaults)
        rpr_default = doc_defaults.find(qn("w:rPrDefault"))
        if rpr_default is None:
            rpr_default = OxmlElement("w:rPrDefault")
            doc_defaults.insert(0, rpr_default)
        rpr = rpr_default.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            rpr_default.append(rpr)
        lang_el = rpr.find(qn("w:lang"))
        if lang_el is None:
            lang_el = OxmlElement("w:lang")
            rpr.append(lang_el)
        lang_el.set(qn("w:val"), lang)

        # 2. Default paragraph style (Normal)
        for st in styles_el.findall(qn("w:style")):
            if st.get(qn("w:type")) == "paragraph" and (
                st.get(qn("w:default")) == "1" or st.get(qn("w:styleId")) == "Normal"
            ):
                st_rpr = st.find(qn("w:rPr"))
                if st_rpr is None:
                    st_rpr = OxmlElement("w:rPr")
                    st.append(st_rpr)
                st_lang = st_rpr.find(qn("w:lang"))
                if st_lang is None:
                    st_lang = OxmlElement("w:lang")
                    st_rpr.append(st_lang)
                st_lang.set(qn("w:val"), lang)

        # 3. Update any existing explicit <w:lang> tags on body and header/footer runs
        for existing_lang in doc.element.body.findall(f".//{qn('w:lang')}"):
            existing_lang.set(qn("w:val"), lang)
        for sec in doc.sections:
            for slot in ("header", "footer", "first_page_header", "first_page_footer"):
                hf = getattr(sec, slot, None)
                if hf is not None and not hf.is_linked_to_previous:
                    for existing_lang in hf._element.findall(f".//{qn('w:lang')}"):
                        existing_lang.set(qn("w:val"), lang)

    @staticmethod
    def _section_printable_dxa(section) -> int:
        pw = getattr(section, "page_width", None) or Inches(8.5)
        lm = getattr(section, "left_margin", None) or Inches(1.0)
        rm = getattr(section, "right_margin", None) or Inches(1.0)
        printable_emu = int(pw) - int(lm) - int(rm)
        return max(0, int(round(printable_emu / 635.0)))

    @staticmethod
    def _section_page_width_dxa(section) -> int:
        pw = getattr(section, "page_width", None) or Inches(8.5)
        return max(0, int(round(int(pw) / 635.0)))

    @classmethod
    def _hf_has_content(cls, hf_el) -> bool:
        if hf_el.findall(f".//{qn('w:tbl')}") or hf_el.findall(f".//{qn('w:drawing')}") or hf_el.findall(f".//{qn('w:pict')}"):
            return True
        if hf_el.findall(f".//{qn('w:tab')}") or hf_el.findall(f".//{qn('w:fldSimple')}") or hf_el.findall(f".//{qn('w:instrText')}"):
            return True
        for t in hf_el.findall(f".//{qn('w:t')}"):
            if t.text and t.text.strip():
                return True
        return False

    @classmethod
    def _clone_and_resize_header_footer(
        cls,
        doc,
        sec_idx: int,
        slot_name: str,
        old_printable_dxa: int,
        new_printable_dxa: int,
        *,
        old_page_dxa: int = 0,
        new_page_dxa: int = 0,
    ) -> None:
        """Clone an inherited header/footer from the nearest linked ancestor section and resize widths."""
        src_hf = None
        src_idx = -1
        for idx in range(sec_idx - 1, -1, -1):
            cand = getattr(doc.sections[idx], slot_name)
            if not cand.is_linked_to_previous or idx == 0:
                src_hf = cand
                src_idx = idx
                break
        if src_hf is None or not cls._hf_has_content(src_hf._element):
            return

        src_printable_dxa = cls._section_printable_dxa(doc.sections[src_idx]) or old_printable_dxa
        src_page_dxa = cls._section_page_width_dxa(doc.sections[src_idx]) or old_page_dxa

        dst_hf = getattr(doc.sections[sec_idx], slot_name)
        dst_hf.is_linked_to_previous = False

        # Copy relationships (images/logos, hyperlinks, etc.) and build old->new rId map
        rid_map: Dict[str, str] = {}
        for old_rid, rel in src_hf.part.rels.items():
            if rel.is_external:
                new_rid = dst_hf.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            else:
                new_rid = dst_hf.part.relate_to(rel.target_part, rel.reltype)
            rid_map[old_rid] = new_rid

        # Replace default empty XML in dst_hf with deep-copied children from src_hf
        dst_el = dst_hf._element
        for child in list(dst_el):
            dst_el.remove(child)

        r_attrs = (
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed",
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id",
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}link",
        )
        for child in list(src_hf._element):
            cloned = copy.deepcopy(child)
            if rid_map:
                for node in cloned.iter():
                    for attr in r_attrs:
                        val = node.get(attr)
                        if val in rid_map:
                            node.set(attr, rid_map[val])
            dst_el.append(cloned)

        cls._resize_hf_element_widths(
            dst_el,
            src_printable_dxa,
            new_printable_dxa,
            old_page_dxa=src_page_dxa,
            new_page_dxa=new_page_dxa,
        )

    @staticmethod
    def _resize_hf_element_widths(
        hf_el,
        old_dxa: int,
        new_dxa: int,
        *,
        old_page_dxa: int = 0,
        new_page_dxa: int = 0,
    ) -> None:
        """Resize right/center tab stops, full-width tables, divider rules, and full-bleed banner shapes in a header/footer."""
        if (old_dxa <= 0 or new_dxa <= 0 or abs(new_dxa - old_dxa) <= 20) and (
            old_page_dxa <= 0 or new_page_dxa <= 0 or abs(new_page_dxa - old_page_dxa) <= 20
        ):
            return
        scale = float(new_dxa) / float(old_dxa) if (old_dxa > 0 and new_dxa > 0) else 1.0

        # 1. Right-aligned and center-aligned paragraph tab stops
        for tab in hf_el.findall(f".//{qn('w:tab')}"):
            t_val = (tab.get(qn("w:val")) or "").lower()
            raw_pos = tab.get(qn("w:pos"))
            if not raw_pos or not raw_pos.lstrip("-").isdigit():
                continue
            pos = int(raw_pos)
            if t_val == "right" and pos >= int(old_dxa * 0.80):
                tab.set(qn("w:pos"), str(new_dxa))
            elif t_val == "center" and int(old_dxa * 0.35) <= pos <= int(old_dxa * 0.65):
                tab.set(qn("w:pos"), str(new_dxa // 2))

        # 2. Full-width header/footer tables (dxa widths near old printable width)
        for tbl in hf_el.findall(f".//{qn('w:tbl')}"):
            tbl_pr = tbl.find(qn("w:tblPr"))
            tbl_w_el = tbl_pr.find(qn("w:tblW")) if tbl_pr is not None else None
            tbl_w_dxa = 0
            if tbl_w_el is not None and (tbl_w_el.get(qn("w:type")) or "dxa") == "dxa":
                raw_w = tbl_w_el.get(qn("w:w")) or "0"
                if raw_w.isdigit():
                    tbl_w_dxa = int(raw_w)
            grid = tbl.find(qn("w:tblGrid"))
            grid_cols = grid.findall(qn("w:gridCol")) if grid is not None else []
            grid_sum = sum(
                int(gc.get(qn("w:w"))) for gc in grid_cols if (gc.get(qn("w:w")) or "").isdigit()
            )
            eff_tbl_w = tbl_w_dxa or grid_sum
            if eff_tbl_w >= int(old_dxa * 0.80):
                if tbl_w_el is not None and (tbl_w_el.get(qn("w:type")) or "dxa") == "dxa":
                    tbl_w_el.set(qn("w:w"), str(new_dxa))
                if grid_cols and grid_sum > 0:
                    scaled_cols = [max(180, int(round(int(gc.get(qn("w:w"))) * scale))) for gc in grid_cols if (gc.get(qn("w:w")) or "").isdigit()]
                    if len(scaled_cols) == len(grid_cols):
                        diff = new_dxa - sum(scaled_cols)
                        scaled_cols[-1] = max(180, scaled_cols[-1] + diff)
                        for gc, new_w in zip(grid_cols, scaled_cols):
                            gc.set(qn("w:w"), str(new_w))
                for tr in tbl.findall(qn("w:tr")):
                    tcs = tr.findall(qn("w:tc"))
                    tc_ws = []
                    for tc in tcs:
                        tc_pr = tc.find(qn("w:tcPr"))
                        tc_w = tc_pr.find(qn("w:tcW")) if tc_pr is not None else None
                        if tc_w is not None and (tc_w.get(qn("w:type")) or "dxa") == "dxa" and (tc_w.get(qn("w:w")) or "").isdigit():
                            tc_ws.append((tc_w, int(tc_w.get(qn("w:w")))))
                    if tc_ws and sum(w for _, w in tc_ws) >= int(old_dxa * 0.80):
                        new_tc_ws = [max(180, int(round(w * scale))) for _, w in tc_ws]
                        diff = new_dxa - sum(new_tc_ws)
                        new_tc_ws[-1] = max(180, new_tc_ws[-1] + diff)
                        for (tc_w, _), nw in zip(tc_ws, new_tc_ws):
                            tc_w.set(qn("w:w"), str(nw))

        # 3. Full-bleed banner shapes (matching page width, e.g. 8.5" -> 11.0") and horizontal divider rules
        old_emu = old_dxa * 635
        new_emu = new_dxa * 635
        old_page_emu = old_page_dxa * 635 if old_page_dxa > 0 else 0
        new_page_emu = new_page_dxa * 635 if new_page_dxa > 0 else 0
        for tag_q in (
            "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent",
            "{http://schemas.openxmlformats.org/drawingml/2006/main}ext",
        ):
            for ext in hf_el.findall(f".//{tag_q}"):
                cx_s = ext.get("cx")
                cy_s = ext.get("cy")
                if cx_s and cy_s and cx_s.isdigit() and cy_s.isdigit():
                    cx, cy = int(cx_s), int(cy_s)
                    aspect = float(cx) / float(max(cy, 1))
                    # Full-bleed page-width accent bar/banner (e.g. 8.5" letterhead accent bar)
                    if (
                        old_page_emu > 0
                        and new_page_emu > 0
                        and cx >= int(old_page_emu * 0.94)
                        and (cy <= 914400 or aspect >= 6.0)
                    ):
                        ext.set("cx", str(new_page_emu))
                    # Printable-width divider rule or wide accent bar (skip square/tall logos)
                    elif (
                        old_emu > 0
                        and new_emu > 0
                        and cx >= int(old_emu * 0.80)
                        and (cy <= 228600 or aspect >= 8.0)
                    ):
                        ext.set("cx", str(new_emu))

    @staticmethod
    def _get_or_create_footnotes_part(doc):
        """Return (part, root_element, is_xml_part) for word/footnotes.xml with mandatory Word separators."""
        w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

        fn_part = None
        for rel in doc.part.rels.values():
            if rel.reltype == RELATIONSHIP_TYPE.FOOTNOTES:
                fn_part = rel.target_part
                break

        if fn_part is not None:
            if hasattr(fn_part, "_element") and fn_part._element is not None:
                root = fn_part._element
                is_xml_part = True
            else:
                root = etree.fromstring(fn_part.blob)
                is_xml_part = False
        else:
            root = etree.Element(f"{{{w_ns}}}footnotes", nsmap={"w": w_ns, "r": r_ns})
            blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            fn_part = Part(
                PackURI("/word/footnotes.xml"),
                CONTENT_TYPE.WML_FOOTNOTES,
                blob=blob,
                package=doc.part.package,
            )
            doc.part.relate_to(fn_part, RELATIONSHIP_TYPE.FOOTNOTES)
            is_xml_part = False

        # Ensure Office 365 for Mac mandatory separator (id=-1) and continuationSeparator (id=0)
        existing_ids = {el.get(qn("w:id")) for el in root.findall(qn("w:footnote"))}
        if "-1" not in existing_ids:
            sep_fn = etree.Element(qn("w:footnote"))
            sep_fn.set(qn("w:type"), "separator")
            sep_fn.set(qn("w:id"), "-1")
            p = etree.SubElement(sep_fn, qn("w:p"))
            ppr = etree.SubElement(p, qn("w:pPr"))
            sp = etree.SubElement(ppr, qn("w:spacing"))
            sp.set(qn("w:after"), "0")
            sp.set(qn("w:line"), "240")
            sp.set(qn("w:lineRule"), "auto")
            r = etree.SubElement(p, qn("w:r"))
            etree.SubElement(r, qn("w:separator"))
            root.insert(0, sep_fn)
        if "0" not in existing_ids:
            csep_fn = etree.Element(qn("w:footnote"))
            csep_fn.set(qn("w:type"), "continuationSeparator")
            csep_fn.set(qn("w:id"), "0")
            p = etree.SubElement(csep_fn, qn("w:p"))
            ppr = etree.SubElement(p, qn("w:pPr"))
            sp = etree.SubElement(ppr, qn("w:spacing"))
            sp.set(qn("w:after"), "0")
            sp.set(qn("w:line"), "240")
            sp.set(qn("w:lineRule"), "auto")
            r = etree.SubElement(p, qn("w:r"))
            etree.SubElement(r, qn("w:continuationSeparator"))
            insert_idx = 1 if len(root) >= 1 and root[0].get(qn("w:id")) == "-1" else 0
            root.insert(insert_idx, csep_fn)

        return fn_part, root, is_xml_part

    @staticmethod
    def _ensure_footnote_styles(doc) -> None:
        """Ensure FootnoteReference (superscript character style) and FootnoteText (paragraph style) exist."""
        styles_el = doc.styles.element
        existing_ids = {st.get(qn("w:styleId")) for st in styles_el.findall(qn("w:style"))}

        if "FootnoteReference" not in existing_ids:
            st = OxmlElement("w:style")
            st.set(qn("w:type"), "character")
            st.set(qn("w:styleId"), "FootnoteReference")
            nm = OxmlElement("w:name")
            nm.set(qn("w:val"), "footnote reference")
            st.append(nm)
            bo = OxmlElement("w:basedOn")
            bo.set(qn("w:val"), "DefaultParagraphFont")
            st.append(bo)
            rpr = OxmlElement("w:rPr")
            va = OxmlElement("w:vertAlign")
            va.set(qn("w:val"), "superscript")
            rpr.append(va)
            st.append(rpr)
            styles_el.append(st)

        if "FootnoteText" not in existing_ids:
            st = OxmlElement("w:style")
            st.set(qn("w:type"), "paragraph")
            st.set(qn("w:styleId"), "FootnoteText")
            nm = OxmlElement("w:name")
            nm.set(qn("w:val"), "footnote text")
            st.append(nm)
            bo = OxmlElement("w:basedOn")
            bo.set(qn("w:val"), "Normal")
            st.append(bo)
            ppr = OxmlElement("w:pPr")
            sp = OxmlElement("w:spacing")
            sp.set(qn("w:after"), "0")
            sp.set(qn("w:line"), "240")
            sp.set(qn("w:lineRule"), "auto")
            ppr.append(sp)
            st.append(ppr)
            rpr = OxmlElement("w:rPr")
            sz = OxmlElement("w:sz")
            sz.set(qn("w:val"), "18")  # 9pt
            szcs = OxmlElement("w:szCs")
            szcs.set(qn("w:val"), "18")
            rpr.append(sz)
            rpr.append(szcs)
            st.append(rpr)
            styles_el.append(st)

    @staticmethod
    def _ensure_settings_footnote_pr(doc) -> None:
        """Register separator (-1) and continuationSeparator (0) in word/settings.xml <w:footnotePr>."""
        settings_el = doc.settings.element
        if settings_el.find(qn("w:footnotePr")) is not None:
            return
        fn_pr = OxmlElement("w:footnotePr")
        for fid in ("-1", "0"):
            fn_el = OxmlElement("w:footnote")
            fn_el.set(qn("w:id"), fid)
            fn_pr.append(fn_el)
        # Maintain valid CT_Settings schema order (w:updateFields precedes w:footnotePr; endnotePr/compat/rsids follow)
        trailing = {
            qn("w:endnotePr"),
            qn("w:compat"),
            qn("w:docVars"),
            qn("w:rsids"),
            qn("w:themeFontLang"),
            qn("w:clrSchemeMapping"),
        }
        for idx, child in enumerate(settings_el):
            if child.tag in trailing:
                settings_el.insert(idx, fn_pr)
                return
        settings_el.append(fn_pr)

    @classmethod
    def _append_ooxml_text_runs(
        cls,
        p_el,
        text: str,
        *,
        parse_markdown: bool = True,
        formatting: Optional[Dict[str, Any]] = None,
        language: Optional[str] = None,
    ) -> None:
        """Append plain or **bold**/*italic* markdown runs onto a raw lxml <w:p> element."""
        fmt = formatting if isinstance(formatting, dict) else {}

        def _make_run(chunk: str, bold_override: bool = False, italic_override: bool = False) -> None:
            r = etree.SubElement(p_el, qn("w:r"))
            rpr = etree.SubElement(r, qn("w:rPr"))
            has_rpr = False
            if fmt.get("font_name") or fmt.get("font_family"):
                fname = str(fmt.get("font_name") or fmt.get("font_family"))
                rf = etree.SubElement(rpr, qn("w:rFonts"))
                rf.set(qn("w:ascii"), fname)
                rf.set(qn("w:hAnsi"), fname)
                has_rpr = True
            if bold_override or fmt.get("bold"):
                etree.SubElement(rpr, qn("w:b"))
                has_rpr = True
            if italic_override or fmt.get("italic"):
                etree.SubElement(rpr, qn("w:i"))
                has_rpr = True
            raw_color = fmt.get("color", fmt.get("font_color"))
            if isinstance(raw_color, str):
                norm_c = cls._normalize_hex_color(raw_color)
                if norm_c:
                    clr = etree.SubElement(rpr, qn("w:color"))
                    clr.set(qn("w:val"), norm_c)
                    has_rpr = True
            if fmt.get("font_size") is not None:
                half_pt = str(int(round(float(fmt["font_size"]) * 2)))
                sz = etree.SubElement(rpr, qn("w:sz"))
                sz.set(qn("w:val"), half_pt)
                szcs = etree.SubElement(rpr, qn("w:szCs"))
                szcs.set(qn("w:val"), half_pt)
                has_rpr = True
            if language:
                lg = etree.SubElement(rpr, qn("w:lang"))
                lg.set(qn("w:val"), language)
                has_rpr = True
            if not has_rpr:
                r.remove(rpr)
            t = etree.SubElement(r, qn("w:t"))
            if chunk.startswith(" ") or chunk.endswith(" ") or "  " in chunk:
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t.text = chunk

        if not parse_markdown or "*" not in text:
            _make_run(text)
            return

        matches = list(cls._INLINE_MD_RE.finditer(text))
        if not matches:
            _make_run(text)
            return

        pos = 0
        for m in matches:
            if m.start() > pos:
                _make_run(text[pos : m.start()])
            if m.group(1) is not None:
                _make_run(m.group(1), bold_override=True)
            else:
                _make_run(m.group(2), italic_override=True)
            pos = m.end()
        if pos < len(text):
            _make_run(text[pos:])

    @staticmethod
    def _insert_footnote_reference_in_paragraph(
        para,
        footnote_id: int,
        match_text: Optional[str] = None,
    ) -> None:
        """Insert a superscript <w:footnoteReference w:id='...'> run at the end of para or right after match_text."""
        fn_run = OxmlElement("w:r")
        fn_rpr = OxmlElement("w:rPr")
        fn_rstyle = OxmlElement("w:rStyle")
        fn_rstyle.set(qn("w:val"), "FootnoteReference")
        fn_rpr.append(fn_rstyle)
        fn_run.append(fn_rpr)
        fn_ref = OxmlElement("w:footnoteReference")
        fn_ref.set(qn("w:id"), str(footnote_id))
        fn_run.append(fn_ref)

        p_el = para._p
        if not match_text:
            p_el.append(fn_run)
            return

        # Locate exact run containing the end of the first match_text occurrence
        runs = [child for child in p_el if child.tag == qn("w:r")]
        run_spans: List[tuple[Any, int, int, str]] = []
        cursor = 0
        for r_el in runs:
            r_txt = "".join(t.text or "" for t in r_el.findall(qn("w:t")))
            run_spans.append((r_el, cursor, cursor + len(r_txt), r_txt))
            cursor += len(r_txt)

        full_text = "".join(s[3] for s in run_spans)
        idx = full_text.find(match_text)
        if idx < 0:
            p_el.append(fn_run)
            return
        end_pos = idx + len(match_text)

        for r_el, r_start, r_end, r_txt in run_spans:
            if r_start < end_pos <= r_end:
                split_offset = end_pos - r_start
                p_idx = list(p_el).index(r_el)
                if split_offset < len(r_txt):
                    # Split this run preserving <w:rPr> on both halves
                    before_txt = r_txt[:split_offset]
                    after_txt = r_txt[split_offset:]
                    for t_node in list(r_el.findall(qn("w:t"))):
                        r_el.remove(t_node)
                    t_before = OxmlElement("w:t")
                    if before_txt.startswith(" ") or before_txt.endswith(" "):
                        t_before.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    t_before.text = before_txt
                    r_el.append(t_before)

                    tail_run = OxmlElement("w:r")
                    orig_rpr = r_el.find(qn("w:rPr"))
                    if orig_rpr is not None:
                        tail_run.append(copy.deepcopy(orig_rpr))
                    t_after = OxmlElement("w:t")
                    if after_txt.startswith(" ") or after_txt.endswith(" "):
                        t_after.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    t_after.text = after_txt
                    tail_run.append(t_after)

                    p_el.insert(p_idx + 1, fn_run)
                    p_el.insert(p_idx + 2, tail_run)
                else:
                    p_el.insert(p_idx + 1, fn_run)
                return

        p_el.append(fn_run)

    # ------------------------------------------------------------------
    # Save / Export
    # ------------------------------------------------------------------

    async def save_document(
        self,
        document_id: Optional[str] = None,
        file_path: Optional[str] = None,
        format: str = "docx",
        refresh_fields: Optional[bool] = None,
        close_after: bool = False,
    ) -> Dict[str, Any]:
        """Save a Word document in-place or to a new path (.docx, .pdf, .rtf, .txt, .doc)."""
        document_id = self._resolve_document_id(document_id)
        entry = self._get_entry(document_id)
        doc = entry["docx_object"]
        snapshot = entry.get("ooxml_snapshot") or {}
        fmt = format.lower().lstrip(".")
        if fmt not in ("docx", "pdf", "rtf", "txt", "doc"):
            raise ValueError(f"Unsupported format: '{format}'. Supported: docx, pdf, rtf, txt, doc.")

        if file_path:
            save_path = resolve_file_path(file_path, must_exist=False, for_write=True)
        else:
            if entry["metadata"].get("is_temporary", True):
                raise ValueError(
                    "Document has no saved path yet; provide file_path to save."
                )
            save_path = assert_safe_write_path(Path(entry["working_path"]))
            if fmt != "docx" and save_path.suffix.lower() != f".{fmt}":
                save_path = assert_safe_write_path(save_path.with_suffix(f".{fmt}"))

        if not save_path.suffix:
            save_path = assert_safe_write_path(
                save_path.with_suffix(f".{fmt}"), raw_input=file_path
            )
        save_path.parent.mkdir(parents=True, exist_ok=True)

        def _save_with_preserve(tmp_target: str) -> None:
            doc.save(tmp_target)
            if snapshot:
                reconcile_ooxml_package(
                    Path(tmp_target),
                    snapshot,
                    deleted_parts=entry.get("deleted_ooxml_parts"),
                )

        if fmt == "docx":
            clean_open_live_name: Optional[str] = None
            if DEFAULT_CONFIG.get("enable_applescript", True):
                try:
                    if await self.applescript.is_app_running(self.applescript.word_app):
                        for ldoc in await self.applescript.list_open_word_documents():
                            if self.applescript._matches_open_word_doc(
                                str(ldoc.get("name") or ""),
                                str(ldoc.get("full_name") or ""),
                                save_path,
                            ):
                                if not ldoc.get("saved", True):
                                    raise RuntimeError(
                                        f"File '{ldoc.get('name') or save_path.name}' is currently open in Microsoft Word "
                                        "with unsaved manual changes. Save in Word first (Cmd+S or word_live_save) before "
                                        "running save_document so your unsaved edits are not lost."
                                    )
                                clean_open_live_name = str(ldoc.get("name") or "") or None
                                break
                except (TimeoutError, PermissionError):
                    raise
                except RuntimeError as exc:
                    if "unsaved manual changes" in str(exc).lower():
                        raise
                    logger.warning(f"Could not verify live Word open state before save_document: {exc}")
                except Exception as exc:
                    logger.warning(f"Could not verify live Word open state before save_document: {exc}")
            async with self._get_handle_lock(document_id):
                if document_id not in self.active_documents:
                    raise ValueError(f"Document '{document_id}' was closed before save could complete.")
                await asyncio.to_thread(atomic_save_via_temp, _save_with_preserve, save_path)
                entry["working_path"] = save_path
                entry["metadata"]["file_path"] = str(save_path)
                entry["metadata"]["is_temporary"] = False
                entry["dirty"] = False

            fields_refresh_info: Optional[Dict[str, Any]] = None
            if refresh_fields is True:
                if not DEFAULT_CONFIG.get("enable_applescript", True):
                    raise RuntimeError(
                        "refresh_fields=True requires Microsoft Word AppleScript automation, which is disabled "
                        "(M365_MCP_ENABLE_APPLESCRIPT=false)."
                    )
                if clean_open_live_name:
                    # Close stale clean Word buffer so update_word_fields reloads the newly written .docx from disk
                    await self.applescript.close_word_document(
                        document_name=clean_open_live_name, save_changes="no"
                    )
                fields_refresh_info = await self.applescript.update_word_fields(
                    file_path=str(save_path),
                    save_after=True,
                    close_if_opened=True,
                )

            logger.info(f"Saved Word document to {save_path}")
            out: Dict[str, Any] = {
                "status": "success",
                "document_id": document_id,
                "file_path": str(save_path),
                "format": "docx",
            }
            if fields_refresh_info is not None:
                out["fields_refreshed"] = True
                out["toc_updated"] = fields_refresh_info.get("toc_updated", 0)
                out["tof_updated"] = fields_refresh_info.get("tof_updated", 0)
                out["fields_updated"] = fields_refresh_info.get("fields_updated", 0)
                if fields_refresh_info.get("footnote_fields_updated"):
                    out["footnote_fields_updated"] = fields_refresh_info["footnote_fields_updated"]
                if fields_refresh_info.get("cross_ref_repass_updated"):
                    out["cross_ref_repass_updated"] = fields_refresh_info["cross_ref_repass_updated"]
            if close_after:
                await self.close_document(document_id=document_id, save_before_close=False)
                out["closed"] = True
            if get_client_project_dir() is not None and not is_within_trusted_project_dir(save_path):
                out["grant_access_notice"] = (
                    "Saved outside the active Project Working Folder; opening this file live in Microsoft Word "
                    "may prompt the user for macOS Grant Access."
                )
            return out

        if fmt in ("pdf", "rtf", "txt", "doc"):
            if not DEFAULT_CONFIG.get("enable_applescript", True):
                raise RuntimeError(
                    f"Exporting to '{fmt}' requires Microsoft Word AppleScript automation, which is disabled "
                    "(M365_MCP_ENABLE_APPLESCRIPT=false). Save as 'docx', or enable AppleScript."
                )
            # Stage in-memory edits to a temporary .docx (never clobbering entry['working_path'] or bypassing write fences)
            export_staging: Optional[Path] = None
            source_for_export = Path(entry["working_path"])
            in_trusted_project = is_within_trusted_project_dir(save_path)
            needs_staging = (
                entry.get("dirty")
                or entry["metadata"].get("is_temporary", True)
                or not source_for_export.exists()
                or (in_trusted_project and not is_within_trusted_project_dir(source_for_export))
            )
            live_name = ""
            was_already_open = True
            should_refresh = (refresh_fields is True) or (
                fmt == "pdf" and refresh_fields is not False and self._doc_has_fields(doc)
            )
            fields_refreshed = False
            try:
                if needs_staging:
                    stage_dir = save_path.parent if in_trusted_project else self.temp_dir
                    stage_prefix = ".m365_export_stage_" if in_trusted_project else "export_stage_"
                    export_staging = stage_dir / f"{stage_prefix}{uuid.uuid4()}.docx"
                    async with self._get_handle_lock(document_id):
                        await asyncio.to_thread(_save_with_preserve, str(export_staging))
                    source_for_export = export_staging
                open_res = await self.applescript.open_word_file(
                    str(source_for_export), read_only=False, activate=False
                )
                live_name = open_res["document_name"]
                was_already_open = bool(open_res.get("already_open"))
                if was_already_open and not open_res.get("saved", True):
                    raise RuntimeError(
                        f"File '{live_name}' is currently open in Microsoft Word with unsaved manual changes. "
                        "Save in Word first (Cmd+S or word_live_save) before exporting."
                    )
                if should_refresh:
                    await self.applescript.update_word_fields(
                        document_name=live_name,
                        save_after=False,
                        close_if_opened=False,
                    )
                    fields_refreshed = True
                await self.applescript.save_word_document(
                    document_name=live_name,
                    file_path=str(save_path),
                    file_format=fmt,
                )
            finally:
                if not was_already_open and live_name:
                    try:
                        await self.applescript.close_word_document(
                            document_name=live_name, save_changes="no"
                        )
                    except Exception as exc:
                        logger.debug(f"Cleanup close_word_document skipped for '{live_name}': {exc}")
                if export_staging and export_staging.exists():
                    try:
                        export_staging.unlink()
                    except OSError:
                        pass
            out_exp: Dict[str, Any] = {
                "status": "success",
                "document_id": document_id,
                "file_path": str(save_path),
                "format": fmt,
                "method": "applescript_export",
            }
            if fields_refreshed:
                out_exp["fields_refreshed"] = True
            if close_after:
                await self.close_document(document_id=document_id, save_before_close=False)
                out_exp["closed"] = True
            return out_exp

        raise ValueError(f"Unsupported format: '{format}'. Supported: docx, pdf, rtf, txt, doc.")

    # ------------------------------------------------------------------
    # Formatting & Metadata Helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _normalize_hex_color(color: Any) -> Optional[str]:
        """Normalize a hex color ('#1F4E79' or '1f4e79') to 6-char uppercase RGB."""
        if color is None:
            return None
        raw = str(color).strip().lstrip("#").upper()
        if len(raw) == 3 and all(ch in "0123456789ABCDEF" for ch in raw):
            return "".join(ch * 2 for ch in raw)
        if len(raw) == 6 and all(ch in "0123456789ABCDEF" for ch in raw):
            return raw
        logger.warning(f"Invalid hex color: {color}")
        return None

    _TC_PR_ORDER = (
        "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders",
        "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    )
    _P_PR_ORDER = (
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
        "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
        "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
        "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
        "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
        "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
    )

    @staticmethod
    def _insert_child_ordered(parent, child, order: tuple[str, ...]) -> None:
        """Insert an OOXML element respecting ECMA-376 sequence order."""
        local = child.tag.rsplit("}", 1)[-1]
        try:
            target_rank = order.index(local)
        except ValueError:
            parent.append(child)
            return
        for idx, existing in enumerate(parent):
            ex_local = existing.tag.rsplit("}", 1)[-1]
            if ex_local in order and order.index(ex_local) > target_rank:
                parent.insert(idx, child)
                return
        parent.append(child)

    @classmethod
    def _set_cell_shading(cls, cell, hex_color: str) -> None:
        norm = cls._normalize_hex_color(hex_color)
        if not norm:
            return
        tcPr = cell._tc.get_or_add_tcPr()
        for existing in tcPr.findall(qn("w:shd")):
            tcPr.remove(existing)
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), norm)
        cls._insert_child_ordered(tcPr, shd, cls._TC_PR_ORDER)

    @classmethod
    def _set_cell_margins(
        cls,
        cell,
        top: Optional[float] = None,
        bottom: Optional[float] = None,
        left: Optional[float] = None,
        right: Optional[float] = None,
    ) -> None:
        """Set cell padding in points (converted to twips: 1pt = 20 dxa)."""
        tcPr = cell._tc.get_or_add_tcPr()
        for existing in tcPr.findall(qn("w:tcMar")):
            tcPr.remove(existing)
        tcMar = OxmlElement("w:tcMar")
        for edge, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
            if val is not None:
                node = OxmlElement(f"w:{edge}")
                node.set(qn("w:w"), str(int(round(float(val) * 20))))
                node.set(qn("w:type"), "dxa")
                tcMar.append(node)
        cls._insert_child_ordered(tcPr, tcMar, cls._TC_PR_ORDER)

    @classmethod
    def _set_table_borders(cls, table, borders: Dict[str, Any]) -> None:
        """Set XML borders on a Word table (supports uniform or per-edge definitions)."""
        tblPr = table._tbl.tblPr
        for existing in tblPr.findall(qn("w:tblBorders")):
            tblPr.remove(existing)
        tblBorders = OxmlElement("w:tblBorders")

        default_style = str(borders.get("style", "single"))
        default_color = cls._normalize_hex_color(borders.get("color")) or "BFBFBF"
        default_size = str(int(borders.get("size", 4)))

        edges = ("top", "left", "bottom", "right", "insideH", "insideV")
        for edge in edges:
            spec = borders.get(edge)
            if spec is None:
                edge_style, edge_color, edge_size = default_style, default_color, default_size
            elif isinstance(spec, str):
                edge_style, edge_color, edge_size = spec, default_color, default_size
            elif isinstance(spec, dict):
                edge_style = str(spec.get("style", default_style))
                edge_color = cls._normalize_hex_color(spec.get("color")) or default_color
                edge_size = str(int(spec.get("size", default_size)))
            elif spec is False:
                edge_style, edge_color, edge_size = "none", "auto", "0"
            else:
                edge_style, edge_color, edge_size = default_style, default_color, default_size

            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), edge_style)
            if edge_style != "none":
                el.set(qn("w:sz"), edge_size)
                el.set(qn("w:space"), "0")
                el.set(qn("w:color"), edge_color)
            tblBorders.append(el)
        tblPr.append(tblBorders)

    @staticmethod
    def _set_row_repeat_header(row) -> None:
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))

    @staticmethod
    def _set_row_cant_split(row) -> None:
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))

    @classmethod
    def _set_cell_borders(cls, cell, borders: Dict[str, Any]) -> None:
        """Set explicit cell-level w:tcBorders edges (e.g. accounting top thin / bottom double)."""
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = tcPr.find(qn("w:tcBorders"))
        if tcBorders is None:
            tcBorders = OxmlElement("w:tcBorders")
            cls._insert_child_ordered(tcPr, tcBorders, cls._TC_PR_ORDER)
        for edge, spec in borders.items():
            if edge not in ("top", "left", "bottom", "right"):
                continue
            for existing in tcBorders.findall(qn(f"w:{edge}")):
                tcBorders.remove(existing)
            el = OxmlElement(f"w:{edge}")
            if spec is False or spec == "none":
                el.set(qn("w:val"), "none")
            elif isinstance(spec, dict):
                b_style = str(spec.get("style", "single"))
                el.set(qn("w:val"), b_style)
                if b_style != "none":
                    el.set(qn("w:sz"), str(int(spec.get("size", 4))))
                    el.set(qn("w:space"), "0")
                    el.set(qn("w:color"), cls._normalize_hex_color(spec.get("color")) or "1F4E79")
            else:
                el.set(qn("w:val"), str(spec))
                el.set(qn("w:sz"), "4")
                el.set(qn("w:space"), "0")
                el.set(qn("w:color"), "1F4E79")
            tcBorders.append(el)

    _INLINE_MD_RE = re.compile(
        r"\*\*([^\s*](?:.*?[^\s*])?)\*\*|(?<!\*)\*([^\s*](?:[^*]*?[^\s*])?)\*(?!\*)"
    )

    @classmethod
    def _apply_run_style(cls, run, style_spec: Dict[str, Any]) -> None:
        if "bold" in style_spec and style_spec["bold"] is not None:
            run.font.bold = bool(style_spec["bold"])
        if "italic" in style_spec and style_spec["italic"] is not None:
            run.font.italic = bool(style_spec["italic"])
        if "underline" in style_spec and style_spec["underline"] is not None:
            run.font.underline = bool(style_spec["underline"])
        if "font_size" in style_spec and style_spec["font_size"] is not None:
            run.font.size = Pt(float(style_spec["font_size"]))
        fn = style_spec.get("font_name", style_spec.get("font_family"))
        if fn:
            run.font.name = str(fn)
        raw_color = style_spec.get("color", style_spec.get("font_color"))
        if isinstance(raw_color, str):
            norm_c = cls._normalize_hex_color(raw_color)
            if norm_c:
                run.font.color.rgb = RGBColor(
                    int(norm_c[0:2], 16), int(norm_c[2:4], 16), int(norm_c[4:6], 16)
                )

    @classmethod
    def _write_inline_runs(
        cls,
        paragraph,
        text: str = "",
        runs: Optional[List[Dict[str, Any]]] = None,
        parse_markdown: bool = True,
    ) -> bool:
        """Populate paragraph runs from structured runs list or inline **bold**/*italic* text. Returns True if mixed overrides were set."""
        if runs:
            for spec in runs:
                if isinstance(spec, dict):
                    r = paragraph.add_run(str(spec.get("text", "")))
                    cls._apply_run_style(r, spec)
                else:
                    paragraph.add_run(str(spec))
            return True

        txt = "" if text is None else str(text)
        if not parse_markdown or "*" not in txt:
            paragraph.add_run(txt)
            return False

        matches = list(cls._INLINE_MD_RE.finditer(txt))
        if not matches:
            paragraph.add_run(txt)
            return False

        pos = 0
        for m in matches:
            if m.start() > pos:
                paragraph.add_run(txt[pos : m.start()])
            if m.group(1) is not None:
                r = paragraph.add_run(m.group(1))
                r.font.bold = True
            else:
                r = paragraph.add_run(m.group(2))
                r.font.italic = True
            pos = m.end()
        if pos < len(txt):
            paragraph.add_run(txt[pos:])
        return True

    @staticmethod
    def _append_field(paragraph, instr: str, placeholder: str = "") -> None:
        """Append a native OOXML complex field (TOC, SEQ, PAGE, NUMPAGES) to a paragraph."""
        r_begin = paragraph.add_run()
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        r_begin._r.append(fld_begin)

        r_instr = paragraph.add_run()
        instr_el = OxmlElement("w:instrText")
        instr_el.set(qn("xml:space"), "preserve")
        instr_el.text = instr
        r_instr._r.append(instr_el)

        r_sep = paragraph.add_run()
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        r_sep._r.append(fld_sep)

        if placeholder:
            paragraph.add_run(placeholder)

        r_end = paragraph.add_run()
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        r_end._r.append(fld_end)

    @staticmethod
    def _enable_update_fields_on_open(doc) -> None:
        settings_el = doc.settings.element
        existing = settings_el.find(qn("w:updateFields"))
        if existing is None:
            uf = OxmlElement("w:updateFields")
            uf.set(qn("w:val"), "true")
            settings_el.append(uf)
        else:
            existing.set(qn("w:val"), "true")

    @staticmethod
    def _doc_has_fields(doc) -> bool:
        body_el = doc.element.body
        if body_el.findall(f".//{qn('w:fldChar')}") or body_el.findall(f".//{qn('w:fldSimple')}"):
            return True
        for sec in doc.sections:
            for slot in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
                try:
                    el = slot._element
                    if el.findall(f".//{qn('w:fldChar')}") or el.findall(f".//{qn('w:fldSimple')}"):
                        return True
                except Exception:
                    continue
        return False

    @staticmethod
    def _resolve_section(doc, section_index: int):
        n = len(doc.sections)
        idx = n + section_index if section_index < 0 else section_index
        if idx < 0 or idx >= n:
            raise IndexError(f"section_index {section_index} out of range (0..{n - 1})")
        return doc.sections[idx]

    def _append_caption_paragraph(
        self,
        doc,
        label: str,
        text: str,
        keep_with_next: bool = False,
        formatting: Optional[Dict[str, Any]] = None,
        bookmark_name: Optional[str] = None,
    ):
        para = doc.add_paragraph()
        try:
            para.style = "Caption"
        except Exception as exc:
            logger.debug(f"Built-in 'Caption' style unavailable; using explicit caption formatting: {exc}")
        safe_label = str(label or "Figure").replace('"', "").strip() or "Figure"
        r_lbl = para.add_run(f"{safe_label} ")
        r_lbl.font.bold = True
        self._append_field(para, f" SEQ {safe_label} \\* ARABIC ", placeholder="1")
        para.add_run(f": {text}")
        base_fmt: Dict[str, Any] = {
            "italic": True,
            "font_size": 9.5,
            "color": "#595959",
            "space_before": 3,
            "space_after": 6,
            "keep_with_next": bool(keep_with_next),
        }
        if formatting:
            base_fmt.update(formatting)
        self._apply_paragraph_formatting(para, base_fmt, preserve_run_overrides=True)
        label_end_child_idx = None
        for c_idx, child in enumerate(para._p):
            fc = child.find(qn("w:fldChar"))
            if fc is not None and fc.get(qn("w:fldCharType")) == "end":
                label_end_child_idx = c_idx + 1
                break
        lbl_slug = re.sub(r"[^A-Za-z0-9]+", "_", safe_label.lower()).strip("_") or "cap"
        bm = wrap_paragraph_with_bookmark(
            doc,
            para,
            bookmark_name=bookmark_name,
            prefix=f"_Ref_{lbl_slug}_",
            label_end_child_index=label_end_child_idx,
        )
        para._m365_bookmark_name = bm
        return para

    def _write_hf_text_with_fields(self, para, raw_text: str) -> bool:
        """Write header/footer text replacing {PAGE} and {NUMPAGES} tokens with native Word fields."""
        used = False
        token_re = re.compile(r"\{(PAGE|NUMPAGES)\}", re.IGNORECASE)
        pos = 0
        for m in token_re.finditer(raw_text):
            if m.start() > pos:
                para.add_run(raw_text[pos : m.start()])
            tok = m.group(1).upper()
            self._append_field(para, f" {tok} ", placeholder="1")
            used = True
            pos = m.end()
        if pos < len(raw_text):
            para.add_run(raw_text[pos:])
        return used

    async def _populate_header_footer(self, container, spec: Any, is_header: bool, section=None) -> bool:
        """Populate a Word header or footer with text, optional small logo, and Page X of Y fields."""
        if isinstance(spec, str):
            spec = {"text": spec}
        if not isinstance(spec, dict):
            raise ValueError("Header/footer specification must be a string or dict.")

        if spec.get("unlink_previous", True):
            container.is_linked_to_previous = False

        # Clear existing empty/default paragraph text only on the explicitly targeted slot
        for p in list(container.paragraphs)[1:]:
            p._element.getparent().remove(p._element)
        para = container.paragraphs[0]
        para.text = ""

        # Explicit center/right tab stops matching the section's printable width (works on Portrait & Landscape)
        if section is not None and (
            spec.get("center") is not None or spec.get("right") is not None or spec.get("page_numbers")
        ):
            pw = getattr(section, "page_width", None) or Inches(8.5)
            lm = getattr(section, "left_margin", None) or Inches(1.0)
            rm = getattr(section, "right_margin", None) or Inches(1.0)
            printable = int(pw) - int(lm) - int(rm)
            if printable > 0:
                para.paragraph_format.tab_stops.clear_all()
                para.paragraph_format.tab_stops.add_tab_stop(int(printable // 2), WD_TAB_ALIGNMENT.CENTER)
                para.paragraph_format.tab_stops.add_tab_stop(int(printable), WD_TAB_ALIGNMENT.RIGHT)

        fields_used = False
        logo_path = spec.get("logo_path")
        if logo_path:
            resolved_logo = resolve_file_path(
                str(logo_path),
                must_exist=True,
                extensions=[".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"],
            )
            lw = Inches(float(spec.get("logo_width", 1.1)))
            lh = Inches(float(spec["logo_height"])) if spec.get("logo_height") is not None else None
            r_img = para.add_run()
            await asyncio.to_thread(r_img.add_picture, str(resolved_logo), width=lw, height=lh)
            if any(spec.get(k) for k in ("left", "center", "right", "text")) or spec.get("page_numbers"):
                para.add_run("   ")

        left_txt = spec.get("left")
        center_txt = spec.get("center")
        right_txt = spec.get("right")
        page_nums = spec.get("page_numbers")
        if page_nums:
            pn_mode = str(page_nums).strip().lower() if isinstance(page_nums, str) else "page_x_of_y"
            pn_token = "Page {PAGE}" if pn_mode == "page_x" else "Page {PAGE} of {NUMPAGES}"
            if right_txt is None:
                right_txt = pn_token
            else:
                right_txt = f"{right_txt}  |  {pn_token}"

        if any(x is not None for x in (left_txt, center_txt, right_txt)):
            segments: List[str] = []
            if left_txt is not None:
                segments.append(str(left_txt))
            if center_txt is not None:
                segments.append(f"\t{center_txt}")
            if right_txt is not None:
                sep = "\t" if center_txt is not None else "\t\t"
                segments.append(f"{sep}{right_txt}")
            fields_used = self._write_hf_text_with_fields(para, "".join(segments)) or fields_used
        elif spec.get("text"):
            fields_used = self._write_hf_text_with_fields(para, str(spec["text"])) or fields_used

        fmt: Dict[str, Any] = {
            "font_size": spec.get("font_size", 8.5),
            "color": spec.get("color", "#595959"),
        }
        if spec.get("font_name"):
            fmt["font_name"] = spec["font_name"]
        if spec.get("alignment"):
            fmt["alignment"] = spec["alignment"]
        if spec.get("border", False):
            bdr_key = "border_bottom" if is_header else "border_top"
            fmt[bdr_key] = (
                spec["border"] if isinstance(spec["border"], dict) else {"style": "single", "color": "#BFBFBF", "size": 4}
            )
        self._apply_paragraph_formatting(para, fmt, preserve_run_overrides=True)
        return fields_used

    def _build_callout_box(
        self,
        doc,
        text: str,
        runs: Optional[List[Dict[str, Any]]],
        parse_markdown: bool,
        formatting: Optional[Dict[str, Any]],
        spec: Dict[str, Any],
    ) -> int:
        """Render a shaded single-cell executive callout box with thick left accent border and padding."""
        table = doc.add_table(rows=1, cols=1)
        table.autofit = False
        tblPr = table._tbl.tblPr
        tblW = tblPr.find(qn("w:tblW"))
        if tblW is None:
            tblW = OxmlElement("w:tblW")
            tblPr.append(tblW)
        tblW.set(qn("w:w"), "5000")
        tblW.set(qn("w:type"), "pct")

        self._set_row_cant_split(table.rows[0])
        cell = table.cell(0, 0)
        bg = spec.get("bg_color", spec.get("fill_color", "#F2F6FA"))
        accent = spec.get("accent_color", spec.get("border_color", "#1F4E79"))
        border_sz = int(spec.get("border_size", 24))
        pad = spec.get("padding") if isinstance(spec.get("padding"), dict) else {}

        self._set_cell_shading(cell, bg)
        self._set_cell_borders(
            cell,
            {
                "left": {"style": "single", "color": accent, "size": border_sz},
                "top": "none",
                "right": "none",
                "bottom": "none",
            },
        )
        self._set_cell_margins(
            cell,
            top=pad.get("top", 8.0),
            bottom=pad.get("bottom", 8.0),
            left=pad.get("left", 12.0),
            right=pad.get("right", 10.0),
        )

        first_para = cell.paragraphs[0]
        first_para.text = ""
        used_first = False
        title_txt = spec.get("title")
        if title_txt:
            self._write_inline_runs(first_para, text=str(title_txt), parse_markdown=parse_markdown)
            self._apply_paragraph_formatting(
                first_para,
                {"bold": True, "font_size": 10.5, "color": accent, "space_after": 3},
                preserve_run_overrides=True,
            )
            used_first = True

        if text or runs:
            body_para = cell.add_paragraph() if used_first else first_para
            has_mixed = self._write_inline_runs(
                body_para, text=text, runs=runs, parse_markdown=parse_markdown
            )
            body_fmt = {"font_size": 10.0, "space_after": 2}
            if formatting:
                body_fmt.update(formatting)
            self._apply_paragraph_formatting(body_para, body_fmt, preserve_run_overrides=has_mixed)
            used_first = True

        items = spec.get("items")
        if isinstance(items, list):
            for idx_item, item in enumerate(items):
                ip = cell.add_paragraph() if (used_first or idx_item > 0) else first_para
                if isinstance(item, list):
                    has_mixed = self._write_inline_runs(
                        ip, runs=[{"text": "• "}] + item, parse_markdown=False
                    )
                else:
                    has_mixed = self._write_inline_runs(
                        ip, text=f"• {item}", parse_markdown=parse_markdown
                    )
                item_fmt = {"font_size": 9.5, "space_after": 2}
                if formatting:
                    item_fmt.update(formatting)
                self._apply_paragraph_formatting(ip, item_fmt, preserve_run_overrides=has_mixed)
                used_first = True

        return len(doc.tables) - 1

    def _apply_cell_formatting(self, cell, formatting: Dict[str, Any]) -> None:
        """Apply fill, vertical alignment, and paragraph/run formatting to a Word table cell."""
        raw_bg = formatting.get("bg_color", formatting.get("fill_color", formatting.get("shading")))
        if raw_bg:
            self._set_cell_shading(cell, raw_bg)

        if "vertical_alignment" in formatting:
            valign_map = {
                "top": WD_ALIGN_VERTICAL.TOP,
                "center": WD_ALIGN_VERTICAL.CENTER,
                "bottom": WD_ALIGN_VERTICAL.BOTTOM,
            }
            v_key = str(formatting["vertical_alignment"]).lower()
            if v_key in valign_map:
                cell.vertical_alignment = valign_map[v_key]

        para_fmt = {k: v for k, v in formatting.items() if k not in ("bg_color", "fill_color", "shading", "vertical_alignment")}
        if para_fmt:
            for para in cell.paragraphs:
                self._apply_paragraph_formatting(para, para_fmt)

    def _apply_table_styling(
        self,
        table,
        column_widths: Optional[List[float]] = None,
        header_formatting: Optional[Dict[str, Any]] = None,
        body_formatting: Optional[Dict[str, Any]] = None,
        alternating_row_color: Optional[str] = None,
        borders: Optional[Dict[str, Any]] = None,
        cell_padding: Optional[Dict[str, float]] = None,
        repeat_header: bool = False,
        table_alignment: Optional[str] = None,
        column_alignments: Optional[List[str]] = None,
        subtotal_rows: Optional[List[int]] = None,
        total_rows: Optional[List[int]] = None,
        accounting_style: Optional[Dict[str, Any]] = None,
        cant_split_rows: bool = True,
    ) -> None:
        """Apply comprehensive styling, pagination locks, and accounting subtotal/total rows to a Table."""
        if table_alignment:
            t_align_map = {
                "left": WD_TABLE_ALIGNMENT.LEFT,
                "center": WD_TABLE_ALIGNMENT.CENTER,
                "right": WD_TABLE_ALIGNMENT.RIGHT,
            }
            t_key = str(table_alignment).lower()
            if t_key in t_align_map:
                table.alignment = t_align_map[t_key]

        if column_widths:
            table.autofit = False
            numeric_widths = [float(v) for v in column_widths if v is not None and float(v) > 0]
            max_w = max(numeric_widths) if numeric_widths else 0.0
            # Universal unit guard: Word max page width is 22". LLMs often pass points (e.g. [120, 100, 80])
            # or twips (e.g. [2400, 1800, 1400]) instead of inches; auto-convert so Word never overflows twips or fails PDF export.
            if max_w > 500.0:
                divisor = 1440.0  # twips -> inches
            elif max_w > 15.0:
                divisor = 72.0    # points -> inches
            else:
                divisor = 1.0     # already inches
            for c_idx, width_raw in enumerate(column_widths):
                if c_idx < len(table.columns) and width_raw is not None:
                    width_in = max(0.3, min(10.0, float(width_raw) / divisor))
                    w = Inches(width_in)
                    table.columns[c_idx].width = w
                    for row in table.rows:
                        row.cells[c_idx].width = w

        if borders is not None:
            self._set_table_borders(table, borders)

        if repeat_header and len(table.rows) > 0:
            self._set_row_repeat_header(table.rows[0])

        n_rows = len(table.rows)

        def _norm_indices(raw_list: Optional[List[int]]) -> set[int]:
            out_idx: set[int] = set()
            if not raw_list:
                return out_idx
            for i in raw_list:
                idx = n_rows + int(i) if int(i) < 0 else int(i)
                if 0 <= idx < n_rows:
                    out_idx.add(idx)
            return out_idx

        subtotal_set = _norm_indices(subtotal_rows)
        total_set = _norm_indices(total_rows)
        acct = accounting_style if isinstance(accounting_style, dict) else {}
        sub_bg = acct.get("subtotal_bg", "#F2F4F8")
        tot_bg = acct.get("total_bg", "#E8EEF5")
        acct_bdr_color = acct.get("border_color", "#1F4E79")
        sub_sz = int(acct.get("subtotal_border_size", 4))
        tot_top_sz = int(acct.get("total_top_size", 4))
        tot_bot_sz = int(acct.get("total_bottom_size", 6))

        for r_idx, row in enumerate(table.rows):
            if cant_split_rows:
                self._set_row_cant_split(row)
            is_total = r_idx in total_set
            is_subtotal = (not is_total) and (r_idx in subtotal_set)
            for c_idx, cell in enumerate(row.cells):
                if cell_padding is not None:
                    if isinstance(cell_padding, dict) and len(cell_padding) == 0:
                        tcPr = cell._tc.tcPr
                        if tcPr is not None:
                            for existing in tcPr.findall(qn("w:tcMar")):
                                tcPr.remove(existing)
                    elif isinstance(cell_padding, dict):
                        self._set_cell_margins(
                            cell,
                            top=cell_padding.get("top"),
                            bottom=cell_padding.get("bottom"),
                            left=cell_padding.get("left"),
                            right=cell_padding.get("right"),
                        )

                if r_idx == 0 and not is_total and not is_subtotal:
                    fmt = dict(header_formatting) if header_formatting else {}
                    if column_alignments and c_idx < len(column_alignments) and "alignment" not in fmt:
                        fmt["alignment"] = column_alignments[c_idx]
                    if fmt:
                        self._apply_cell_formatting(cell, fmt)
                else:
                    fmt = dict(body_formatting) if body_formatting else {}
                    if is_total:
                        fmt["bold"] = True
                        fmt["bg_color"] = tot_bg
                    elif is_subtotal:
                        fmt["bold"] = True
                        fmt["bg_color"] = sub_bg
                    elif alternating_row_color and (r_idx % 2 == 0) and "bg_color" not in fmt:
                        fmt["bg_color"] = alternating_row_color
                    if column_alignments and c_idx < len(column_alignments) and "alignment" not in fmt:
                        fmt["alignment"] = column_alignments[c_idx]
                    if fmt:
                        self._apply_cell_formatting(cell, fmt)

                    if is_total:
                        self._set_cell_borders(
                            cell,
                            {
                                "top": {"style": "single", "color": acct_bdr_color, "size": tot_top_sz},
                                "bottom": {"style": "double", "color": acct_bdr_color, "size": tot_bot_sz},
                            },
                        )
                    elif is_subtotal:
                        self._set_cell_borders(
                            cell,
                            {
                                "top": {"style": "single", "color": acct_bdr_color, "size": sub_sz},
                                "bottom": {"style": "single", "color": acct_bdr_color, "size": sub_sz},
                            },
                        )

    def _apply_paragraph_formatting(
        self,
        paragraph,
        formatting: Dict[str, Any],
        preserve_run_overrides: bool = False,
    ) -> None:
        """Apply alignment, spacing, indents, shading, borders, font, and hex RGB color."""
        if "alignment" in formatting:
            align_map = {
                "left": WD_ALIGN_PARAGRAPH.LEFT,
                "center": WD_ALIGN_PARAGRAPH.CENTER,
                "right": WD_ALIGN_PARAGRAPH.RIGHT,
                "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
            }
            align_key = str(formatting["alignment"]).lower()
            if align_key in align_map:
                paragraph.alignment = align_map[align_key]

        pf = paragraph.paragraph_format
        if "space_before" in formatting:
            pf.space_before = Pt(float(formatting["space_before"]))
        if "space_after" in formatting:
            pf.space_after = Pt(float(formatting["space_after"]))
        if "line_spacing" in formatting:
            ls = float(formatting["line_spacing"])
            pf.line_spacing = Pt(ls) if ls > 5.0 else ls
        if "keep_with_next" in formatting:
            pf.keep_with_next = bool(formatting["keep_with_next"])
        if "left_indent" in formatting:
            pf.left_indent = Inches(float(formatting["left_indent"]))
        if "right_indent" in formatting:
            pf.right_indent = Inches(float(formatting["right_indent"]))
        if "first_line_indent" in formatting:
            pf.first_line_indent = Inches(float(formatting["first_line_indent"]))

        raw_bg = formatting.get("bg_color", formatting.get("shading"))
        if raw_bg:
            norm_bg = self._normalize_hex_color(raw_bg)
            if norm_bg:
                pPr = paragraph._p.get_or_add_pPr()
                for existing in pPr.findall(qn("w:shd")):
                    pPr.remove(existing)
                shd = OxmlElement("w:shd")
                shd.set(qn("w:val"), "clear")
                shd.set(qn("w:color"), "auto")
                shd.set(qn("w:fill"), norm_bg)
                self._insert_child_ordered(pPr, shd, self._P_PR_ORDER)

        for bdr_key, xml_edge in (("border_top", "top"), ("border_bottom", "bottom")):
            if bdr_key in formatting and formatting[bdr_key]:
                bb = formatting[bdr_key]
                b_style = "single"
                b_color = "1F4E79"
                b_size = "6"
                if isinstance(bb, dict):
                    b_style = str(bb.get("style", "single"))
                    b_color = self._normalize_hex_color(bb.get("color")) or "1F4E79"
                    b_size = str(int(bb.get("size", 6)))
                pPr = paragraph._p.get_or_add_pPr()
                pBdr = pPr.find(qn("w:pBdr"))
                if pBdr is None:
                    pBdr = OxmlElement("w:pBdr")
                    self._insert_child_ordered(pPr, pBdr, self._P_PR_ORDER)
                for existing in pBdr.findall(qn(f"w:{xml_edge}")):
                    pBdr.remove(existing)
                edge_el = OxmlElement(f"w:{xml_edge}")
                edge_el.set(qn("w:val"), b_style)
                edge_el.set(qn("w:sz"), b_size)
                edge_el.set(qn("w:space"), "4")
                edge_el.set(qn("w:color"), b_color)
                pBdr.append(edge_el)

        rgb_color = None
        raw_color = formatting.get("color", formatting.get("font_color"))
        if isinstance(raw_color, str):
            norm_c = self._normalize_hex_color(raw_color)
            if norm_c:
                rgb_color = RGBColor(
                    int(norm_c[0:2], 16),
                    int(norm_c[2:4], 16),
                    int(norm_c[4:6], 16),
                )

        font_name = formatting.get("font_name", formatting.get("font_family"))
        for run in paragraph.runs:
            if "font_size" in formatting and (not preserve_run_overrides or run.font.size is None):
                run.font.size = Pt(float(formatting["font_size"]))
            if font_name and (not preserve_run_overrides or run.font.name is None):
                run.font.name = str(font_name)
            if "bold" in formatting and (not preserve_run_overrides or run.font.bold is None):
                run.font.bold = bool(formatting["bold"])
            if "italic" in formatting and (not preserve_run_overrides or run.font.italic is None):
                run.font.italic = bool(formatting["italic"])
            if "underline" in formatting and (not preserve_run_overrides or run.font.underline is None):
                run.font.underline = bool(formatting["underline"])
            if rgb_color is not None and (not preserve_run_overrides or run.font.color.rgb is None):
                run.font.color.rgb = rgb_color

    async def create_chart(self, **kwargs: Any) -> Dict[str, Any]:
        """Insert a native editable Word chart (classic OOXML, chartEx, native KPI/heatmap, or fallback)."""
        return await self.charts.create_chart(**kwargs)

    async def update_chart(self, **kwargs: Any) -> Dict[str, Any]:
        """Update an existing Word chart in place (type swap, row/col switch, axes, elements, style, filters, layout)."""
        return await self.charts.update_chart(**kwargs)

    async def chart_data(self, **kwargs: Any) -> Dict[str, Any]:
        """Inspect, edit, link, relink, break, or refresh Excel data for a Word chart."""
        return await self.charts.chart_data(**kwargs)

    async def list_charts(self, document_id: Optional[str] = None) -> Dict[str, Any]:
        """List all charts in an active Word document with type, tier, theme, and Excel link status."""
        return await self.charts.list_charts(document_id=document_id)

    async def export_chart_image(
        self,
        document_id: Optional[str] = None,
        chart_id: str = "",
        output_path: str = "",
        file_format: str = "png",
    ) -> Dict[str, Any]:
        """Export a single Word chart to PNG or PDF for visual inspection."""
        return await self.charts.export_chart_image(
            document_id=document_id,
            chart_id=chart_id,
            output_path=output_path,
            file_format=file_format,
        )

    async def delete_chart(self, document_id: Optional[str] = None, chart_id: str = "") -> Dict[str, Any]:
        """Delete a chart and its associated OOXML parts from a Word document."""
        return await self.charts.delete_chart(document_id=document_id, chart_id=chart_id)

    async def list_documents(self) -> List[Dict[str, Any]]:
        return [
            sanitize_for_json(data["metadata"])
            for data in self._visible_entries(self.active_documents).values()
        ]
