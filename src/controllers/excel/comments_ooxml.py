"""Lossless Excel 365 Threaded Comments + Legacy Notes OOXML preservation, reader, and CRUD helpers."""

from __future__ import annotations

import os
import posixpath
import re
import threading
import uuid
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from openpyxl.comments import Comment

from utils.logger import setup_logger
from utils.validators import validate_cell_ref

logger = setup_logger(__name__)

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_TC_NS = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"

_REL_TYPE_PERSON = "http://schemas.microsoft.com/office/2017/10/relationships/person"
_REL_TYPE_THREADED = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"
_REL_TYPE_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"

_CT_PERSON = "application/vnd.ms-excel.person+xml"
_CT_THREADED = "application/vnd.ms-excel.threadedcomments+xml"

_VML_NS_MAP = {
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
    "x": "urn:schemas-microsoft-com:office:excel",
}
for _vml_prefix, _vml_uri in _VML_NS_MAP.items():
    ET.register_namespace(_vml_prefix, _vml_uri)
_VML_AUTO_PREFIX_RE = re.compile(rb"<\s*ns\d+:|xmlns:ns\d+\s*=")
_ET_NS_LOCK = threading.Lock()


def _serialize_xml_default_ns(root: ET.Element, default_ns: str) -> bytes:
    """Thread-safe ElementTree XML serialization with a clean default xmlns (no ns0: prefixes)."""
    with _ET_NS_LOCK:
        ET.register_namespace("", default_ns)
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)

_TC_FALLBACK_RE = re.compile(
    r"^\s*\[Threaded comment\].*?Comment:\s*\n\s*(.*?)(?:\n\s*Reply:|\Z)",
    re.DOTALL,
)


def _new_guid() -> str:
    return "{" + str(uuid.uuid4()).upper() + "}"


def _iso_utc_now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.%f")[:-4]


def _resolve_zip_target(source_part: str, target: str) -> str:
    """Resolve a relative OOXML relationship Target against a source part path inside a ZIP."""
    t = (target or "").strip()
    if not t:
        return ""
    if t.startswith("/"):
        return t.lstrip("/")
    base_dir = posixpath.dirname(source_part)
    return posixpath.normpath(posixpath.join(base_dir, t)).lstrip("/")


def _is_tc_author(author: Any) -> bool:
    return isinstance(author, str) and author.strip().lower().startswith("tc={")


def _strip_tc_boilerplate(raw_text: str) -> str:
    if not raw_text:
        return ""
    m = _TC_FALLBACK_RE.match(raw_text)
    if m:
        return m.group(1).strip()
    return raw_text.strip()


def _make_tc_fallback_text(text: str) -> str:
    return (
        "[Threaded comment]\n\n"
        "Your version of Excel allows you to read this threaded comment; however, "
        "any edits to it will get removed if the file is opened in a newer version of Excel. "
        "Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\n"
        f"Comment:\n    {text}"
    )


def _map_sheet_titles_to_zip_parts(zin: zipfile.ZipFile) -> Dict[str, str]:
    """Map worksheet title -> 'xl/worksheets/sheetN.xml' inside an open OOXML ZipFile."""
    if "xl/workbook.xml" not in zin.namelist() or "xl/_rels/workbook.xml.rels" not in zin.namelist():
        return {}
    wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
    rid_to_target: Dict[str, str] = {}
    for rel in rels_root:
        rid = rel.get("Id")
        tgt = rel.get("Target")
        if rid and tgt:
            rid_to_target[rid] = _resolve_zip_target("xl/workbook.xml", tgt)

    out: Dict[str, str] = {}
    for sh_el in wb_root.findall(f".//{{{_MAIN_NS}}}sheet"):
        name = sh_el.get("name")
        rid = sh_el.get(f"{{{_OFFICE_REL_NS}}}id")
        if name and rid and rid in rid_to_target:
            out[name] = rid_to_target[rid]
    return out


def _group_threaded_records(
    records: List[Dict[str, Any]],
    persons: Dict[str, Dict[str, str]],
) -> Dict[str, Dict[str, Any]]:
    """Group raw threadedComment records for one worksheet into a clean sparse A1 comment map."""
    roots_by_ref: Dict[str, Dict[str, Any]] = {}
    replies_by_parent: Dict[str, List[Dict[str, Any]]] = {}

    for rec in records:
        ref = str(rec.get("ref") or "").upper()
        if not ref:
            continue
        parent_id = rec.get("parentId")
        pid = str(rec.get("personId") or "")
        author = (persons.get(pid) or {}).get("displayName") or pid or ""
        item: Dict[str, Any] = {
            "text": str(rec.get("text") or ""),
            "author": author,
        }
        if rec.get("dT"):
            item["timestamp"] = str(rec["dT"])
        if parent_id:
            replies_by_parent.setdefault(str(parent_id), []).append(item)
        else:
            entry: Dict[str, Any] = {
                "type": "threaded",
                "text": item["text"],
                "author": author,
                "_id": str(rec.get("id") or ""),
            }
            if item.get("timestamp"):
                entry["timestamp"] = item["timestamp"]
            if str(rec.get("done") or "").strip().lower() in ("1", "true"):
                entry["resolved"] = True
            roots_by_ref[ref] = entry

    out: Dict[str, Dict[str, Any]] = {}
    for ref, entry in roots_by_ref.items():
        root_id = entry.pop("_id", "")
        rep = replies_by_parent.get(root_id)
        if rep:
            entry["replies"] = rep
        out[ref] = entry
    return out


def extract_workbook_comments_from_zip(
    xlsx_path: Any,
) -> Tuple[Dict[str, Dict[str, str]], Dict[str, List[Dict[str, Any]]], Dict[str, Dict[str, Dict[str, Any]]]]:
    """Extract Excel 365 persons, threaded comments, and clean combined comments by sheet title.

    Returns:
        (persons, threaded_by_sheet, clean_comments_by_sheet)
    """
    target = Path(xlsx_path)
    if not target.exists():
        return {}, {}, {}
    try:
        with zipfile.ZipFile(target, "r") as zin:
            names_set = set(zin.namelist())
            sheet_parts = _map_sheet_titles_to_zip_parts(zin)
            if not sheet_parts:
                return {}, {}, {}

            # 1. Parse xl/persons/person.xml (if present)
            persons: Dict[str, Dict[str, str]] = {}
            if "xl/persons/person.xml" in names_set:
                try:
                    p_root = ET.fromstring(zin.read("xl/persons/person.xml"))
                    for p_el in p_root.findall(f"{{{_TC_NS}}}person"):
                        pid = p_el.get("id")
                        if pid:
                            persons[pid] = dict(p_el.attrib)
                except ET.ParseError as exc:
                    logger.debug(f"Could not parse xl/persons/person.xml: {exc}")

            threaded_by_sheet: Dict[str, List[Dict[str, Any]]] = {}
            clean_by_sheet: Dict[str, Dict[str, Dict[str, Any]]] = {}

            for title, sh_part in sheet_parts.items():
                sh_dir = posixpath.dirname(sh_part)
                sh_base = posixpath.basename(sh_part)
                rels_part = posixpath.join(sh_dir, "_rels", f"{sh_base}.rels")
                if rels_part not in names_set:
                    continue
                try:
                    srels = ET.fromstring(zin.read(rels_part))
                except ET.ParseError:
                    continue

                tc_parts: List[str] = []
                legacy_parts: List[str] = []
                for rel in srels:
                    rtype = rel.get("Type") or ""
                    rtgt = rel.get("Target") or ""
                    resolved = _resolve_zip_target(sh_part, rtgt)
                    if not resolved or resolved not in names_set:
                        continue
                    if rtype == _REL_TYPE_THREADED or "threadedcomment" in rtype.lower():
                        tc_parts.append(resolved)
                    elif rtype == _REL_TYPE_COMMENTS:
                        legacy_parts.append(resolved)

                # Parse threaded comments first
                sheet_tc_recs: List[Dict[str, Any]] = []
                for tp in tc_parts:
                    try:
                        tc_root = ET.fromstring(zin.read(tp))
                        for tc_el in tc_root.findall(f"{{{_TC_NS}}}threadedComment"):
                            ref = (tc_el.get("ref") or "").strip().upper()
                            if not ref:
                                continue
                            txt_el = tc_el.find(f"{{{_TC_NS}}}text")
                            rec: Dict[str, Any] = {
                                "ref": ref,
                                "id": tc_el.get("id") or _new_guid(),
                                "personId": tc_el.get("personId") or "",
                                "dT": tc_el.get("dT") or "",
                                "text": (txt_el.text or "") if txt_el is not None else "",
                            }
                            if tc_el.get("parentId"):
                                rec["parentId"] = tc_el.get("parentId")
                            if tc_el.get("done") is not None:
                                rec["done"] = tc_el.get("done")
                            sheet_tc_recs.append(rec)
                    except ET.ParseError as exc:
                        logger.debug(f"Could not parse '{tp}': {exc}")

                sheet_clean: Dict[str, Dict[str, Any]] = {}
                if sheet_tc_recs:
                    threaded_by_sheet[title] = sheet_tc_recs
                    sheet_clean.update(_group_threaded_records(sheet_tc_recs, persons))

                # Parse legacy notes (skipping paired tc={GUID} fallback duplicates)
                for lp in legacy_parts:
                    try:
                        cm_root = ET.fromstring(zin.read(lp))
                        authors: List[str] = [
                            (a.text or "") for a in cm_root.findall(f".//{{{_MAIN_NS}}}authors/{{{_MAIN_NS}}}author")
                        ]
                        for cm_el in cm_root.findall(f".//{{{_MAIN_NS}}}commentList/{{{_MAIN_NS}}}comment"):
                            ref = (cm_el.get("ref") or "").strip().upper()
                            if not ref or ref in sheet_clean:
                                continue
                            a_idx_raw = cm_el.get("authorId")
                            author = ""
                            if a_idx_raw is not None and a_idx_raw.isdigit():
                                a_idx = int(a_idx_raw)
                                if 0 <= a_idx < len(authors):
                                    author = authors[a_idx]
                            txt_parts = [
                                t.text for t in cm_el.findall(f".//{{{_MAIN_NS}}}t") if t.text
                            ]
                            raw_txt = "".join(txt_parts)
                            if _is_tc_author(author):
                                raw_txt = _strip_tc_boilerplate(raw_txt)
                                author = ""
                            sheet_clean[ref] = {
                                "type": "note",
                                "text": raw_txt,
                                "author": author,
                            }
                    except ET.ParseError as exc:
                        logger.debug(f"Could not parse '{lp}': {exc}")

                if sheet_clean:
                    clean_by_sheet[title] = sheet_clean

            return persons, threaded_by_sheet, clean_by_sheet
    except zipfile.BadZipFile:
        return {}, {}, {}


def collect_sheet_comments(
    ws: Any,
    threaded_records: Optional[List[Dict[str, Any]]] = None,
    persons: Optional[Dict[str, Dict[str, str]]] = None,
) -> Dict[str, Dict[str, Any]]:
    """Collect clean sparse A1 comments/notes from an in-memory openpyxl worksheet + threaded records."""
    out: Dict[str, Dict[str, Any]] = {}
    if threaded_records:
        out.update(_group_threaded_records(threaded_records, persons or {}))

    cells_dict = getattr(ws, "_cells", None)
    if isinstance(cells_dict, dict):
        for cell in cells_dict.values():
            cm = getattr(cell, "comment", None)
            if cm is None:
                continue
            ref = str(cell.coordinate).upper()
            if ref in out:
                continue
            author = str(getattr(cm, "author", "") or "")
            text = str(getattr(cm, "text", "") or "")
            if _is_tc_author(author):
                text = _strip_tc_boilerplate(text)
                author = ""
            out[ref] = {
                "type": "note",
                "text": text,
                "author": author,
            }
    return out


def sync_openpyxl_fallback_comments(
    wb: Any,
    threaded_by_sheet: Optional[Dict[str, List[Dict[str, Any]]]],
    persons: Optional[Dict[str, Dict[str, str]]],
) -> None:
    """Keep openpyxl legacy fallback comments synchronized with preserved/edited threaded comments."""
    tc_map = threaded_by_sheet or {}
    for ws in wb.worksheets:
        recs = tc_map.get(ws.title) or []
        roots_by_ref: Dict[str, Dict[str, Any]] = {}
        for rec in recs:
            if not rec.get("parentId") and rec.get("ref"):
                roots_by_ref[str(rec["ref"]).upper()] = rec

        # Remove any orphaned tc={...} openpyxl comments whose threaded record was deleted
        cells_dict = getattr(ws, "_cells", None)
        if isinstance(cells_dict, dict):
            for cell in list(cells_dict.values()):
                cm = getattr(cell, "comment", None)
                if cm is not None and _is_tc_author(getattr(cm, "author", "")):
                    if str(cell.coordinate).upper() not in roots_by_ref:
                        cell.comment = None

        # Ensure every root threaded comment has its paired tc={GUID} fallback comment
        for ref, root_rec in roots_by_ref.items():
            root_id = str(root_rec.get("id") or "")
            if not root_id:
                continue
            expected_author = f"tc={root_id}"
            cell = ws[ref]
            existing_cm = getattr(cell, "comment", None)
            if existing_cm is not None and str(getattr(existing_cm, "author", "")) == expected_author:
                continue
            cell.comment = Comment(_make_tc_fallback_text(str(root_rec.get("text") or "")), expected_author)


def _build_person_xml(persons: Dict[str, Dict[str, str]]) -> bytes:
    root = ET.Element(f"{{{_TC_NS}}}personList")
    for pid, attrs in persons.items():
        clean_attrs = {k: str(v) for k, v in attrs.items() if v is not None}
        clean_attrs.setdefault("id", pid)
        clean_attrs.setdefault("displayName", "Analyst")
        clean_attrs.setdefault("userId", clean_attrs["displayName"])
        clean_attrs.setdefault("providerId", "None")
        ET.SubElement(root, f"{{{_TC_NS}}}person", clean_attrs)
    return _serialize_xml_default_ns(root, _TC_NS)


def _build_threaded_comment_xml(records: List[Dict[str, Any]]) -> bytes:
    root = ET.Element(f"{{{_TC_NS}}}ThreadedComments")
    for rec in records:
        attrs: Dict[str, str] = {
            "ref": str(rec["ref"]).upper(),
            "dT": str(rec.get("dT") or _iso_utc_now()),
            "personId": str(rec.get("personId") or ""),
            "id": str(rec.get("id") or _new_guid()),
        }
        if rec.get("parentId"):
            attrs["parentId"] = str(rec["parentId"])
        if rec.get("done") is not None:
            attrs["done"] = str(rec["done"])
        tc_el = ET.SubElement(root, f"{{{_TC_NS}}}threadedComment", attrs)
        txt_el = ET.SubElement(tc_el, f"{{{_TC_NS}}}text")
        txt_el.text = str(rec.get("text") or "")
    return _serialize_xml_default_ns(root, _TC_NS)


def _next_rid(rels_root: ET.Element) -> str:
    max_num = 0
    for rel in rels_root:
        rid = rel.get("Id") or ""
        m = re.match(r"^rId(\d+)$", rid)
        if m:
            max_num = max(max_num, int(m.group(1)))
    return f"rId{max_num + 1}"


def finalize_saved_comments_and_vml(
    xlsx_path: Any,
    wb: Any,
    persons: Optional[Dict[str, Dict[str, str]]] = None,
    threaded_by_sheet: Optional[Dict[str, List[Dict[str, Any]]]] = None,
) -> Dict[str, int]:
    """Normalize openpyxl VML namespaces and losslessly re-inject Excel 365 threaded comments in one atomic ZIP pass."""
    target = Path(xlsx_path)
    if not target.exists():
        return {"vml_normalized": 0, "threaded_sheets_restored": 0}

    surviving_tc: Dict[str, List[Dict[str, Any]]] = {}
    if threaded_by_sheet:
        for title in wb.sheetnames:
            recs = threaded_by_sheet.get(title)
            if recs:
                surviving_tc[title] = recs

    try:
        with zipfile.ZipFile(target, "r") as zin:
            namelist = zin.namelist()
            names_set = set(namelist)
            replacements: Dict[str, bytes] = {}
            additions: Dict[str, bytes] = {}

            # 1. Normalize openpyxl ns0/ns1/ns2 prefixes in xl/drawings/*.vml -> v:/o:/x:
            vml_fixed = 0
            for name in namelist:
                if not name.lower().endswith(".vml"):
                    continue
                raw = zin.read(name)
                if not _VML_AUTO_PREFIX_RE.search(raw):
                    continue
                try:
                    v_root = ET.fromstring(raw)
                except ET.ParseError as exc:
                    logger.debug(f"Skipping non-XML VML part '{name}': {exc}")
                    continue
                normalized = ET.tostring(v_root, encoding="utf-8")
                if normalized != raw:
                    replacements[name] = normalized
                    vml_fixed += 1

            # 2. Re-inject xl/persons/person.xml + xl/threadedComments/threadedComment*.xml
            tc_restored = 0
            if surviving_tc:
                sheet_parts = _map_sheet_titles_to_zip_parts(zin)
                persons_out: Dict[str, Dict[str, str]] = dict(persons or {})
                # Ensure every referenced personId exists in persons_out
                for recs in surviving_tc.values():
                    for rec in recs:
                        pid = str(rec.get("personId") or "")
                        if pid and pid not in persons_out:
                            persons_out[pid] = {
                                "displayName": "Analyst",
                                "id": pid,
                                "userId": "Analyst",
                                "providerId": "None",
                            }

                additions["xl/persons/person.xml"] = _build_person_xml(persons_out)

                # Wire person.xml into xl/_rels/workbook.xml.rels
                wb_rels_path = "xl/_rels/workbook.xml.rels"
                wb_rels_root = ET.fromstring(zin.read(wb_rels_path))
                has_person_rel = any(
                    rel.get("Type") == _REL_TYPE_PERSON for rel in wb_rels_root
                )
                if not has_person_rel:
                    ET.SubElement(
                        wb_rels_root,
                        f"{{{_PKG_REL_NS}}}Relationship",
                        {
                            "Id": _next_rid(wb_rels_root),
                            "Type": _REL_TYPE_PERSON,
                            "Target": "persons/person.xml",
                        },
                    )
                replacements[wb_rels_path] = _serialize_xml_default_ns(wb_rels_root, _PKG_REL_NS)

                # Update [Content_Types].xml
                ct_root = ET.fromstring(zin.read("[Content_Types].xml"))
                existing_overrides = {
                    el.get("PartName") for el in ct_root.findall(f"{{{_CT_NS}}}Override")
                }
                if "/xl/persons/person.xml" not in existing_overrides:
                    ET.SubElement(
                        ct_root,
                        f"{{{_CT_NS}}}Override",
                        {"PartName": "/xl/persons/person.xml", "ContentType": _CT_PERSON},
                    )
                    existing_overrides.add("/xl/persons/person.xml")

                tc_idx = 0
                for title, recs in surviving_tc.items():
                    sh_part = sheet_parts.get(title)
                    if not sh_part:
                        continue
                    tc_idx += 1
                    tc_zip_path = f"xl/threadedComments/threadedComment{tc_idx}.xml"
                    additions[tc_zip_path] = _build_threaded_comment_xml(recs)

                    ct_part_name = f"/{tc_zip_path}"
                    if ct_part_name not in existing_overrides:
                        ET.SubElement(
                            ct_root,
                            f"{{{_CT_NS}}}Override",
                            {"PartName": ct_part_name, "ContentType": _CT_THREADED},
                        )
                        existing_overrides.add(ct_part_name)

                    sh_dir = posixpath.dirname(sh_part)
                    sh_base = posixpath.basename(sh_part)
                    sh_rels_path = posixpath.join(sh_dir, "_rels", f"{sh_base}.rels")
                    if sh_rels_path in names_set:
                        sh_rels_root = ET.fromstring(zin.read(sh_rels_path))
                    else:
                        sh_rels_root = ET.Element(f"{{{_PKG_REL_NS}}}Relationships")
                    # Remove any stale threadedComment relationship before adding fresh link
                    for old_rel in list(sh_rels_root):
                        if old_rel.get("Type") == _REL_TYPE_THREADED:
                            sh_rels_root.remove(old_rel)
                    ET.SubElement(
                        sh_rels_root,
                        f"{{{_PKG_REL_NS}}}Relationship",
                        {
                            "Id": _next_rid(sh_rels_root),
                            "Type": _REL_TYPE_THREADED,
                            "Target": f"../threadedComments/threadedComment{tc_idx}.xml",
                        },
                    )
                    rels_bytes = _serialize_xml_default_ns(sh_rels_root, _PKG_REL_NS)
                    if sh_rels_path in names_set:
                        replacements[sh_rels_path] = rels_bytes
                    else:
                        additions[sh_rels_path] = rels_bytes
                    tc_restored += 1

                replacements["[Content_Types].xml"] = _serialize_xml_default_ns(ct_root, _CT_NS)

            if not replacements and not additions:
                return {"vml_normalized": 0, "threaded_sheets_restored": 0}

            tmp_zip = target.parent / f".{target.stem}.ooxmlfix.{uuid.uuid4().hex[:8]}{target.suffix}"
            try:
                with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                    written_names = set()
                    for info in zin.infolist():
                        data = replacements.get(info.filename)
                        if data is None:
                            data = additions.get(info.filename)
                        if data is None:
                            data = zin.read(info.filename)
                        out_info = zipfile.ZipInfo(
                            filename=info.filename, date_time=info.date_time
                        )
                        out_info.compress_type = info.compress_type
                        out_info.external_attr = info.external_attr
                        zout.writestr(out_info, data)
                        written_names.add(info.filename)
                    for new_name, new_data in additions.items():
                        if new_name not in written_names:
                            zout.writestr(new_name, new_data)
                os.replace(str(tmp_zip), str(target))
            except Exception:
                try:
                    if tmp_zip.exists():
                        tmp_zip.unlink()
                except OSError:
                    pass
                raise

            return {"vml_normalized": vml_fixed, "threaded_sheets_restored": tc_restored}
    except zipfile.BadZipFile:
        return {"vml_normalized": 0, "threaded_sheets_restored": 0}


def _ensure_person(persons: Dict[str, Dict[str, str]], author: str) -> str:
    clean_author = (author or "Analyst").strip() or "Analyst"
    for pid, attrs in persons.items():
        if str(attrs.get("displayName") or "").strip().lower() == clean_author.lower():
            return pid
    pid = _new_guid()
    persons[pid] = {
        "displayName": clean_author,
        "id": pid,
        "userId": clean_author,
        "providerId": "None",
    }
    return pid


def apply_comment_operations(
    ws: Any,
    raw_specs: Any,
    threaded_by_sheet: Dict[str, List[Dict[str, Any]]],
    persons: Dict[str, Dict[str, str]],
) -> Tuple[int, int, List[str]]:
    """Apply add/update/reply/resolve/delete comment and note operations on a worksheet.

    Accepts either:
      - dict mapping cell ref -> text string (or None to delete): {'E12': 'Source: FDD Item 7', 'B5': None}
      - list of dicts: [{'cell': 'E12', 'text': '...', 'author': 'Analyst', 'type': 'note'|'threaded',
                         'reply': False, 'resolved': None, 'delete': False}]

    Defaults newly created annotations to classic Excel Notes ('note'), while preserving and
    updating existing Excel 365 Threaded Comments in their native threaded format.
    Returns (updated_count, deleted_count, warnings).
    """
    specs: List[Dict[str, Any]] = []
    warnings: List[str] = []
    if isinstance(raw_specs, dict):
        if any(k in raw_specs for k in ("cell", "cell_ref", "ref")):
            specs = [raw_specs]
        else:
            for cell_k, val in raw_specs.items():
                if val is None:
                    specs.append({"cell": str(cell_k), "delete": True})
                elif isinstance(val, dict):
                    item = dict(val)
                    item.setdefault("cell", str(cell_k))
                    specs.append(item)
                else:
                    specs.append({"cell": str(cell_k), "text": str(val)})
    elif isinstance(raw_specs, list):
        for item in raw_specs:
            if not isinstance(item, dict):
                raise ValueError("Each comment entry must be a dict with 'cell' and 'text' (or 'delete': true)")
            specs.append(item)
    else:
        raise ValueError("comments must be a dict ({'E12': 'Note text'}) or a list of comment dicts")

    known_keys = {
        "cell", "cell_ref", "ref", "range",
        "text", "comment", "note", "value",
        "author", "type", "comment_type",
        "action", "reply", "resolved", "delete", "remove", "clear",
    }
    updated = 0
    deleted = 0
    sheet_recs = threaded_by_sheet.setdefault(ws.title, [])

    for sp in specs:
        unknown = sorted(set(sp.keys()) - known_keys)
        if unknown:
            warnings.append(
                f"Sheet '{ws.title}' comments ignored unrecognized keys {unknown}; "
                "supported keys: cell, text, action, author, type ('note'|'threaded'), reply, resolved, delete."
            )
        raw_cell = sp.get("cell") or sp.get("cell_ref") or sp.get("ref") or sp.get("range")
        if not raw_cell:
            raise ValueError("Each comment operation requires 'cell' (e.g. 'E12')")
        cell_ref = validate_cell_ref(str(raw_cell))

        action_norm = str(sp.get("action") or "").strip().lower()
        if action_norm and action_norm not in (
            "add", "set", "update", "upsert", "edit",
            "delete", "remove", "clear",
            "reply", "resolve", "reopen", "unresolve",
        ):
            warnings.append(
                f"Sheet '{ws.title}' comments ignored unrecognized action '{sp.get('action')}'; "
                "supported actions: add, update, reply, resolve, reopen, delete."
            )

        do_delete = bool(
            sp.get("delete")
            or sp.get("remove")
            or sp.get("clear")
            or action_norm in ("delete", "remove", "clear")
        )
        raw_text = sp.get("text", sp.get("comment", sp.get("note", sp.get("value"))))
        resolved_opt = sp.get("resolved")
        if resolved_opt is None:
            if action_norm == "resolve":
                resolved_opt = True
            elif action_norm in ("reopen", "unresolve"):
                resolved_opt = False
        if not do_delete and raw_text is None and resolved_opt is None:
            if action_norm in ("add", "set", "update", "upsert", "edit", "reply"):
                raise ValueError(
                    f"Comment action '{sp.get('action')}' on '{ws.title}!{cell_ref}' requires non-empty 'text'."
                )
            do_delete = True

        existing_tc_for_cell = [r for r in sheet_recs if str(r.get("ref") or "").upper() == cell_ref]
        existing_root = next((r for r in existing_tc_for_cell if not r.get("parentId")), None)

        if do_delete:
            had_any = (getattr(ws[cell_ref], "comment", None) is not None) or bool(existing_tc_for_cell)
            ws[cell_ref].comment = None
            if existing_tc_for_cell:
                sheet_recs[:] = [r for r in sheet_recs if str(r.get("ref") or "").upper() != cell_ref]
            if had_any:
                deleted += 1
            continue

        explicit_author = str(sp.get("author") or "").strip()
        author = explicit_author or "Analyst"
        req_type = str(sp.get("type") or sp.get("comment_type") or "").strip().lower()
        is_reply = bool(sp.get("reply", False) or action_norm == "reply")
        text_str = "" if raw_text is None else str(raw_text)

        if req_type and req_type not in ("note", "threaded"):
            raise ValueError(f"Comment type must be 'note' or 'threaded', got '{req_type}'")

        use_threaded = (
            req_type == "threaded"
            or is_reply
            or (resolved_opt is not None)
            or (existing_root is not None and req_type != "note")
        )

        if use_threaded:
            if existing_root is None:
                if raw_text is None and resolved_opt is not None:
                    warnings.append(
                        f"Sheet '{ws.title}' cell '{cell_ref}' has no threaded comment to "
                        f"{'resolve' if resolved_opt else 'reopen'}; skipped."
                    )
                    continue
                pid = _ensure_person(persons, author)
                root_id = _new_guid()
                rec: Dict[str, Any] = {
                    "ref": cell_ref,
                    "id": root_id,
                    "personId": pid,
                    "dT": _iso_utc_now(),
                    "text": text_str,
                }
                if resolved_opt is not None:
                    rec["done"] = "1" if resolved_opt else "0"
                sheet_recs.append(rec)
                ws[cell_ref].comment = Comment(_make_tc_fallback_text(text_str), f"tc={root_id}")
            elif is_reply:
                if not text_str:
                    raise ValueError(f"Replying to threaded comment on '{cell_ref}' requires non-empty 'text'")
                pid = _ensure_person(persons, author)
                reply_rec: Dict[str, Any] = {
                    "ref": cell_ref,
                    "id": _new_guid(),
                    "parentId": str(existing_root["id"]),
                    "personId": pid,
                    "dT": _iso_utc_now(),
                    "text": text_str,
                }
                sheet_recs.append(reply_rec)
                if resolved_opt is not None:
                    existing_root["done"] = "1" if resolved_opt else "0"
            else:
                if explicit_author:
                    existing_root["personId"] = _ensure_person(persons, explicit_author)
                if raw_text is not None:
                    existing_root["text"] = text_str
                    existing_root["dT"] = _iso_utc_now()
                    ws[cell_ref].comment = Comment(
                        _make_tc_fallback_text(text_str), f"tc={existing_root['id']}"
                    )
                if resolved_opt is not None:
                    existing_root["done"] = "1" if resolved_opt else "0"
            updated += 1
        else:
            # Classic Excel Note (default for brand-new annotations, or explicit conversion to 'note')
            if existing_tc_for_cell:
                sheet_recs[:] = [r for r in sheet_recs if str(r.get("ref") or "").upper() != cell_ref]
            ws[cell_ref].comment = Comment(text_str, author)
            updated += 1

    if not sheet_recs:
        threaded_by_sheet.pop(ws.title, None)

    return updated, deleted, warnings
