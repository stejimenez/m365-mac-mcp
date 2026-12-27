"""Lossless OOXML package preservation for Word (.docx) and PowerPoint (.pptx).

python-docx and python-pptx preserve live lxml XML trees inside loaded parts,
but can drop [Content_Types].xml <Override> entries for Office 365 extension
parts (modern comments, people, SmartArt, customXml, macros) or drop unreferenced
OPC parts on save. Snapshot on open and reconcile missing parts, content types,
and relationships after save without overwriting newly authored content.
"""

from __future__ import annotations

import os
import posixpath
import uuid
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from lxml import etree

from utils.logger import setup_logger

logger = setup_logger(__name__)

_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

_MAIN_PART_NAMES = frozenset({
    "/word/document.xml",
    "/ppt/presentation.xml",
})
_REGENERATED_ROOT_PARTS = frozenset({
    "[Content_Types].xml",
    "_rels/.rels",
    "word/document.xml",
    "word/_rels/document.xml.rels",
    "ppt/presentation.xml",
    "ppt/_rels/presentation.xml.rels",
    "docProps/core.xml",
    "docProps/app.xml",
})
_TRACKED_RELS_PARTS = (
    "_rels/.rels",
    "word/_rels/document.xml.rels",
    "ppt/_rels/presentation.xml.rels",
)
_MAX_SNAPSHOT_BYTES = 50 * 1024 * 1024


def _resolve_rel_target(rels_part: str, target: str) -> str:
    """Resolve a relationship Target relative to its owner part into a ZIP member path."""
    if not target:
        return ""
    if target.startswith("/"):
        return target.lstrip("/")
    if rels_part == "_rels/.rels":
        return posixpath.normpath(target).lstrip("/")
    rels_dir = posixpath.dirname(rels_part)
    owner_dir = posixpath.dirname(rels_dir)
    joined = posixpath.join(owner_dir, target) if owner_dir else target
    return posixpath.normpath(joined).lstrip("/")


def parse_xml_safe(raw: bytes) -> etree._Element:
    """Parse XML bytes rejecting DOCTYPE/ENTITY declarations (blocks XXE and attribute-entity expansion)."""
    upper = raw.upper()
    if b"<!DOCTYPE" in upper or b"<!ENTITY" in upper:
        raise etree.XMLSyntaxError("Disallowed DOCTYPE/ENTITY declaration in OOXML.", 0, 1, 1)
    return etree.fromstring(
        raw,
        parser=etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False),
    )


def _parse_content_types(raw: bytes) -> Tuple[Dict[str, str], Dict[str, str]]:
    overrides: Dict[str, str] = {}
    defaults: Dict[str, str] = {}
    try:
        root = parse_xml_safe(raw)
    except etree.XMLSyntaxError:
        return overrides, defaults
    for child in root:
        if not isinstance(child.tag, str):
            continue
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "Override":
            pn = child.get("PartName")
            ct = child.get("ContentType")
            if pn and ct:
                overrides[pn] = ct
        elif tag == "Default":
            ext = child.get("Extension")
            ct = child.get("ContentType")
            if ext and ct:
                defaults[ext.lower()] = ct
    return overrides, defaults


def _parse_rels(raw: bytes) -> List[Tuple[str, str, str, str]]:
    out: List[Tuple[str, str, str, str]] = []
    try:
        root = parse_xml_safe(raw)
    except etree.XMLSyntaxError:
        return out
    for child in root:
        if not isinstance(child.tag, str) or child.tag.rsplit("}", 1)[-1] != "Relationship":
            continue
        rid = child.get("Id") or ""
        rtype = child.get("Type") or ""
        target = child.get("Target") or ""
        tmode = child.get("TargetMode") or ""
        if rid and rtype and target:
            out.append((rid, rtype, target, tmode))
    return out


def _bounded_read(zf: zipfile.ZipFile, name: str, limit: int) -> Optional[bytes]:
    """Read a ZIP member enforcing an actual decompressed byte limit (resists spoofed file_size headers)."""
    if limit <= 0:
        return None
    with zf.open(name, "r") as stream:
        data = stream.read(limit + 1)
    if len(data) > limit:
        return None
    return data


def snapshot_ooxml_package(zip_path: Any, max_bytes: int = _MAX_SNAPSHOT_BYTES) -> Dict[str, Any]:
    """Capture extension parts, [Content_Types].xml, and root .rels from a .docx/.pptx/.dotx/.potx."""
    p = Path(zip_path)
    if not p.is_file():
        return {}
    try:
        with zipfile.ZipFile(p, "r") as zin:
            names = set(zin.namelist())
            ct_overrides: Dict[str, str] = {}
            ct_defaults: Dict[str, str] = {}
            if "[Content_Types].xml" in names:
                raw_ct = _bounded_read(zin, "[Content_Types].xml", 2 * 1024 * 1024)
                if raw_ct is not None:
                    ct_overrides, ct_defaults = _parse_content_types(raw_ct)

            rels: Dict[str, List[Tuple[str, str, str, str]]] = {}
            for rp in _TRACKED_RELS_PARTS:
                if rp in names:
                    raw_rel = _bounded_read(zin, rp, 2 * 1024 * 1024)
                    if raw_rel is not None:
                        rels[rp] = _parse_rels(raw_rel)

            parts: Dict[str, bytes] = {}
            total = 0
            for info in zin.infolist():
                name = info.filename
                if name.endswith("/") or name in _REGENERATED_ROOT_PARTS:
                    continue
                remaining = max_bytes - total
                if remaining <= 0:
                    # shortcut: stop snapshotting past max_bytes to bound RAM; raise cap if huge embedded media needs recovery
                    logger.debug(f"OOXML snapshot cap reached on '{p.name}'; skipping remaining large parts")
                    break
                data = _bounded_read(zin, name, remaining)
                if data is None:
                    logger.debug(f"OOXML part '{name}' exceeds remaining snapshot budget; skipping")
                    continue
                parts[name] = data
                total += len(data)

            return {
                "parts": parts,
                "ct_overrides": ct_overrides,
                "ct_defaults": ct_defaults,
                "rels": rels,
            }
    except (zipfile.BadZipFile, OSError, etree.XMLSyntaxError) as exc:
        logger.debug(f"OOXML snapshot skipped for '{p}': {exc}")
        return {}


def _next_rid(existing_ids: Set[str]) -> str:
    n = len(existing_ids) + 1
    while f"rId{n}" in existing_ids:
        n += 1
    return f"rId{n}"


def reconcile_ooxml_package(
    saved_zip_path: Any,
    snapshot: Optional[Dict[str, Any]],
    deleted_parts: Optional[Set[str]] = None,
) -> None:
    """Restore any extension parts, Content_Types overrides, or rels dropped by python-docx/python-pptx."""
    if not snapshot:
        return
    target = Path(saved_zip_path)
    if not target.is_file():
        return

    skip_deleted: Set[str] = set()
    for p in (deleted_parts or set()):
        norm_p = str(p).lstrip("/")
        if not norm_p:
            continue
        skip_deleted.add(norm_p)
        # Never resurrect companion _rels/<part>.rels for explicitly deleted parts (e.g. deleted charts)
        parent_dir = posixpath.dirname(norm_p)
        base = posixpath.basename(norm_p)
        if base and not norm_p.endswith(".rels"):
            rel_partner = posixpath.join(parent_dir, "_rels", f"{base}.rels").lstrip("/")
            skip_deleted.add(rel_partner)
    snap_parts: Dict[str, bytes] = snapshot.get("parts") or {}
    snap_overrides: Dict[str, str] = snapshot.get("ct_overrides") or {}
    snap_defaults: Dict[str, str] = snapshot.get("ct_defaults") or {}
    snap_rels: Dict[str, List[Tuple[str, str, str, str]]] = snapshot.get("rels") or {}

    try:
        with zipfile.ZipFile(target, "r") as zin:
            existing_names = set(zin.namelist())
            missing_parts = {
                k: v for k, v in snap_parts.items()
                if k not in existing_names and k.lstrip("/") not in skip_deleted
            }
            final_names = existing_names | set(missing_parts.keys())

            new_ct_bytes: Optional[bytes] = None
            if "[Content_Types].xml" in existing_names:
                cur_ct_raw = zin.read("[Content_Types].xml")
                cur_overrides, cur_defaults = _parse_content_types(cur_ct_raw)
                overrides_to_add: List[Tuple[str, str]] = []
                for pn, orig_ct in snap_overrides.items():
                    if pn in _MAIN_PART_NAMES:
                        continue
                    zip_member = pn.lstrip("/")
                    if zip_member not in final_names:
                        continue
                    cur_ct = cur_overrides.get(pn)
                    if cur_ct is None or (cur_ct == "application/xml" and orig_ct != "application/xml"):
                        overrides_to_add.append((pn, orig_ct))

                used_exts = {
                    posixpath.splitext(n)[1].lstrip(".").lower()
                    for n in final_names
                    if "." in posixpath.basename(n)
                }
                defaults_to_add = [
                    (ext, ct)
                    for ext, ct in snap_defaults.items()
                    if ext in used_exts and ext not in cur_defaults
                ]
                if overrides_to_add or defaults_to_add:
                    ct_root = parse_xml_safe(cur_ct_raw)
                    replace_pns = {pn for pn, _ in overrides_to_add}
                    for child in list(ct_root):
                        if isinstance(child.tag, str) and child.tag.rsplit("}", 1)[-1] == "Override" and child.get("PartName") in replace_pns:
                            ct_root.remove(child)
                    for ext, ct in defaults_to_add:
                        el = etree.SubElement(ct_root, f"{{{_CT_NS}}}Default")
                        el.set("Extension", ext)
                        el.set("ContentType", ct)
                    for pn, ct in overrides_to_add:
                        el = etree.SubElement(ct_root, f"{{{_CT_NS}}}Override")
                        el.set("PartName", pn)
                        el.set("ContentType", ct)
                    new_ct_bytes = etree.tostring(ct_root, encoding="utf-8", xml_declaration=True)

            updated_rels: Dict[str, bytes] = {}
            for rp, orig_entries in snap_rels.items():
                if rp not in existing_names:
                    continue
                cur_raw = zin.read(rp)
                cur_entries = _parse_rels(cur_raw)
                cur_ids = {rid for rid, _, _, _ in cur_entries}
                cur_keys = {
                    (rtype, _resolve_rel_target(rp, tgt) if tmode.lower() != "external" else tgt)
                    for _, rtype, tgt, tmode in cur_entries
                }
                to_add: List[Tuple[str, str, str, str]] = []
                for rid, rtype, tgt, tmode in orig_entries:
                    is_ext = tmode.lower() == "external"
                    resolved = tgt if is_ext else _resolve_rel_target(rp, tgt)
                    if not is_ext and resolved not in final_names:
                        continue
                    if (rtype, resolved) in cur_keys:
                        continue
                    use_id = rid if rid not in cur_ids else _next_rid(cur_ids)
                    cur_ids.add(use_id)
                    cur_keys.add((rtype, resolved))
                    to_add.append((use_id, rtype, tgt, tmode))
                if to_add:
                    rel_root = parse_xml_safe(cur_raw)
                    for use_id, rtype, tgt, tmode in to_add:
                        el = etree.SubElement(rel_root, f"{{{_REL_NS}}}Relationship")
                        el.set("Id", use_id)
                        el.set("Type", rtype)
                        el.set("Target", tgt)
                        if tmode:
                            el.set("TargetMode", tmode)
                    updated_rels[rp] = etree.tostring(rel_root, encoding="utf-8", xml_declaration=True)

            if not missing_parts and new_ct_bytes is None and not updated_rels:
                return

            tmp_path = target.parent / f".{target.stem}.ooxml.{uuid.uuid4().hex[:8]}{target.suffix}"
            try:
                with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                    for info in zin.infolist():
                        name = info.filename
                        if name == "[Content_Types].xml" and new_ct_bytes is not None:
                            zout.writestr(name, new_ct_bytes)
                        elif name in updated_rels:
                            zout.writestr(name, updated_rels[name])
                        else:
                            zout.writestr(info, zin.read(name))
                    for m_name, m_bytes in missing_parts.items():
                        zout.writestr(m_name, m_bytes)
                os.replace(str(tmp_path), str(target))
            except Exception:
                try:
                    if tmp_path.exists():
                        tmp_path.unlink()
                except OSError:
                    pass
                raise
    except (zipfile.BadZipFile, OSError, etree.XMLSyntaxError) as exc:
        logger.warning(f"Non-fatal OOXML reconcile error on '{target.name}': {exc}")
