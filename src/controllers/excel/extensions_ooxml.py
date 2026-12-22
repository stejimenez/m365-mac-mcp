"""Lossless Excel 365 worksheet <extLst> preservation (x14 Data Validations, x14 Conditional Formatting, Sparklines, etc.)."""

from __future__ import annotations

import os
import re
import uuid
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape, quoteattr

from controllers.excel.comments_ooxml import (
    _ET_NS_LOCK,
    _MAIN_NS,
    _OFFICE_REL_NS,
    _map_sheet_titles_to_zip_parts,
    _new_guid,
)
from utils.logger import setup_logger

logger = setup_logger(__name__)

_X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_XM_NS = "http://schemas.microsoft.com/office/excel/2006/main"
_XR_NS = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
_XR2_NS = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"
_XR3_NS = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3"
_X15_NS = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"

_X14_DV_URI = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"
_X14_DV_URI_UPPER = _X14_DV_URI.upper()

_CANONICAL_EXT_NS: Tuple[Tuple[str, str], ...] = (
    ("x14", _X14_NS),
    ("xm", _XM_NS),
    ("xr", _XR_NS),
    ("xr2", _XR2_NS),
    ("xr3", _XR3_NS),
    ("x15", _X15_NS),
    ("mc", _MC_NS),
)

_ATTR_ENTITIES = {"\n": "&#10;", "\r": "&#13;"}
_STRING_LITERAL_RE = re.compile(r'"(?:""|[^"])*"')
_TRAILING_EXTLST_CLOSE_RE = re.compile(rb"</extLst>\s*</worksheet>\s*$")
_TRAILING_EXTLST_SELF_RE = re.compile(rb"<extLst\b[^>]*/>(?=\s*</worksheet>\s*$)")
_EXTLST_TOKEN_RE = re.compile(rb"<(/?)extLst\b([^>]*?)(/?)>")
_EXT_TOKEN_RE = re.compile(rb"<(/?)ext\b([^>]*?)(/?)>")
_URI_ATTR_RE = re.compile(rb"""\buri\s*=\s*(?:"([^"]+)"|'([^']+)')""")
_DEFAULT_MAIN_XMLNS_RE = re.compile(
    r'\s+xmlns="' + re.escape(_MAIN_NS) + r'"'
)


def _attr(val: str) -> str:
    return quoteattr(str(val), entities=_ATTR_ENTITIES)


def _parse_bool_attr(val: Optional[str], default: bool = False) -> bool:
    if val is None:
        return default
    return str(val).strip().lower() in ("1", "true")


def has_cross_sheet_ref(formula: Optional[str]) -> bool:
    """Return True if a validation formula references another worksheet ('!' outside quoted literals)."""
    if not formula or not isinstance(formula, str):
        return False
    stripped = _STRING_LITERAL_RE.sub("", formula)
    return "!" in stripped


def _has_relationship_attrs(elem: ET.Element) -> bool:
    """Return True if an XML subtree contains any OOXML relationship attribute (e.g. r:id)."""
    rel_prefix = f"{{{_OFFICE_REL_NS}}}"
    for node in elem.iter():
        for attr_name in node.attrib:
            if attr_name.startswith(rel_prefix):
                return True
    return False


def _serialize_raw_ext_element(ext_el: ET.Element) -> str:
    """Thread-safely serialize a preserved <ext uri=...> element with canonical OOXML prefixes."""
    orig_tail = ext_el.tail
    ext_el.tail = None
    try:
        with _ET_NS_LOCK:
            ET.register_namespace("", _MAIN_NS)
            for prefix, ns_uri in _CANONICAL_EXT_NS:
                ET.register_namespace(prefix, ns_uri)
            raw = ET.tostring(ext_el, encoding="unicode").rstrip()
    finally:
        ext_el.tail = orig_tail
    # Strip redundant default xmlns on the opening <ext ...> tag since <worksheet> declares it
    end_open = raw.find(">")
    if end_open != -1:
        open_tag = _DEFAULT_MAIN_XMLNS_RE.sub("", raw[: end_open + 1], count=1)
        raw = open_tag + raw[end_open + 1 :]
    return raw


def _parse_x14_data_validations(ext_el: ET.Element) -> Tuple[List[Dict[str, Any]], bool]:
    """Parse <x14:dataValidations> inside an <ext> block into structured rule dicts."""
    dvs_el = ext_el.find(f"{{{_X14_NS}}}dataValidations")
    if dvs_el is None:
        return [], False
    disable_prompts = _parse_bool_attr(dvs_el.get("disablePrompts"), default=False)
    rules: List[Dict[str, Any]] = []
    for dv_el in dvs_el.findall(f"{{{_X14_NS}}}dataValidation"):
        sqref_el = dv_el.find(f"{{{_XM_NS}}}sqref")
        sqref = " ".join((sqref_el.text or "").split()) if sqref_el is not None else ""
        if not sqref:
            continue

        f1_el = dv_el.find(f"{{{_X14_NS}}}formula1/{{{_XM_NS}}}f")
        f2_el = dv_el.find(f"{{{_X14_NS}}}formula2/{{{_XM_NS}}}f")
        f1 = f1_el.text if f1_el is not None and f1_el.text is not None else None
        f2 = f2_el.text if f2_el is not None and f2_el.text is not None else None

        # In both ECMA-376 and MS-XLSX x14:dataValidation, showDropDown="1" HIDES the arrow.
        hide_dropdown = _parse_bool_attr(dv_el.get("showDropDown"), default=False)
        uid = dv_el.get(f"{{{_XR_NS}}}uid") or _new_guid()
        rules.append(
            {
                "type": dv_el.get("type") or "list",
                "operator": dv_el.get("operator"),
                "allow_blank": _parse_bool_attr(dv_el.get("allowBlank"), default=False),
                "show_dropdown": not hide_dropdown,
                "show_input_message": _parse_bool_attr(dv_el.get("showInputMessage"), default=False),
                "show_error_message": _parse_bool_attr(dv_el.get("showErrorMessage"), default=False),
                "error_style": dv_el.get("errorStyle") or "stop",
                "prompt_title": dv_el.get("promptTitle"),
                "prompt": dv_el.get("prompt"),
                "error_title": dv_el.get("errorTitle"),
                "error": dv_el.get("error"),
                "formula1": f1,
                "formula2": f2,
                "sqref": sqref,
                "uid": uid,
            }
        )
    return rules, disable_prompts


def extract_workbook_extensions_from_zip(xlsx_path: Any) -> Dict[str, Dict[str, Any]]:
    """Extract safe worksheet <extLst> extensions (x14 DVs, x14 CFs, sparklines, etc.) from an .xlsx/.xlsm ZIP."""
    p = Path(xlsx_path)
    if not p.is_file():
        return {}
    extensions_by_sheet: Dict[str, Dict[str, Any]] = {}
    try:
        with zipfile.ZipFile(p, "r") as zin:
            names = set(zin.namelist())
            sheet_paths = _map_sheet_titles_to_zip_parts(zin)
            for title, part in sheet_paths.items():
                if part not in names:
                    continue
                raw_bytes = zin.read(part)
                if b"extLst" not in raw_bytes:
                    continue
                try:
                    root = ET.fromstring(raw_bytes)
                except ET.ParseError:
                    continue
                ext_lst = root.find(f"{{{_MAIN_NS}}}extLst")
                if ext_lst is None:
                    continue

                x14_dvs: List[Dict[str, Any]] = []
                disable_prompts = False
                raw_exts: List[Dict[str, str]] = []

                for ext_el in ext_lst.findall(f"{{{_MAIN_NS}}}ext"):
                    uri = (ext_el.get("uri") or "").strip()
                    if not uri:
                        continue
                    if uri.upper() == _X14_DV_URI_UPPER:
                        parsed_dvs, parsed_dp = _parse_x14_data_validations(ext_el)
                        if parsed_dvs:
                            x14_dvs.extend(parsed_dvs)
                            disable_prompts = disable_prompts or parsed_dp
                        continue
                    if _has_relationship_attrs(ext_el):
                        logger.debug(
                            f"Skipping relationship-bound worksheet ext '{uri}' on '{title}' to prevent dangling r:id."
                        )
                        continue
                    raw_exts.append({"uri": uri, "xml": _serialize_raw_ext_element(ext_el)})

                if x14_dvs or raw_exts:
                    extensions_by_sheet[title] = {
                        "x14_dvs": x14_dvs,
                        "x14_dv_disable_prompts": disable_prompts,
                        "raw_exts": raw_exts,
                    }
    except zipfile.BadZipFile:
        return {}
    except Exception as exc:
        logger.warning(f"Non-fatal worksheet extension extraction error on '{p.name}': {exc}")
        return extensions_by_sheet
    return extensions_by_sheet


def get_sheet_x14_dvs(wb: Any, sheet_name: str) -> List[Dict[str, Any]]:
    """Return the list of x14 Data Validation dicts attached to `wb` for `sheet_name`."""
    ext_map = getattr(wb, "_m365_sheet_extensions", None)
    if not isinstance(ext_map, dict):
        return []
    entry = ext_map.get(sheet_name)
    if not isinstance(entry, dict):
        return []
    dvs = entry.get("x14_dvs")
    return dvs if isinstance(dvs, list) else []


def ensure_sheet_ext_entry(wb: Any, sheet_name: str) -> Dict[str, Any]:
    """Ensure `wb._m365_sheet_extensions[sheet_name]` exists and return it."""
    ext_map = getattr(wb, "_m365_sheet_extensions", None)
    if not isinstance(ext_map, dict):
        ext_map = {}
        setattr(wb, "_m365_sheet_extensions", ext_map)
    entry = ext_map.get(sheet_name)
    if not isinstance(entry, dict):
        entry = {"x14_dvs": [], "x14_dv_disable_prompts": False, "raw_exts": []}
        ext_map[sheet_name] = entry
    entry.setdefault("x14_dvs", [])
    entry.setdefault("x14_dv_disable_prompts", False)
    entry.setdefault("raw_exts", [])
    return entry


def serialize_x14_data_validations_ext(
    x14_dvs: List[Dict[str, Any]],
    *,
    disable_prompts: bool = False,
) -> str:
    """Serialize structured x14_dvs dicts into a native Excel 365 <ext uri=...><x14:dataValidations> block."""
    valid_rules = [r for r in x14_dvs if str(r.get("sqref") or "").strip()]
    if not valid_rules:
        return ""
    dp_attr = ' disablePrompts="1"' if disable_prompts else ""
    parts: List[str] = [
        f'<ext uri="{_X14_DV_URI}">',
        (
            f'<x14:dataValidations xmlns:x14="{_X14_NS}" xmlns:xm="{_XM_NS}" '
            f'xmlns:xr="{_XR_NS}"{dp_attr} count="{len(valid_rules)}">'
        ),
    ]
    for rule in valid_rules:
        attrs: List[str] = [f'type={_attr(rule.get("type") or "list")}']
        op = rule.get("operator")
        if op:
            attrs.append(f"operator={_attr(op)}")
        if rule.get("allow_blank"):
            attrs.append('allowBlank="1"')
        if rule.get("type", "list") == "list" and rule.get("show_dropdown") is False:
            # Inverted in OOXML: showDropDown="1" hides the dropdown arrow
            attrs.append('showDropDown="1"')
        show_input = rule.get("show_input_message")
        if show_input is None:
            show_input = bool(rule.get("prompt_title") or rule.get("prompt"))
        if show_input:
            attrs.append('showInputMessage="1"')
        show_error = rule.get("show_error_message")
        if show_error is None:
            show_error = bool(rule.get("error_title") or rule.get("error"))
        if show_error:
            attrs.append('showErrorMessage="1"')
        err_style = rule.get("error_style")
        if err_style and err_style != "stop":
            attrs.append(f"errorStyle={_attr(err_style)}")
        if rule.get("error_title") is not None:
            attrs.append(f'errorTitle={_attr(rule["error_title"])}')
        if rule.get("error") is not None:
            attrs.append(f'error={_attr(rule["error"])}')
        if rule.get("prompt_title") is not None:
            attrs.append(f'promptTitle={_attr(rule["prompt_title"])}')
        if rule.get("prompt") is not None:
            attrs.append(f'prompt={_attr(rule["prompt"])}')
        uid = rule.get("uid") or _new_guid()
        attrs.append(f'xr:uid={_attr(uid)}')

        parts.append(f'<x14:dataValidation {" ".join(attrs)}>')
        f1 = rule.get("formula1")
        if f1 is not None and str(f1) != "":
            clean_f1 = str(f1)[1:] if str(f1).startswith("=") else str(f1)
            parts.append(f"<x14:formula1><xm:f>{escape(clean_f1)}</xm:f></x14:formula1>")
        f2 = rule.get("formula2")
        if f2 is not None and str(f2) != "":
            clean_f2 = str(f2)[1:] if str(f2).startswith("=") else str(f2)
            parts.append(f"<x14:formula2><xm:f>{escape(clean_f2)}</xm:f></x14:formula2>")
        sqref = " ".join(str(rule["sqref"]).split())
        parts.append(f"<xm:sqref>{escape(sqref)}</xm:sqref>")
        parts.append("</x14:dataValidation>")

    parts.append("</x14:dataValidations></ext>")
    return "".join(parts)


def _rewrite_bare_formula(
    formula: str,
    old_name: str,
    new_name: str,
    rewriter: Callable[[str, str, str], str],
) -> str:
    """Rewrite a sheet-rename reference on an <xm:f> formula stored without a leading '='."""
    if not formula or "!" not in formula:
        return formula
    had_eq = formula.startswith("=")
    prefixed = formula if had_eq else "=" + formula
    updated = rewriter(prefixed, old_name, new_name)
    if updated == prefixed:
        return formula
    return updated if had_eq else updated[1:]


def rewrite_extensions_sheet_rename(
    extensions_by_sheet: Optional[Dict[str, Dict[str, Any]]],
    old_name: str,
    new_name: str,
    rewriter: Callable[[str, str, str], str],
) -> List[str]:
    """Update sheet map keys and rewrite cross-sheet <xm:f> references on worksheet rename."""
    if not isinstance(extensions_by_sheet, dict):
        return []
    affected: List[str] = []
    if old_name in extensions_by_sheet and old_name != new_name:
        extensions_by_sheet[new_name] = extensions_by_sheet.pop(old_name)
        affected.append(new_name)

    xm_f_tag = f"{{{_XM_NS}}}f"
    for sheet_title, entry in extensions_by_sheet.items():
        if not isinstance(entry, dict):
            continue
        sheet_changed = False
        for rule in entry.get("x14_dvs") or []:
            for fk in ("formula1", "formula2"):
                fval = rule.get(fk)
                if isinstance(fval, str) and "!" in fval:
                    updated = _rewrite_bare_formula(fval, old_name, new_name, rewriter)
                    if updated != fval:
                        rule[fk] = updated
                        sheet_changed = True
        for raw_ext in entry.get("raw_exts") or []:
            raw_xml = raw_ext.get("xml")
            if not raw_xml or "!" not in raw_xml:
                continue
            try:
                wrapped = f'<root xmlns="{_MAIN_NS}">{raw_xml}</root>'
                root = ET.fromstring(wrapped)
                ext_el = root.find(f"{{{_MAIN_NS}}}ext")
                if ext_el is None:
                    continue
                ext_changed = False
                for f_el in ext_el.iter(xm_f_tag):
                    if f_el.text and "!" in f_el.text:
                        updated = _rewrite_bare_formula(f_el.text, old_name, new_name, rewriter)
                        if updated != f_el.text:
                            f_el.text = updated
                            ext_changed = True
                if ext_changed:
                    raw_ext["xml"] = _serialize_raw_ext_element(ext_el)
                    sheet_changed = True
            except ET.ParseError:
                continue
        if sheet_changed and sheet_title not in affected:
            affected.append(sheet_title)
    return affected


def _find_top_level_ext_items(inner_bytes: bytes) -> List[bytes]:
    """Split direct <ext> children inside a worksheet <extLst>, tolerating nested <ext> elements."""
    items: List[bytes] = []
    depth = 0
    start_pos: Optional[int] = None
    for m in _EXT_TOKEN_RE.finditer(inner_bytes):
        is_close = bool(m.group(1))
        is_self = bool(m.group(3))
        if is_self:
            if depth == 0:
                items.append(m.group(0))
        elif not is_close:
            if depth == 0:
                start_pos = m.start()
            depth += 1
        else:
            if depth > 0:
                depth -= 1
                if depth == 0 and start_pos is not None:
                    items.append(inner_bytes[start_pos : m.end()])
                    start_pos = None
    return items


def _splice_extensions_into_sheet_xml(
    sheet_bytes: bytes,
    ext_blocks: List[Tuple[str, bytes]],
) -> bytes:
    """Splice <ext> blocks into the worksheet-level <extLst> strictly before </worksheet>."""
    if not ext_blocks:
        return sheet_bytes

    new_by_uri_upper = {uri.upper(): xml_b for uri, xml_b in ext_blocks}
    m_close = _TRAILING_EXTLST_CLOSE_RE.search(sheet_bytes)
    if m_close:
        close_tag_end = m_close.start() + len(b"</extLst>")
        # Scan backwards over <extLst> tokens up to close_tag_end to find the matching top-level opening tag
        depth = 0
        open_match = None
        for m in reversed(list(_EXTLST_TOKEN_RE.finditer(sheet_bytes, 0, close_tag_end))):
            is_close = bool(m.group(1))
            is_self = bool(m.group(3))
            if is_self:
                continue
            if is_close:
                depth += 1
            else:
                depth -= 1
                if depth == 0:
                    open_match = m
                    break
        if open_match is not None:
            open_tag = sheet_bytes[open_match.start() : open_match.end()]
            inner_bytes = sheet_bytes[open_match.end() : m_close.start()]
            kept_existing: List[bytes] = []
            for item_bytes in _find_top_level_ext_items(inner_bytes):
                m_uri = _URI_ATTR_RE.search(item_bytes)
                raw_uri = (m_uri.group(1) or m_uri.group(2)) if m_uri else b""
                uri_upper = raw_uri.decode("utf-8", errors="ignore").upper()
                if uri_upper and uri_upper in new_by_uri_upper:
                    continue
                kept_existing.append(item_bytes)
            merged = (
                open_tag
                + b"".join(kept_existing)
                + b"".join(b for _, b in ext_blocks)
                + b"</extLst>"
            )
            return sheet_bytes[: open_match.start()] + merged + sheet_bytes[close_tag_end:]

    merged = b"<extLst>" + b"".join(b for _, b in ext_blocks) + b"</extLst>"
    m_self = _TRAILING_EXTLST_SELF_RE.search(sheet_bytes)
    if m_self:
        return sheet_bytes[: m_self.start()] + merged + sheet_bytes[m_self.end() :]

    end_idx = sheet_bytes.rfind(b"</worksheet>")
    if end_idx != -1:
        return sheet_bytes[:end_idx] + merged + sheet_bytes[end_idx:]
    return sheet_bytes


def finalize_saved_extensions_in_zip(
    xlsx_path: Any,
    wb: Any,
    extensions_by_sheet: Optional[Dict[str, Dict[str, Any]]],
) -> None:
    """Atomically inject preserved worksheet <extLst> blocks into a saved .xlsx/.xlsm ZIP."""
    if not extensions_by_sheet:
        return
    p = Path(xlsx_path)
    if not p.is_file():
        return

    active_titles = {ws.title for ws in wb.worksheets}
    blocks_by_sheet: Dict[str, List[Tuple[str, bytes]]] = {}
    for title, entry in extensions_by_sheet.items():
        if title not in active_titles or not isinstance(entry, dict):
            continue
        blocks: List[Tuple[str, bytes]] = []
        x14_dvs = entry.get("x14_dvs") or []
        if x14_dvs:
            dv_xml = serialize_x14_data_validations_ext(
                x14_dvs,
                disable_prompts=bool(entry.get("x14_dv_disable_prompts", False)),
            )
            if dv_xml:
                blocks.append((_X14_DV_URI, dv_xml.encode("utf-8")))
        for raw_ext in entry.get("raw_exts") or []:
            uri = str(raw_ext.get("uri") or "").strip()
            xml_str = raw_ext.get("xml") or ""
            if uri and xml_str:
                blocks.append((uri, xml_str.encode("utf-8")))
        if blocks:
            blocks_by_sheet[title] = blocks

    if not blocks_by_sheet:
        return

    with zipfile.ZipFile(p, "r") as zin:
        names = set(zin.namelist())
        sheet_paths = _map_sheet_titles_to_zip_parts(zin)
        patched_sheets: Dict[str, bytes] = {}
        for title, blocks in blocks_by_sheet.items():
            sheet_part = sheet_paths.get(title)
            if not sheet_part or sheet_part not in names:
                continue
            patched_sheets[sheet_part] = _splice_extensions_into_sheet_xml(
                zin.read(sheet_part), blocks
            )
        if not patched_sheets:
            return

        tmp_path = p.parent / f".{p.name}.ext.{uuid.uuid4().hex[:8]}.tmp"
        try:
            with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    fname = item.filename
                    if fname in patched_sheets:
                        zout.writestr(item, patched_sheets[fname])
                    else:
                        zout.writestr(item, zin.read(fname))
            os.replace(str(tmp_path), str(p))
        except BaseException:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except OSError:
                    pass
            raise
