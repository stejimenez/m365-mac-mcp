"""Lossless Excel Scenario Manager OOXML preservation, reader, CRUD, restore, and native apply helpers."""

from __future__ import annotations

import copy
import io
import os
import re
import uuid
import warnings
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import quoteattr

from openpyxl import load_workbook

from controllers.excel.comments_ooxml import (
    _MAIN_NS,
    _map_sheet_titles_to_zip_parts,
)
from controllers.excel.extensions_ooxml import extract_workbook_extensions_from_zip
from utils.logger import setup_logger
from utils.validators import (
    resolve_file_path,
    sanitize_excel_formula_quotes,
    sanitize_excel_write_value,
    validate_cell_ref,
)

logger = setup_logger(__name__)

# Worksheet <extLst> blocks are extracted & preserved by extensions_ooxml; suppress openpyxl's noisy warning safely once at module import.
warnings.filterwarnings(
    "ignore",
    message=r".*extension is not supported and will be removed",
    category=UserWarning,
    module=r"openpyxl\..*",
)

# Standard OOXML built-in number format codes (ECMA-376 Part 1 §18.8.30)
_BUILTIN_NUMFMTS: Dict[int, str] = {
    0: "General",
    1: "0",
    2: "0.00",
    3: "#,##0",
    4: "#,##0.00",
    5: '"$"#,##0_);("$"#,##0)',
    6: '"$"#,##0_);[Red]("$"#,##0)',
    7: '"$"#,##0.00_);("$"#,##0.00)',
    8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
    9: "0%",
    10: "0.00%",
    11: "0.00E+00",
    12: "# ?/?",
    13: "# ??/??",
    14: "mm-dd-yy",
    15: "d-mmm-yy",
    16: "d-mmm",
    17: "mmm-yy",
    18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM",
    20: "h:mm",
    21: "h:mm:ss",
    22: "m/d/yy h:mm",
    37: "#,##0 ;(#,##0)",
    38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)",
    40: "#,##0.00;[Red](#,##0.00)",
    41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
    45: "mm:ss",
    46: "[h]:mm:ss",
    47: "mmss.0",
    48: "##0.0E+0",
    49: "@",
}

_SCENARIOS_BLOCK_RE = re.compile(
    rb"<scenarios\b[^>]*?(?:/>|>.*?</scenarios>)",
    re.DOTALL,
)
_BARE_INPUT_CELLS_RE = re.compile(
    rb"<inputCells\b(?![^>]*\bval\s*=)([^>]*?)(/?)>",
    re.DOTALL,
)
_PRE_SCENARIO_ANCHORS = (
    re.compile(rb"</protectedRanges>"),
    re.compile(rb"<protectedRanges\b[^>]*/>"),
    re.compile(rb"</sheetProtection>"),
    re.compile(rb"<sheetProtection\b[^>]*/>"),
    re.compile(rb"</sheetCalcPr>"),
    re.compile(rb"<sheetCalcPr\b[^>]*/>"),
    re.compile(rb"</sheetData>"),
    re.compile(rb"<sheetData\b[^>]*/>"),
)


def _parse_styles_numfmts(styles_bytes: bytes) -> Dict[int, str]:
    """Extract {numFmtId: formatCode} from xl/styles.xml combined with built-in OOXML IDs."""
    mapping: Dict[int, str] = dict(_BUILTIN_NUMFMTS)
    if not styles_bytes:
        return mapping
    try:
        root = ET.fromstring(styles_bytes)
    except Exception:
        return mapping
    for el in root.findall(f".//{{{_MAIN_NS}}}numFmts/{{{_MAIN_NS}}}numFmt"):
        raw_id = el.attrib.get("numFmtId")
        code = el.attrib.get("formatCode")
        if raw_id is None or code is None:
            continue
        try:
            mapping[int(raw_id)] = code
        except ValueError:
            continue
    return mapping


def _parse_typed_scenario_val(raw_val: str) -> Any:
    """Convert a Scenario Manager XML val string into a clean Python scalar for reading/applying."""
    if raw_val is None or raw_val == "":
        return None
    if raw_val.startswith("="):
        return raw_val
    low = raw_val.strip().lower()
    if low == "true":
        return True
    if low == "false":
        return False
    s = raw_val.strip()
    # Preserve strings with leading zeros (e.g. ZIP codes "01234")
    if len(s) > 1 and s[0] == "0" and s[1].isdigit():
        return raw_val
    try:
        return int(s)
    except ValueError:
        pass
    try:
        f = float(s)
        return sanitize_excel_write_value(f)
    except ValueError:
        return raw_val


def _value_to_scenario_str(val: Any) -> str:
    """Serialize a Python cell value into an OOXML Scenario Manager <inputCells val='...'> string."""
    val = sanitize_excel_write_value(val)
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    if isinstance(val, str) and val.startswith("="):
        return sanitize_excel_formula_quotes(val)
    return str(val)


def extract_workbook_scenarios_from_zip(
    xlsx_path: Any,
) -> Tuple[Dict[str, Dict[str, Any]], bool]:
    """Extract Scenario Manager definitions per sheet title with resolved formatCode strings.

    Returns (scenarios_by_sheet, has_missing_val_attr).
    """
    p = Path(xlsx_path)
    scenarios_by_sheet: Dict[str, Dict[str, Any]] = {}
    has_missing_val = False
    if not p.is_file():
        return scenarios_by_sheet, False

    try:
        with zipfile.ZipFile(p, "r") as z:
            names = set(z.namelist())
            styles_map = _parse_styles_numfmts(
                z.read("xl/styles.xml") if "xl/styles.xml" in names else b""
            )
            sheet_paths = _map_sheet_titles_to_zip_parts(z)
            for title, sheet_part in sheet_paths.items():
                if sheet_part not in names:
                    continue
                raw = z.read(sheet_part)
                if b"<scenarios" not in raw:
                    continue
                m = _SCENARIOS_BLOCK_RE.search(raw)
                if not m:
                    continue
                frag = m.group(0)
                if _BARE_INPUT_CELLS_RE.search(frag):
                    has_missing_val = True
                try:
                    sc_root = ET.fromstring(frag)
                except Exception as exc:
                    logger.warning(
                        f"Could not parse <scenarios> fragment on sheet '{title}': {exc}"
                    )
                    continue

                def _opt_int(v: Optional[str]) -> Optional[int]:
                    if v is None or v == "":
                        return None
                    try:
                        return int(v)
                    except ValueError:
                        return None

                scenarios_list: List[Dict[str, Any]] = []
                for sc_el in sc_root:
                    if not sc_el.tag.endswith("scenario"):
                        continue
                    sc_name = sc_el.attrib.get("name", "")
                    if not sc_name:
                        continue
                    locked_raw = sc_el.attrib.get("locked")
                    locked = True if locked_raw is None else (locked_raw in ("1", "true", "True"))
                    hidden_raw = sc_el.attrib.get("hidden")
                    hidden = False if hidden_raw is None else (hidden_raw in ("1", "true", "True"))
                    input_cells: List[Dict[str, Any]] = []
                    for ic_el in sc_el:
                        if not ic_el.tag.endswith("inputCells"):
                            continue
                        ref = (ic_el.attrib.get("r") or "").strip().upper()
                        if not ref:
                            continue
                        val_present = "val" in ic_el.attrib
                        if not val_present:
                            has_missing_val = True
                        val_str = ic_el.attrib.get("val", "")
                        nf_id = _opt_int(ic_el.attrib.get("numFmtId"))
                        fmt_code = styles_map.get(nf_id) if nf_id is not None else None
                        input_cells.append(
                            {
                                "r": ref,
                                "val": val_str,
                                "deleted": ic_el.attrib.get("deleted") in ("1", "true", "True"),
                                "undone": ic_el.attrib.get("undone") in ("1", "true", "True"),
                                "numFmtId": nf_id,
                                "format_code": fmt_code,
                            }
                        )
                    scenarios_list.append(
                        {
                            "name": sc_name,
                            "locked": locked,
                            "hidden": hidden,
                            "user": sc_el.attrib.get("user"),
                            "comment": sc_el.attrib.get("comment"),
                            "input_cells": input_cells,
                        }
                    )

                if scenarios_list:
                    scenarios_by_sheet[title] = {
                        "current": _opt_int(sc_root.attrib.get("current")),
                        "show": _opt_int(sc_root.attrib.get("show")),
                        "sqref": sc_root.attrib.get("sqref"),
                        "scenarios": scenarios_list,
                    }
    except zipfile.BadZipFile:
        return {}, False
    except Exception as exc:
        logger.warning(f"Non-fatal scenario extraction error on '{p.name}': {exc}")
        return scenarios_by_sheet, has_missing_val

    return scenarios_by_sheet, has_missing_val


def load_workbook_scenario_safe(
    xlsx_path: Any,
    *,
    keep_vba: bool = False,
    data_only: bool = False,
    read_only: bool = False,
    loader: Any = None,
) -> Tuple[Any, Dict[str, Dict[str, Any]]]:
    """Load an openpyxl workbook safely even when Scenario Manager contains blank <inputCells/>."""
    p = Path(xlsx_path)
    load_fn = loader or load_workbook
    scenarios_by_sheet, has_missing_val = extract_workbook_scenarios_from_zip(p)
    extensions_by_sheet = (
        extract_workbook_extensions_from_zip(p) if (not read_only and not data_only) else {}
    )

    if not has_missing_val:
        wb = load_fn(str(p), keep_vba=keep_vba, data_only=data_only, read_only=read_only)
        setattr(wb, "_m365_scenarios", scenarios_by_sheet)
        if not read_only and not data_only:
            setattr(wb, "_m365_sheet_extensions", extensions_by_sheet)
        return wb, scenarios_by_sheet

    # Sanitize bare <inputCells r="..."/> -> add val="" in an in-memory ZIP so openpyxl does not crash
    buf = io.BytesIO()
    with zipfile.ZipFile(p, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if (
                item.filename.startswith("xl/worksheets/")
                and item.filename.endswith(".xml")
                and b"<inputCells" in data
            ):
                data = _BARE_INPUT_CELLS_RE.sub(rb'<inputCells\1 val=""\2>', data)
            zout.writestr(item, data)
    buf.seek(0)
    wb = load_fn(buf, keep_vba=keep_vba, data_only=data_only, read_only=read_only)
    setattr(wb, "_m365_scenarios", scenarios_by_sheet)
    if not read_only and not data_only:
        setattr(wb, "_m365_sheet_extensions", extensions_by_sheet)
    return wb, scenarios_by_sheet


def _append_missing_numfmts_to_styles(
    styles_bytes: bytes, new_entries: List[Tuple[int, str]]
) -> bytes:
    """Splice newly allocated <numFmt> entries into xl/styles.xml without re-serializing unrelated XML."""
    if not new_entries or not styles_bytes:
        return styles_bytes
    text = styles_bytes.decode("utf-8")
    tags = "".join(
        f'<numFmt numFmtId="{nf_id}" formatCode={quoteattr(code)}/>'
        for nf_id, code in new_entries
    )
    m_close = re.search(r"</numFmts>", text)
    if m_close:
        # Increment count="..." on <numFmts ...>
        m_open = re.search(r"<numFmts\b([^>]*)>", text)
        if m_open:
            attrs = m_open.group(1)
            m_cnt = re.search(r'count="(\d+)"', attrs)
            if m_cnt:
                old_cnt = int(m_cnt.group(1))
                new_attrs = (
                    attrs[: m_cnt.start(1)]
                    + str(old_cnt + len(new_entries))
                    + attrs[m_cnt.end(1) :]
                )
                text = text[: m_open.start(1)] + new_attrs + text[m_open.end(1) :]
                # Re-locate closing tag after replacement
                m_close = re.search(r"</numFmts>", text)
        if m_close:
            text = text[: m_close.start()] + tags + text[m_close.start() :]
            return text.encode("utf-8")

    # Self-closing <numFmts count="0"/> or <numFmts/> emitted by fresh openpyxl workbooks: replace in place
    m_self = re.search(r"<numFmts\b[^>]*/>", text)
    if m_self:
        block = f'<numFmts count="{len(new_entries)}">{tags}</numFmts>'
        text = text[: m_self.start()] + block + text[m_self.end() :]
        return text.encode("utf-8")

    # No <numFmts> block yet: insert immediately after <styleSheet ...>
    m_ss = re.search(r"<styleSheet\b[^>]*>", text)
    if m_ss:
        block = f'<numFmts count="{len(new_entries)}">{tags}</numFmts>'
        text = text[: m_ss.end()] + block + text[m_ss.end() :]
        return text.encode("utf-8")
    return styles_bytes


def _build_scenarios_xml_bytes(
    sheet_state: Dict[str, Any],
    code_to_id: Dict[str, int],
    next_custom_id_box: List[int],
    added_numfmts: List[Tuple[int, str]],
) -> bytes:
    """Serialize a sheet's Scenario Manager state into ECMA-376 <scenarios> XML bytes."""
    sc_list = sheet_state.get("scenarios") or []
    if not sc_list:
        return b""

    root_attrs: List[str] = []
    if sheet_state.get("current") is not None:
        cur = max(0, min(int(sheet_state["current"]), len(sc_list) - 1))
        root_attrs.append(f'current="{cur}"')
    if sheet_state.get("show") is not None:
        shw = max(0, min(int(sheet_state["show"]), len(sc_list) - 1))
        root_attrs.append(f'show="{shw}"')
    sqref = sheet_state.get("sqref")
    if sqref:
        root_attrs.append(f"sqref={quoteattr(str(sqref))}")

    parts: List[str] = [
        f"<scenarios {' '.join(root_attrs)}>" if root_attrs else "<scenarios>"
    ]
    for sc in sc_list:
        ic_list = sc.get("input_cells") or []
        sc_attrs: List[str] = [f"name={quoteattr(str(sc['name']))}"]
        sc_attrs.append(f'locked="{"1" if sc.get("locked", True) else "0"}"')
        if sc.get("hidden"):
            sc_attrs.append('hidden="1"')
        sc_attrs.append(f'count="{len(ic_list)}"')
        if sc.get("user"):
            sc_attrs.append(f"user={quoteattr(str(sc['user']))}")
        if sc.get("comment"):
            sc_attrs.append(f"comment={quoteattr(str(sc['comment']))}")
        parts.append(f"<scenario {' '.join(sc_attrs)}>")
        for ic in ic_list:
            ic_attrs: List[str] = [f"r={quoteattr(str(ic['r']))}"]
            if ic.get("deleted"):
                ic_attrs.append('deleted="1"')
            if ic.get("undone"):
                ic_attrs.append('undone="1"')
            val_str = "" if ic.get("val") is None else str(ic.get("val"))
            ic_attrs.append(f"val={quoteattr(val_str)}")

            fmt_code = ic.get("format_code")
            orig_id = ic.get("numFmtId")
            resolved_id: Optional[int] = None
            if fmt_code and fmt_code != "General":
                if fmt_code in code_to_id:
                    resolved_id = code_to_id[fmt_code]
                else:
                    resolved_id = next_custom_id_box[0]
                    next_custom_id_box[0] += 1
                    code_to_id[fmt_code] = resolved_id
                    added_numfmts.append((resolved_id, fmt_code))
            elif orig_id is not None and 0 <= int(orig_id) < 164:
                resolved_id = int(orig_id)
            if resolved_id is not None:
                ic_attrs.append(f'numFmtId="{resolved_id}"')
            parts.append(f"<inputCells {' '.join(ic_attrs)}/>")
        parts.append("</scenario>")
    parts.append("</scenarios>")
    return "".join(parts).encode("utf-8")


def _splice_scenarios_into_sheet_xml(sheet_bytes: bytes, scenarios_bytes: bytes) -> bytes:
    """Replace any existing <scenarios> block and insert scenarios_bytes in ECMA-376 CT_Worksheet order."""
    cleaned = _SCENARIOS_BLOCK_RE.sub(b"", sheet_bytes)
    if not scenarios_bytes:
        return cleaned
    for anchor_re in _PRE_SCENARIO_ANCHORS:
        m = anchor_re.search(cleaned)
        if m:
            pos = m.end()
            return cleaned[:pos] + scenarios_bytes + cleaned[pos:]
    # Fallback: before </worksheet>
    end_idx = cleaned.rfind(b"</worksheet>")
    if end_idx != -1:
        return cleaned[:end_idx] + scenarios_bytes + cleaned[end_idx:]
    return cleaned


def finalize_saved_scenarios_in_zip(
    xlsx_path: Any,
    wb: Any,
    scenarios_by_sheet: Optional[Dict[str, Dict[str, Any]]],
) -> None:
    """Atomically inject lossless, numFmtId-remapped <scenarios> XML into a saved .xlsx/.xlsm ZIP."""
    if not scenarios_by_sheet:
        return
    p = Path(xlsx_path)
    if not p.is_file():
        return

    active_titles = {ws.title for ws in wb.worksheets}
    live_scenarios = {
        title: st
        for title, st in scenarios_by_sheet.items()
        if title in active_titles and st and st.get("scenarios")
    }
    if not live_scenarios:
        return

    with zipfile.ZipFile(p, "r") as zin:
        names = set(zin.namelist())
        styles_bytes = zin.read("xl/styles.xml") if "xl/styles.xml" in names else b""
        id_to_code = _parse_styles_numfmts(styles_bytes)
        # Prefer custom IDs (>=164) on exact match, then built-ins
        code_to_id: Dict[str, int] = {}
        for nid, code in sorted(id_to_code.items(), key=lambda kv: (0 if kv[0] < 164 else 1, kv[0])):
            if code not in code_to_id or nid >= 164:
                code_to_id[code] = nid
        max_existing_id = max((nid for nid in id_to_code if nid >= 164), default=163)
        next_custom_id_box = [max_existing_id + 1]
        added_numfmts: List[Tuple[int, str]] = []

        sheet_paths = _map_sheet_titles_to_zip_parts(zin)
        patched_sheets: Dict[str, bytes] = {}
        for title, st in live_scenarios.items():
            sheet_part = sheet_paths.get(title)
            if not sheet_part or sheet_part not in names:
                continue
            scen_bytes = _build_scenarios_xml_bytes(
                st, code_to_id, next_custom_id_box, added_numfmts
            )
            if scen_bytes:
                patched_sheets[sheet_part] = _splice_scenarios_into_sheet_xml(
                    zin.read(sheet_part), scen_bytes
                )

        if not patched_sheets:
            return

        new_styles_bytes = (
            _append_missing_numfmts_to_styles(styles_bytes, added_numfmts)
            if added_numfmts and styles_bytes
            else None
        )

        tmp_path = p.parent / f".{p.name}.scen.{uuid.uuid4().hex[:8]}.tmp"
        try:
            with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    fname = item.filename
                    if fname in patched_sheets:
                        zout.writestr(item, patched_sheets[fname])
                    elif fname == "xl/styles.xml" and new_styles_bytes is not None:
                        zout.writestr(item, new_styles_bytes)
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


def collect_sheet_scenarios(sheet_state: Optional[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    """Format a sheet's Scenario Manager definitions into a clean, JSON-safe summary dict."""
    if not sheet_state or not sheet_state.get("scenarios"):
        return None
    sc_list = sheet_state["scenarios"]
    cur_idx = sheet_state.get("current")
    show_idx = sheet_state.get("show")
    out_scenarios: List[Dict[str, Any]] = []
    for sc in sc_list:
        cells_dict: Dict[str, Any] = {}
        for ic in sc.get("input_cells") or []:
            cells_dict[ic["r"]] = _parse_typed_scenario_val(ic.get("val", ""))
        item: Dict[str, Any] = {
            "name": sc["name"],
            "cells": cells_dict,
            "locked": bool(sc.get("locked", True)),
            "hidden": bool(sc.get("hidden", False)),
        }
        if sc.get("user"):
            item["user"] = sc["user"]
        if sc.get("comment"):
            item["comment"] = sc["comment"]
        out_scenarios.append(item)

    result: Dict[str, Any] = {
        "scenario_count": len(out_scenarios),
        "scenarios": out_scenarios,
    }
    if cur_idx is not None and 0 <= int(cur_idx) < len(out_scenarios):
        result["current_index"] = int(cur_idx)
        result["current_scenario"] = out_scenarios[int(cur_idx)]["name"]
    if show_idx is not None and 0 <= int(show_idx) < len(out_scenarios):
        result["show_index"] = int(show_idx)
    return result


def apply_scenario_operations(
    ws: Any,
    scenarios_by_sheet: Dict[str, Dict[str, Any]],
    *,
    scenarios_spec: Any = None,
    copy_from: Any = None,
    apply_scenario: Optional[str] = None,
) -> Tuple[int, int, int, Optional[str], List[str]]:
    """Apply Scenario Manager restore, CRUD, and native-Excel-semantics apply_scenario on ws.

    Returns (updated_count, deleted_count, restored_count, applied_name, warnings).
    """
    updated = 0
    deleted = 0
    restored = 0
    applied_name: Optional[str] = None
    warnings: List[str] = []

    title = ws.title
    sheet_state = scenarios_by_sheet.setdefault(
        title,
        {"current": None, "show": None, "sqref": None, "scenarios": []},
    )
    sc_list: List[Dict[str, Any]] = sheet_state.setdefault("scenarios", [])

    def _find_idx(name: str) -> int:
        low = name.strip().lower()
        for idx, existing in enumerate(sc_list):
            if str(existing.get("name", "")).strip().lower() == low:
                return idx
        return -1

    # 1. Cross-file / cross-sheet scenario restore (copy_scenarios_from)
    if copy_from is not None:
        if not isinstance(copy_from, dict):
            raise ValueError(
                "copy_scenarios_from must be a dict like "
                '{"source_file": "/path/to/backup.xlsx", "source_sheet": "Assumptions"}.'
            )
        src_file_raw = copy_from.get("source_file") or copy_from.get("file_path")
        if not src_file_raw:
            raise ValueError("copy_scenarios_from requires 'source_file' (path to backup .xlsx/.xlsm).")
        from utils.config import assert_safe_zip_size

        src_path = resolve_file_path(
            str(src_file_raw),
            must_exist=True,
            extensions=[".xlsx", ".xlsm", ".xltx", ".xltm"],
            for_write=False,
        )
        assert_safe_zip_size(src_path)
        src_map, _ = extract_workbook_scenarios_from_zip(src_path)
        src_sheet_req = str(copy_from.get("source_sheet") or title).strip()
        src_state = src_map.get(src_sheet_req)
        if src_state is None:
            # Case-insensitive & stripped sheet fallback
            low_req = src_sheet_req.lower()
            for k, v in src_map.items():
                if k.strip().lower() == low_req:
                    src_state = v
                    break
        if src_state is None or not src_state.get("scenarios"):
            avail = sorted(src_map.keys())
            raise ValueError(
                f"No Scenario Manager entries found on sheet '{src_sheet_req}' in '{src_path.name}'. "
                f"Sheets with scenarios in source workbook: {avail or 'none'}."
            )
        filter_names = copy_from.get("scenario_names")
        if isinstance(filter_names, str):
            filter_names = [filter_names]
        filter_low = {str(n).strip().lower() for n in filter_names} if filter_names else None
        overwrite = bool(copy_from.get("overwrite", True))

        for src_sc in src_state["scenarios"]:
            if filter_low is not None and src_sc["name"].strip().lower() not in filter_low:
                continue
            cloned = copy.deepcopy(src_sc)
            idx = _find_idx(cloned["name"])
            if idx >= 0:
                if overwrite:
                    sc_list[idx] = cloned
                    restored += 1
            else:
                sc_list.append(cloned)
                restored += 1
        if restored > 0:
            if sheet_state.get("current") is None and src_state.get("current") is not None:
                sheet_state["current"] = src_state["current"]
            if sheet_state.get("show") is None and src_state.get("show") is not None:
                sheet_state["show"] = src_state["show"]
            if not sheet_state.get("sqref") and src_state.get("sqref"):
                sheet_state["sqref"] = src_state["sqref"]

    # 2. Scenario CRUD (scenarios: dict or list of spec dicts)
    if scenarios_spec is not None:
        spec_list: List[Dict[str, Any]] = []
        if isinstance(scenarios_spec, dict):
            # Shorthand: {"Base Scenario": {"E54": 62491, "E60": 41888}}
            for sname, sval in scenarios_spec.items():
                if isinstance(sval, dict) and (
                    "cells" in sval or "delete" in sval or "values" in sval
                ):
                    spec_list.append({"name": str(sname), **sval})
                elif isinstance(sval, dict):
                    spec_list.append({"name": str(sname), "cells": sval})
                else:
                    raise ValueError(
                        f"Invalid scenario shorthand for '{sname}': expected a dict of cell->value mappings."
                    )
        elif isinstance(scenarios_spec, list):
            for entry in scenarios_spec:
                if not isinstance(entry, dict):
                    raise ValueError(
                        "Each item in 'scenarios' must be a dict with 'name' and 'cells' (or 'delete': true)."
                    )
                spec_list.append(entry)
        else:
            raise ValueError(
                "'scenarios' must be a list of scenario dicts or a {scenario_name: {cell: value}} mapping."
            )

        for item in spec_list:
            sname = str(item.get("name") or "").strip()
            if not sname:
                raise ValueError("Each scenario entry requires a non-empty 'name'.")
            idx = _find_idx(sname)
            if item.get("delete"):
                if idx >= 0:
                    sc_list.pop(idx)
                    deleted += 1
                    for ptr_key in ("current", "show"):
                        cur_p = sheet_state.get(ptr_key)
                        if cur_p is not None:
                            cur_i = int(cur_p)
                            if idx < cur_i:
                                sheet_state[ptr_key] = cur_i - 1
                            elif idx == cur_i and sc_list:
                                sheet_state[ptr_key] = min(cur_i, len(sc_list) - 1)
                else:
                    warnings.append(f"Scenario '{sname}' not found on '{title}' for deletion.")
                continue

            cells_raw = item.get("cells", item.get("values"))
            if not isinstance(cells_raw, dict) or not cells_raw:
                if idx >= 0:
                    # Metadata-only update (comment/user/locked/hidden)
                    existing = sc_list[idx]
                    for meta_k in ("comment", "user"):
                        if meta_k in item:
                            existing[meta_k] = item[meta_k]
                    if "locked" in item:
                        existing["locked"] = bool(item["locked"])
                    if "hidden" in item:
                        existing["hidden"] = bool(item["hidden"])
                    updated += 1
                    continue
                raise ValueError(
                    f"Scenario '{sname}' requires a non-empty 'cells' dict like {{\"E54\": 62491, \"E60\": 41888}}."
                )

            existing_ic_by_ref = (
                {ic["r"]: ic for ic in sc_list[idx].get("input_cells", [])}
                if idx >= 0
                else {}
            )
            input_cells: List[Dict[str, Any]] = []
            for raw_ref, raw_val in cells_raw.items():
                clean_ref = validate_cell_ref(str(raw_ref))
                prev_ic = existing_ic_by_ref.get(clean_ref)
                # Preserve existing format_code or capture the target cell's current worksheet number_format
                ws_nf = getattr(ws[clean_ref], "number_format", None)
                fmt_code = (
                    (prev_ic.get("format_code") if prev_ic else None)
                    or (str(ws_nf) if ws_nf and str(ws_nf) != "General" else None)
                )
                input_cells.append(
                    {
                        "r": clean_ref,
                        "val": _value_to_scenario_str(raw_val),
                        "deleted": False,
                        "undone": False,
                        "numFmtId": prev_ic.get("numFmtId") if prev_ic else None,
                        "format_code": fmt_code,
                    }
                )

            new_rec: Dict[str, Any] = {
                "name": sname,
                "locked": bool(item.get("locked", sc_list[idx]["locked"] if idx >= 0 else True)),
                "hidden": bool(item.get("hidden", sc_list[idx]["hidden"] if idx >= 0 else False)),
                "user": item.get("user", sc_list[idx].get("user") if idx >= 0 else None),
                "comment": item.get("comment", sc_list[idx].get("comment") if idx >= 0 else None),
                "input_cells": input_cells,
            }
            if idx >= 0:
                sc_list[idx] = new_rec
            else:
                sc_list.append(new_rec)
            updated += 1

    # 3. Native Excel Scenario Manager 'Show' semantics (apply_scenario)
    if apply_scenario is not None and str(apply_scenario).strip():
        req_name = str(apply_scenario).strip()
        idx = _find_idx(req_name)
        if idx < 0:
            avail = [s["name"] for s in sc_list]
            raise ValueError(
                f"Scenario '{req_name}' not found on worksheet '{title}'. "
                f"Available scenarios: {avail or 'none'}."
            )
        target_sc = sc_list[idx]
        for ic in target_sc.get("input_cells") or []:
            if ic.get("deleted"):
                continue
            ref = validate_cell_ref(str(ic["r"]))
            typed_val = _parse_typed_scenario_val(ic.get("val", ""))
            if isinstance(typed_val, str) and typed_val.startswith("="):
                typed_val = sanitize_excel_formula_quotes(typed_val)
            ws[ref].value = typed_val
            fmt_code = ic.get("format_code")
            if fmt_code and fmt_code != "General":
                ws[ref].number_format = fmt_code
        sheet_state["current"] = idx
        sheet_state["show"] = idx
        applied_name = target_sc["name"]

    # Clean up empty sheet entry so saves omit empty <scenarios/>
    if not sc_list:
        scenarios_by_sheet.pop(title, None)
    else:
        if sheet_state.get("current") is None:
            sheet_state["current"] = 0
        else:
            sheet_state["current"] = max(0, min(int(sheet_state["current"]), len(sc_list) - 1))
        if sheet_state.get("show") is None:
            sheet_state["show"] = sheet_state["current"]
        else:
            sheet_state["show"] = max(0, min(int(sheet_state["show"]), len(sc_list) - 1))

    return updated, deleted, restored, applied_name, warnings
