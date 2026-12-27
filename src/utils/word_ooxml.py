"""ISO/IEC 29500-1 OOXML helpers for Word references, bookmarks, bibliographies, and static layout audits.

Pure XML/OPC utilities imported by WordController. Never writes to stdout.
"""

from __future__ import annotations

import copy
import re
import uuid
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

from docx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from utils.ooxml_preserve import parse_xml_safe

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
BIB_NS = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
DS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/customXml"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX_NS = "http://schemas.microsoft.com/office/drawing/2014/chartex"

# Standard Microsoft Word bibliography style presets (StyleName -> SelectedStyle XSL)
BIBLIOGRAPHY_STYLE_MAP: Dict[str, Tuple[str, str]] = {
    "apa": ("APA", r"\APASixthEditionOfficeOnline.xsl"),
    "mla": ("MLA", r"\MLASeventhEditionOfficeOnline.xsl"),
    "chicago": ("Chicago", r"\CHICAGO.XSL"),
    "ieee": ("IEEE", r"\IEEE2006OfficeOnline.xsl"),
    "harvard": ("Harvard - Anglia", r"\HarvardAnglia2008OfficeOnline.xsl"),
    "turabian": ("Turabian", r"\TURABIAN.XSL"),
    "iso690": ("ISO 690 - Numerical Reference", r"\ISO690Nmerical.XSL"),
}

VALID_SOURCE_TYPES: Set[str] = {
    "Book",
    "BookSection",
    "JournalArticle",
    "ArticleInAPeriodical",
    "ConferenceProceedings",
    "Report",
    "InternetSite",
    "DocumentFromInternetSite",
    "ElectronicSource",
    "Art",
    "SoundRecording",
    "Performance",
    "Film",
    "Interview",
    "Patent",
    "Case",
    "Misc",
}

_SOURCE_TYPE_ALIASES: Dict[str, str] = {
    "book": "Book",
    "book_section": "BookSection",
    "booksection": "BookSection",
    "chapter": "BookSection",
    "journal": "JournalArticle",
    "journal_article": "JournalArticle",
    "journalarticle": "JournalArticle",
    "article": "ArticleInAPeriodical",
    "periodical": "ArticleInAPeriodical",
    "conference": "ConferenceProceedings",
    "conference_proceedings": "ConferenceProceedings",
    "report": "Report",
    "whitepaper": "Report",
    "website": "InternetSite",
    "web": "InternetSite",
    "internetsite": "InternetSite",
    "web_document": "DocumentFromInternetSite",
    "documentfrominternetsite": "DocumentFromInternetSite",
    "electronic": "ElectronicSource",
    "patent": "Patent",
    "case": "Case",
    "interview": "Interview",
    "misc": "Misc",
}


# ------------------------------------------------------------------
# Bookmarks (ISO/IEC 29500-1 §17.13.6)
# ------------------------------------------------------------------


def existing_bookmark_names(doc) -> Set[str]:
    """Return all w:bookmarkStart/@w:name values currently in the document body."""
    names: Set[str] = set()
    for bm in doc.element.body.findall(f".//{qn('w:bookmarkStart')}"):
        nm = bm.get(qn("w:name"))
        if nm:
            names.add(nm)
    return names


def next_bookmark_id(doc) -> int:
    """Return the next globally unique non-negative integer bookmark ID in doc."""
    max_id = -1
    for bm in doc.element.body.findall(f".//{qn('w:bookmarkStart')}"):
        raw = bm.get(qn("w:id"))
        if raw and raw.lstrip("-").isdigit():
            max_id = max(max_id, int(raw))
    return max_id + 1


def sanitize_bookmark_name(
    raw_name: str,
    existing: Set[str],
    prefix: str = "_Ref_",
    *,
    max_len: int = 40,
) -> str:
    """Normalize a string into a valid, unique Word bookmark name (ASCII, 1..max_len chars, preserving leading '_')."""
    eff_max = max(8, min(40, int(max_len)))
    cleaned = re.sub(r"[^A-Za-z0-9_]+", "_", str(raw_name or "").strip()).rstrip("_")
    if not cleaned or cleaned.strip("_") == "":
        cleaned = f"{prefix}{uuid.uuid4().hex[:8]}"
    elif not re.match(r"^[A-Za-z_]", cleaned):
        cleaned = f"{prefix}{cleaned}"
    base = cleaned[:eff_max]
    candidate = base
    n = 2
    while candidate in existing:
        suffix = f"_{n}"
        candidate = f"{base[: eff_max - len(suffix)]}{suffix}"
        n += 1
    return candidate


def _p_insert_index_after_ppr(p_el) -> int:
    """Return the valid insertion index right after <w:pPr> inside a <w:p> element."""
    if len(p_el) > 0 and p_el[0].tag == qn("w:pPr"):
        return 1
    return 0


def wrap_paragraph_with_bookmark(
    doc,
    para,
    bookmark_name: Optional[str] = None,
    *,
    prefix: str = "_Ref_",
    label_end_child_index: Optional[int] = None,
) -> str:
    """Wrap a paragraph's runs in a Word bookmark and return the assigned bookmark name.

    When `label_end_child_index` is given (for captions: exclusive index in `para._p` right after
    the SEQ field's end run), also wraps the label + number prefix in `<bookmark_name>_lbl` so
    `REF <bookmark_name>_lbl \\h` resolves natively to "Figure 1" / "Table 1".
    """
    existing = existing_bookmark_names(doc)
    # Keep 4 chars headroom for paired `_lbl` bookmark on captions
    max_base = 36 if label_end_child_index is not None else 40
    if bookmark_name and str(bookmark_name).strip():
        raw_base = re.sub(r"[^A-Za-z0-9_]+", "_", str(bookmark_name).strip()).rstrip("_")
        if not raw_base or raw_base.strip("_") == "" or not re.match(r"^[A-Za-z_]", raw_base):
            raw_base = f"{prefix}{raw_base}" if raw_base.strip("_") else f"{prefix}{uuid.uuid4().hex[:8]}"
        bm_name = sanitize_bookmark_name(raw_base, existing, prefix=prefix, max_len=max_base)
    else:
        slug_src = (para.text or "").strip()[:24]
        slug = re.sub(r"[^A-Za-z0-9]+", "_", slug_src).strip("_").lower()
        seed = f"{prefix}{slug}" if slug else f"{prefix}{uuid.uuid4().hex[:8]}"
        bm_name = sanitize_bookmark_name(seed, existing, prefix=prefix, max_len=max_base)

    p_el = para._p
    start_idx = _p_insert_index_after_ppr(p_el)

    bm_id = next_bookmark_id(doc)
    bm_start = OxmlElement("w:bookmarkStart")
    bm_start.set(qn("w:id"), str(bm_id))
    bm_start.set(qn("w:name"), bm_name)

    bm_end = OxmlElement("w:bookmarkEnd")
    bm_end.set(qn("w:id"), str(bm_id))

    p_el.insert(start_idx, bm_start)
    p_el.append(bm_end)

    if label_end_child_index is not None:
        lbl_name = f"{bm_name}_lbl"
        if lbl_name not in existing:
            lbl_id = bm_id + 1
            lbl_start = OxmlElement("w:bookmarkStart")
            lbl_start.set(qn("w:id"), str(lbl_id))
            lbl_start.set(qn("w:name"), lbl_name)

            lbl_end = OxmlElement("w:bookmarkEnd")
            lbl_end.set(qn("w:id"), str(lbl_id))

            # Shift accounts for bm_start just inserted at start_idx
            adj_end = min(len(p_el) - 1, label_end_child_index + 1)
            p_el.insert(start_idx + 1, lbl_start)
            p_el.insert(adj_end + 1, lbl_end)

    return bm_name


def get_paragraph_bookmark_name(para) -> Optional[str]:
    """Return the first non-internal bookmark name on a paragraph (preferring non-_lbl primary)."""
    names: List[str] = []
    for bm in para._p.findall(qn("w:bookmarkStart")):
        nm = bm.get(qn("w:name"))
        if nm and not nm.startswith("_GoBack"):
            names.append(nm)
    for nm in names:
        if not nm.endswith("_lbl"):
            return nm
    return names[0] if names else None


def find_bookmark_text(doc, bookmark_name: str) -> Optional[str]:
    """Return plain text inside the paragraph owning `bookmark_name` (used for field placeholders)."""
    for para in doc.paragraphs:
        bms = para._p.findall(qn("w:bookmarkStart"))
        target_id = None
        for bm in bms:
            if bm.get(qn("w:name")) == bookmark_name:
                target_id = bm.get(qn("w:id"))
                break
        if target_id is None:
            continue
        # Collect text between bookmarkStart and bookmarkEnd
        inside = False
        chunks: List[str] = []
        for child in para._p:
            if child.tag == qn("w:bookmarkStart") and child.get(qn("w:id")) == target_id:
                inside = True
                continue
            if child.tag == qn("w:bookmarkEnd") and child.get(qn("w:id")) == target_id:
                break
            if inside:
                for t in child.findall(f".//{qn('w:t')}"):
                    if t.text:
                        chunks.append(t.text)
        txt = "".join(chunks).strip()
        return txt or (para.text or "").strip()
    return None


def find_or_bookmark_target(
    doc,
    *,
    target_bookmark: Optional[str] = None,
    target_text: Optional[str] = None,
    ref_format: str = "label_and_number",
) -> Tuple[str, str]:
    """Resolve `(effective_bookmark_name, placeholder_text)` for a cross-reference.

    If `target_bookmark` is provided, verifies it exists and switches to `<bm>_lbl` when
    `ref_format == 'label_and_number'` and that paired bookmark exists.
    If `target_text` is provided, matches headings and caption paragraphs (then body paragraphs)
    and creates a bookmark on the matched paragraph if one does not exist yet.
    """
    existing = existing_bookmark_names(doc)
    fmt = str(ref_format or "label_and_number").strip().lower()

    if target_bookmark and str(target_bookmark).strip():
        bm = str(target_bookmark).strip()
        if bm not in existing:
            raise ValueError(
                f"Bookmark '{bm}' not found in document. Available bookmarks: {sorted(existing)[:12]}"
            )
        eff_bm = f"{bm}_lbl" if (fmt == "label_and_number" and f"{bm}_lbl" in existing) else bm
        placeholder = find_bookmark_text(doc, eff_bm) or bm
        return eff_bm, placeholder

    if not target_text or not str(target_text).strip():
        raise ValueError("Provide either target_bookmark or target_text for kind='cross_reference'.")

    needle = str(target_text).strip().lower()
    # Priority 1: headings and captions; Priority 2: any paragraph containing needle
    matched_para = None
    is_caption = False
    for para in doc.paragraphs:
        st_name = (para.style.name if para.style else "") or ""
        p_txt = (para.text or "").strip()
        if not p_txt:
            continue
        if (st_name.startswith("Heading") or st_name == "Caption") and needle in p_txt.lower():
            matched_para = para
            is_caption = st_name == "Caption"
            break
    if matched_para is None:
        for para in doc.paragraphs:
            p_txt = (para.text or "").strip()
            if p_txt and needle in p_txt.lower():
                matched_para = para
                is_caption = ((para.style.name if para.style else "") == "Caption")
                break
    if matched_para is None:
        raise ValueError(f"target_text '{target_text}' did not match any heading, caption, or paragraph.")

    bm = get_paragraph_bookmark_name(matched_para)
    if not bm:
        label_end_idx = None
        if is_caption:
            # Find the end of the SEQ field inside the caption paragraph
            for idx, child in enumerate(matched_para._p):
                fc = child.find(qn("w:fldChar"))
                if fc is not None and fc.get(qn("w:fldCharType")) == "end":
                    label_end_idx = idx + 1
                    break
        bm = wrap_paragraph_with_bookmark(
            doc, matched_para, prefix="_Ref_", label_end_child_index=label_end_idx
        )
        existing = existing_bookmark_names(doc)

    eff_bm = f"{bm}_lbl" if (fmt == "label_and_number" and f"{bm}_lbl" in existing) else bm
    placeholder = find_bookmark_text(doc, eff_bm) or (matched_para.text or "").strip()
    return eff_bm, placeholder


# ------------------------------------------------------------------
# Complex Field & Inline Anchoring Helpers (ISO/IEC 29500-1 §17.16)
# ------------------------------------------------------------------


def make_field_runs(instr: str, placeholder: str = "", *, dirty: bool = True) -> List[etree._Element]:
    """Create the list of <w:r> elements representing an OOXML complex field."""
    runs: List[etree._Element] = []

    r_begin = OxmlElement("w:r")
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    if dirty:
        fld_begin.set(qn("w:dirty"), "true")
    r_begin.append(fld_begin)
    runs.append(r_begin)

    r_instr = OxmlElement("w:r")
    instr_el = OxmlElement("w:instrText")
    instr_el.set(f"{{{XML_NS}}}space", "preserve")
    instr_el.text = instr
    r_instr.append(instr_el)
    runs.append(r_instr)

    r_sep = OxmlElement("w:r")
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep.append(fld_sep)
    runs.append(r_sep)

    if placeholder:
        r_ph = OxmlElement("w:r")
        t_el = OxmlElement("w:t")
        if placeholder.startswith(" ") or placeholder.endswith(" ") or "  " in placeholder:
            t_el.set(f"{{{XML_NS}}}space", "preserve")
        t_el.text = placeholder
        r_ph.append(t_el)
        runs.append(r_ph)

    r_end = OxmlElement("w:r")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end.append(fld_end)
    runs.append(r_end)

    return runs


def insert_field_in_paragraph(
    para,
    instr: str,
    placeholder: str = "",
    *,
    match_text: Optional[str] = None,
    replace_match: bool = False,
    dirty: bool = True,
) -> None:
    """Insert a complex OOXML field at the end of `para`, right after `match_text`, or replacing `match_text`."""
    field_runs = make_field_runs(instr, placeholder=placeholder, dirty=dirty)
    p_el = para._p

    if not match_text:
        for fr in field_runs:
            p_el.append(fr)
        return

    runs = [child for child in p_el if child.tag == qn("w:r")]
    run_spans: List[Tuple[Any, int, int, str]] = []
    cursor = 0
    for r_el in runs:
        r_txt = "".join(t.text or "" for t in r_el.findall(qn("w:t")))
        run_spans.append((r_el, cursor, cursor + len(r_txt), r_txt))
        cursor += len(r_txt)

    full_text = "".join(s[3] for s in run_spans)
    idx = full_text.find(match_text)
    if idx < 0:
        raise ValueError(f"match_text '{match_text}' not found in target paragraph.")

    start_pos = idx
    end_pos = idx + len(match_text)

    if replace_match:
        # Handle single-run or multi-run match replacement while preserving run properties
        first_r_el = None
        first_rpr = None
        to_remove: List[Any] = []
        prefix_text = ""
        suffix_text = ""
        suffix_rpr = None

        for r_el, r_start, r_end, r_txt in run_spans:
            if r_end <= start_pos or r_start >= end_pos:
                continue
            if first_r_el is None:
                first_r_el = r_el
                orig_rpr = r_el.find(qn("w:rPr"))
                first_rpr = copy.deepcopy(orig_rpr) if orig_rpr is not None else None
                if start_pos > r_start:
                    prefix_text = r_txt[: start_pos - r_start]
            if end_pos < r_end:
                suffix_text = r_txt[end_pos - r_start :]
                orig_rpr = r_el.find(qn("w:rPr"))
                suffix_rpr = copy.deepcopy(orig_rpr) if orig_rpr is not None else None
            to_remove.append(r_el)

        if first_r_el is not None:
            insert_at = list(p_el).index(first_r_el)
            for rem in to_remove:
                p_el.remove(rem)

            nodes_to_insert: List[Any] = []
            if prefix_text:
                pre_r = OxmlElement("w:r")
                if first_rpr is not None:
                    pre_r.append(copy.deepcopy(first_rpr))
                t_pre = OxmlElement("w:t")
                if prefix_text.startswith(" ") or prefix_text.endswith(" "):
                    t_pre.set(f"{{{XML_NS}}}space", "preserve")
                t_pre.text = prefix_text
                pre_r.append(t_pre)
                nodes_to_insert.append(pre_r)

            for fr in field_runs:
                if first_rpr is not None and fr.find(qn("w:t")) is not None:
                    fr.insert(0, copy.deepcopy(first_rpr))
                nodes_to_insert.append(fr)

            if suffix_text:
                suf_r = OxmlElement("w:r")
                if suffix_rpr is not None:
                    suf_r.append(copy.deepcopy(suffix_rpr))
                t_suf = OxmlElement("w:t")
                if suffix_text.startswith(" ") or suffix_text.endswith(" "):
                    t_suf.set(f"{{{XML_NS}}}space", "preserve")
                t_suf.text = suffix_text
                suf_r.append(t_suf)
                nodes_to_insert.append(suf_r)

            for offset, node in enumerate(nodes_to_insert):
                p_el.insert(insert_at + offset, node)
            return

    # Insert right after match_text
    for r_el, r_start, r_end, r_txt in run_spans:
        if r_start < end_pos <= r_end:
            split_offset = end_pos - r_start
            p_idx = list(p_el).index(r_el)
            orig_rpr = r_el.find(qn("w:rPr"))
            for fr in field_runs:
                if orig_rpr is not None and fr.find(qn("w:t")) is not None:
                    fr.insert(0, copy.deepcopy(orig_rpr))

            if split_offset < len(r_txt):
                before_txt = r_txt[:split_offset]
                after_txt = r_txt[split_offset:]
                for t_node in list(r_el.findall(qn("w:t"))):
                    r_el.remove(t_node)
                t_before = OxmlElement("w:t")
                if before_txt.startswith(" ") or before_txt.endswith(" "):
                    t_before.set(f"{{{XML_NS}}}space", "preserve")
                t_before.text = before_txt
                r_el.append(t_before)

                tail_run = OxmlElement("w:r")
                if orig_rpr is not None:
                    tail_run.append(copy.deepcopy(orig_rpr))
                t_after = OxmlElement("w:t")
                if after_txt.startswith(" ") or after_txt.endswith(" "):
                    t_after.set(f"{{{XML_NS}}}space", "preserve")
                t_after.text = after_txt
                tail_run.append(t_after)

                for offset, fr in enumerate(field_runs):
                    p_el.insert(p_idx + 1 + offset, fr)
                p_el.insert(p_idx + 1 + len(field_runs), tail_run)
            else:
                for offset, fr in enumerate(field_runs):
                    p_el.insert(p_idx + 1 + offset, fr)
            return

    for fr in field_runs:
        p_el.append(fr)


# ------------------------------------------------------------------
# Native Word <w:sdt> Builder & Body Insertion (ISO/IEC 29500-1 §17.5.2.30)
# ------------------------------------------------------------------


def _next_sdt_id(doc) -> int:
    """Return a positive 32-bit integer ID unused by existing <w:sdt> controls."""
    used: Set[int] = set()
    for el in doc.element.body.findall(f".//{qn('w:sdtPr')}/{qn('w:id')}"):
        v = el.get(qn("w:val"))
        if v and v.lstrip("-").isdigit():
            used.add(int(v))
    candidate = 1000001
    while candidate in used:
        candidate += 1
    return candidate


def insert_block_element_at(doc, element, paragraph_index: Optional[int] = None) -> int:
    """Insert a block-level element (<w:sdt>, <w:p>, <w:tbl>) into document body.

    When `paragraph_index` is None, appends right before trailing `<w:sectPr>` (standard Word body order).
    When `paragraph_index` is an integer, inserts before `doc.paragraphs[paragraph_index]`.
    """
    body = doc.element.body
    if paragraph_index is not None:
        paras = doc.paragraphs
        n = len(paras)
        if n == 0:
            paragraph_index = None
        else:
            idx = n + paragraph_index if paragraph_index < 0 else paragraph_index
            if idx < 0 or idx >= n:
                raise IndexError(f"paragraph_index {paragraph_index} out of range (0..{n - 1})")
            anchor_p = paras[idx]._p
            anchor_p.addprevious(element)
            return idx

    sect_pr = body.find(qn("w:sectPr"))
    if sect_pr is not None:
        sect_pr.addprevious(element)
    else:
        body.append(element)
    return max(0, len(doc.paragraphs) - 1)


def build_reference_sdt(
    doc,
    *,
    title: Optional[str],
    instr: str,
    placeholder: str,
    gallery: str = "Table of Contents",
    heading_color: str = "1F4E79",
    heading_size_pt: float = 14.0,
) -> etree._Element:
    """Build a native Word <w:sdt> block (Automatic TOC / Table of Figures / Bibliography)."""
    sdt = OxmlElement("w:sdt")

    # 1. <w:sdtPr>
    sdt_pr = etree.SubElement(sdt, qn("w:sdtPr"))
    sdt_id = etree.SubElement(sdt_pr, qn("w:id"))
    sdt_id.set(qn("w:val"), str(_next_sdt_id(doc)))
    doc_part_obj = etree.SubElement(sdt_pr, qn("w:docPartObj"))
    dp_gallery = etree.SubElement(doc_part_obj, qn("w:docPartGallery"))
    dp_gallery.set(qn("w:val"), gallery)
    etree.SubElement(doc_part_obj, qn("w:docPartUnique"))

    # 2. <w:sdtEndPr/>
    etree.SubElement(sdt, qn("w:sdtEndPr"))

    # 3. <w:sdtContent>
    sdt_content = etree.SubElement(sdt, qn("w:sdtContent"))

    if title:
        hp = etree.SubElement(sdt_content, qn("w:p"))
        hp_pr = etree.SubElement(hp, qn("w:pPr"))
        # Apply TOCHeading style if present in document styles, else direct formatting
        existing_styles = {
            st.get(qn("w:styleId")) for st in doc.styles.element.findall(qn("w:style"))
        }
        if gallery == "Table of Contents" and "TOCHeading" in existing_styles:
            ps = etree.SubElement(hp_pr, qn("w:pStyle"))
            ps.set(qn("w:val"), "TOCHeading")
        elif gallery == "Bibliographies" and "Bibliography" in existing_styles:
            ps = etree.SubElement(hp_pr, qn("w:pStyle"))
            ps.set(qn("w:val"), "Bibliography")
        etree.SubElement(hp_pr, qn("w:keepNext"))
        sp = etree.SubElement(hp_pr, qn("w:spacing"))
        sp.set(qn("w:before"), "120")
        sp.set(qn("w:after"), "120")

        hr = etree.SubElement(hp, qn("w:r"))
        hr_pr = etree.SubElement(hr, qn("w:rPr"))
        etree.SubElement(hr_pr, qn("w:b"))
        h_clr = etree.SubElement(hr_pr, qn("w:color"))
        h_clr.set(qn("w:val"), heading_color.lstrip("#").upper())
        half_pt = str(int(round(heading_size_pt * 2)))
        h_sz = etree.SubElement(hr_pr, qn("w:sz"))
        h_sz.set(qn("w:val"), half_pt)
        h_szcs = etree.SubElement(hr_pr, qn("w:szCs"))
        h_szcs.set(qn("w:val"), half_pt)
        ht = etree.SubElement(hr, qn("w:t"))
        ht.text = str(title)

    fp = etree.SubElement(sdt_content, qn("w:p"))
    for fr in make_field_runs(instr, placeholder=placeholder, dirty=True):
        fp.append(fr)

    return sdt


# ------------------------------------------------------------------
# Native OOXML Bibliography Store (ISO/IEC 29500-1 §22.6)
# ------------------------------------------------------------------


def _parse_author_entry(author: Any) -> Tuple[str, str, str]:
    """Return `(last, first, middle)` for a string ('Last, First' or 'First Last') or dict."""
    if isinstance(author, dict):
        return (
            str(author.get("last") or author.get("Last") or "").strip(),
            str(author.get("first") or author.get("First") or "").strip(),
            str(author.get("middle") or author.get("Middle") or "").strip(),
        )
    raw = str(author or "").strip()
    if "," in raw:
        parts = [p.strip() for p in raw.split(",", 1)]
        first_parts = parts[1].split() if len(parts) > 1 and parts[1] else []
        first = first_parts[0] if first_parts else ""
        middle = " ".join(first_parts[1:]) if len(first_parts) > 1 else ""
        return parts[0], first, middle
    tokens = raw.split()
    if not tokens:
        return ("", "", "")
    if len(tokens) == 1:
        return (tokens[0], "", "")
    return (tokens[-1], tokens[0], " ".join(tokens[1:-1]))


def _normalize_source_type(raw: Optional[str]) -> str:
    if not raw:
        return "Book"
    s = str(raw).strip()
    if s in VALID_SOURCE_TYPES:
        return s
    return _SOURCE_TYPE_ALIASES.get(s.lower().replace("-", "_").replace(" ", "_"), "Misc")


def _get_or_create_bibliography_part(doc):
    """Locate or create customXml/itemN.xml (+ itemPropsN.xml) for Word b:Sources."""
    pkg = doc.part.package

    # 1. Look for existing customXml part with b:Sources root
    for rel in doc.part.rels.values():
        if rel.reltype == RELATIONSHIP_TYPE.CUSTOM_XML:
            part = rel.target_part
            try:
                root = parse_xml_safe(part.blob)
                if root.tag == f"{{{BIB_NS}}}Sources":
                    return part, root
            except Exception:
                continue

    # 2. Pick next unused /customXml/itemN.xml index
    existing_uris = {str(p.partname).lower() for p in pkg.iter_parts()}
    n = 1
    while f"/customxml/item{n}.xml" in existing_uris or f"/customxml/itemprops{n}.xml" in existing_uris:
        n += 1

    style_name, selected_style = BIBLIOGRAPHY_STYLE_MAP["apa"]
    root = etree.Element(
        f"{{{BIB_NS}}}Sources",
        nsmap={"b": BIB_NS, None: BIB_NS},
    )
    root.set("SelectedStyle", selected_style)
    root.set("StyleName", style_name)
    root.set("Version", "6")

    bib_blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=False)
    bib_part = Part(
        PackURI(f"/customXml/item{n}.xml"),
        CONTENT_TYPE.XML,
        blob=bib_blob,
        package=pkg,
    )

    # Mandatory customXml/itemPropsN.xml declaring the OOXML bibliography schema URI
    props_root = etree.Element(
        f"{{{DS_NS}}}datastoreItem",
        nsmap={"ds": DS_NS},
    )
    props_root.set(f"{{{DS_NS}}}itemID", f"{{{str(uuid.uuid4()).upper()}}}")
    schema_refs = etree.SubElement(props_root, f"{{{DS_NS}}}schemaRefs")
    schema_ref = etree.SubElement(schema_refs, f"{{{DS_NS}}}schemaRef")
    schema_ref.set(f"{{{DS_NS}}}uri", BIB_NS)
    props_blob = etree.tostring(props_root, xml_declaration=True, encoding="UTF-8", standalone=False)

    props_part = Part(
        PackURI(f"/customXml/itemProps{n}.xml"),
        CONTENT_TYPE.OFC_CUSTOM_XML_PROPERTIES,
        blob=props_blob,
        package=pkg,
    )
    bib_part.relate_to(props_part, RELATIONSHIP_TYPE.CUSTOM_XML_PROPS)
    doc.part.relate_to(bib_part, RELATIONSHIP_TYPE.CUSTOM_XML)
    return bib_part, root


def upsert_bibliography_sources(
    doc,
    sources: Sequence[Dict[str, Any]],
    *,
    style: Optional[str] = None,
) -> List[str]:
    """Upsert ISO/IEC 29500-1 bibliography sources into customXml b:Sources, deduplicated by tag."""
    bib_part, root = _get_or_create_bibliography_part(doc)

    if style and str(style).strip():
        st_key = str(style).strip().lower().replace(" ", "").replace("-", "")
        if st_key in BIBLIOGRAPHY_STYLE_MAP:
            st_name, st_xsl = BIBLIOGRAPHY_STYLE_MAP[st_key]
            root.set("StyleName", st_name)
            root.set("SelectedStyle", st_xsl)
        else:
            root.set("StyleName", str(style).strip())

    # Index existing <b:Source> nodes by <b:Tag>
    by_tag: Dict[str, etree._Element] = {}
    for src_el in root.findall(f"{{{BIB_NS}}}Source"):
        t_el = src_el.find(f"{{{BIB_NS}}}Tag")
        if t_el is not None and t_el.text:
            by_tag[t_el.text.strip()] = src_el

    registered_tags: List[str] = []
    for raw_src in sources:
        if not isinstance(raw_src, dict):
            raise ValueError("Each bibliography source must be a dict with at least 'tag' and 'title'.")
        tag = str(raw_src.get("tag") or raw_src.get("Tag") or "").strip()
        if not tag:
            raise ValueError("Each bibliography source requires a non-empty 'tag' (e.g. 'Smith2025').")
        safe_tag = re.sub(r"\s+", "_", tag)

        # Replace existing node if tag already exists
        if safe_tag in by_tag:
            root.remove(by_tag[safe_tag])

        src_el = etree.SubElement(root, f"{{{BIB_NS}}}Source")

        def _add_field(el_name: str, val: Any) -> None:
            if val is None or str(val).strip() == "":
                return
            child = etree.SubElement(src_el, f"{{{BIB_NS}}}{el_name}")
            child.text = str(val).strip()

        _add_field("Tag", safe_tag)
        _add_field("SourceType", _normalize_source_type(raw_src.get("source_type") or raw_src.get("type")))
        guid_val = raw_src.get("guid") or f"{{{str(uuid.uuid4()).upper()}}}"
        _add_field("Guid", guid_val)

        # Authors or corporate author
        authors = raw_src.get("authors")
        if authors is None and raw_src.get("author"):
            authors = [raw_src["author"]]
        corp_author = raw_src.get("corporate_author") or raw_src.get("organization")
        if authors or corp_author:
            outer_auth = etree.SubElement(src_el, f"{{{BIB_NS}}}Author")
            inner_auth = etree.SubElement(outer_auth, f"{{{BIB_NS}}}Author")
            if corp_author and not authors:
                corp_el = etree.SubElement(inner_auth, f"{{{BIB_NS}}}Corporate")
                corp_el.text = str(corp_author).strip()
            else:
                name_list = etree.SubElement(inner_auth, f"{{{BIB_NS}}}NameList")
                auth_items = [authors] if isinstance(authors, (str, dict)) else list(authors or [])
                for item in auth_items:
                    last, first, middle = _parse_author_entry(item)
                    if not (last or first):
                        continue
                    person = etree.SubElement(name_list, f"{{{BIB_NS}}}Person")
                    if last:
                        l_el = etree.SubElement(person, f"{{{BIB_NS}}}Last")
                        l_el.text = last
                    if first:
                        f_el = etree.SubElement(person, f"{{{BIB_NS}}}First")
                        f_el.text = first
                    if middle:
                        m_el = etree.SubElement(person, f"{{{BIB_NS}}}Middle")
                        m_el.text = middle

        _add_field("Title", raw_src.get("title"))
        _add_field("Year", raw_src.get("year"))
        _add_field("City", raw_src.get("city"))
        _add_field("Publisher", raw_src.get("publisher"))
        _add_field("JournalName", raw_src.get("journal") or raw_src.get("journal_name"))
        _add_field("Volume", raw_src.get("volume"))
        _add_field("Issue", raw_src.get("issue"))
        _add_field("Pages", raw_src.get("pages"))
        _add_field("Edition", raw_src.get("edition"))
        _add_field("StandardNumber", raw_src.get("isbn") or raw_src.get("doi"))
        _add_field("URL", raw_src.get("url"))
        if raw_src.get("accessed"):
            acc = str(raw_src["accessed"]).strip()
            m = re.match(r"^(\d{4})(?:[-/](\d{1,2})(?:[-/](\d{1,2}))?)?$", acc)
            if m:
                _add_field("YearAccessed", m.group(1))
                if m.group(2):
                    _add_field("MonthAccessed", str(int(m.group(2))))
                if m.group(3):
                    _add_field("DayAccessed", str(int(m.group(3))))

        by_tag[safe_tag] = src_el
        registered_tags.append(safe_tag)

    bib_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=False)
    return registered_tags


def format_citation_placeholder(
    doc,
    tag: str,
    *,
    pages: Optional[str] = None,
    suppress_author: bool = False,
    suppress_year: bool = False,
) -> str:
    """Build a readable fallback placeholder like '(Smith, 2025, p. 42)' from b:Sources."""
    author_label = tag
    year_label = ""
    for rel in doc.part.rels.values():
        if rel.reltype == RELATIONSHIP_TYPE.CUSTOM_XML:
            try:
                root = parse_xml_safe(rel.target_part.blob)
                if root.tag != f"{{{BIB_NS}}}Sources":
                    continue
                for src_el in root.findall(f"{{{BIB_NS}}}Source"):
                    t_el = src_el.find(f"{{{BIB_NS}}}Tag")
                    if t_el is None or (t_el.text or "").strip() != tag:
                        continue
                    y_el = src_el.find(f"{{{BIB_NS}}}Year")
                    if y_el is not None and y_el.text:
                        year_label = y_el.text.strip()
                    corp = src_el.find(f".//{{{BIB_NS}}}Corporate")
                    if corp is not None and corp.text:
                        author_label = corp.text.strip()
                    else:
                        lasts = [
                            el.text.strip()
                            for el in src_el.findall(f".//{{{BIB_NS}}}Person/{{{BIB_NS}}}Last")
                            if el.text and el.text.strip()
                        ]
                        if len(lasts) == 1:
                            author_label = lasts[0]
                        elif len(lasts) == 2:
                            author_label = f"{lasts[0]} & {lasts[1]}"
                        elif len(lasts) > 2:
                            author_label = f"{lasts[0]} et al."
                    break
            except Exception:
                continue

    parts: List[str] = []
    if not suppress_author and author_label:
        parts.append(author_label)
    if not suppress_year and year_label:
        parts.append(year_label)
    if pages:
        parts.append(f"p. {pages}")
    return f"({', '.join(parts)})" if parts else f"({tag})"


# ------------------------------------------------------------------
# Static OOXML Layout & Chart-Axis Auditor (for word_audit_layout)
# ------------------------------------------------------------------


def audit_docx_static(docx_path: Path) -> Dict[str, Any]:
    """Inspect a saved .docx zip for chart axes, consecutive/trailing page breaks, and table/heading guards."""
    chart_axes: List[Dict[str, Any]] = []
    structural_warnings: List[Dict[str, Any]] = []
    safe_parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())

        # Collect paragraph styles that already inherit <w:keepNext/> in word/styles.xml
        keep_next_styles: Set[str] = set()
        if "word/styles.xml" in names:
            try:
                styles_root = etree.fromstring(zf.read("word/styles.xml"), parser=safe_parser)
                for st_el in styles_root.findall(f"{{{W_NS}}}style"):
                    st_id = st_el.get(f"{{{W_NS}}}styleId")
                    st_ppr = st_el.find(f"{{{W_NS}}}pPr")
                    if st_id and st_ppr is not None:
                        kn = st_ppr.find(f"{{{W_NS}}}keepNext")
                        if kn is not None and kn.get(f"{{{W_NS}}}val") not in ("0", "false"):
                            keep_next_styles.add(st_id)
            except (etree.XMLSyntaxError, KeyError):
                keep_next_styles.clear()

        # 1. Inspect embedded charts for axis configuration (primary vs secondary valAx)
        chart_files = sorted(
            n for n in names if n.startswith("word/charts/") and n.endswith(".xml")
        )
        for c_file in chart_files:
            try:
                c_root = etree.fromstring(zf.read(c_file), parser=safe_parser)
            except Exception as exc:
                chart_axes.append({"part": c_file, "error": str(exc)})
                continue

            plot_area = c_root.find(f".//{{{C_NS}}}plotArea")
            if plot_area is not None:
                chart_types: List[str] = []
                series_count = 0
                for child in plot_area:
                    local = etree.QName(child).localname
                    if local.endswith("Chart"):
                        chart_types.append(local)
                        series_count += len(child.findall(f"{{{C_NS}}}ser"))
                val_axes: List[Dict[str, Any]] = []
                for vax in plot_area.findall(f"{{{C_NS}}}valAx"):
                    ax_id_el = vax.find(f"{{{C_NS}}}axId")
                    pos_el = vax.find(f"{{{C_NS}}}axPos")
                    cross_el = vax.find(f"{{{C_NS}}}crosses")
                    del_el = vax.find(f"{{{C_NS}}}delete")
                    val_axes.append(
                        {
                            "ax_id": ax_id_el.get("val") if ax_id_el is not None else None,
                            "position": pos_el.get("val") if pos_el is not None else None,
                            "crosses": cross_el.get("val") if cross_el is not None else None,
                            "hidden": (del_el is not None and del_el.get("val") == "1"),
                        }
                    )
                chart_axes.append(
                    {
                        "part": c_file,
                        "chart_types": chart_types,
                        "series_count": series_count,
                        "val_axis_count": len(val_axes),
                        "has_secondary_axis": len(val_axes) > 1,
                        "val_axes": val_axes,
                    }
                )
            else:
                # ChartEx (Office 2016+ waterfall/treemap/etc.)
                cx_plot = c_root.find(f".//{{{CX_NS}}}plotArea")
                chart_axes.append(
                    {
                        "part": c_file,
                        "chart_types": ["chartEx"] if cx_plot is not None else [],
                        "val_axis_count": len(c_root.findall(f".//{{{CX_NS}}}axis")),
                        "has_secondary_axis": False,
                    }
                )

        # 2. Inspect word/document.xml for consecutive page breaks, empty break paragraphs, table/heading guards
        if "word/document.xml" in names:
            doc_root = etree.fromstring(zf.read("word/document.xml"), parser=safe_parser)
            body = doc_root.find(f"{{{W_NS}}}body")
            if body is not None:
                body_children = list(body)
                p_idx = -1
                t_idx = -1
                prev_was_page_break = False

                for child in body_children:
                    tag = child.tag
                    if tag == f"{{{W_NS}}}p":
                        p_idx += 1
                        txt = "".join(t.text or "" for t in child.findall(f".//{{{W_NS}}}t")).strip()
                        has_page_br = any(
                            br.get(f"{{{W_NS}}}type") == "page"
                            for br in child.findall(f".//{{{W_NS}}}br")
                        )
                        ppr = child.find(f"{{{W_NS}}}pPr")
                        has_page_before = (
                            ppr is not None and ppr.find(f"{{{W_NS}}}pageBreakBefore") is not None
                        )
                        has_sect_pr = ppr is not None and ppr.find(f"{{{W_NS}}}sectPr") is not None
                        has_drawing = (
                            child.find(f".//{{{W_NS}}}drawing") is not None
                            or child.find(f".//{{{W_NS}}}pict") is not None
                        )

                        if (has_page_br or has_page_before) and prev_was_page_break and not txt and not has_drawing:
                            structural_warnings.append(
                                {
                                    "type": "consecutive_page_break",
                                    "paragraph_index": p_idx,
                                    "detail": "Consecutive empty page break likely causes a blank page.",
                                }
                            )
                        if has_sect_pr and prev_was_page_break and not txt and not has_drawing:
                            structural_warnings.append(
                                {
                                    "type": "page_break_before_section_break",
                                    "paragraph_index": p_idx,
                                    "detail": "Empty page break right before a section break often causes a blank page.",
                                }
                            )

                        # Check heading keepNext (honoring word/styles.xml style inheritance)
                        p_style = ppr.find(f"{{{W_NS}}}pStyle") if ppr is not None else None
                        style_val = p_style.get(f"{{{W_NS}}}val", "") if p_style is not None else ""
                        if style_val.startswith("Heading") and ppr is not None:
                            direct_kn = ppr.find(f"{{{W_NS}}}keepNext")
                            has_keep_next = (
                                (direct_kn is not None and direct_kn.get(f"{{{W_NS}}}val") not in ("0", "false"))
                                or (direct_kn is None and style_val in keep_next_styles)
                            )
                            if not has_keep_next:
                                structural_warnings.append(
                                    {
                                        "type": "heading_missing_keep_with_next",
                                        "paragraph_index": p_idx,
                                        "style": style_val,
                                        "text": txt[:60],
                                    }
                                )

                        prev_was_page_break = bool(has_page_br and not txt and not has_drawing)
                    elif tag == f"{{{W_NS}}}tbl":
                        t_idx += 1
                        prev_was_page_break = False
                        rows = child.findall(f"{{{W_NS}}}tr")
                        if len(rows) >= 2:
                            missing_cant_split = sum(
                                1
                                for tr in rows
                                if tr.find(f"{{{W_NS}}}trPr/{{{W_NS}}}cantSplit") is None
                            )
                            has_tbl_header = (
                                rows[0].find(f"{{{W_NS}}}trPr/{{{W_NS}}}tblHeader") is not None
                            )
                            if missing_cant_split > 0:
                                structural_warnings.append(
                                    {
                                        "type": "table_rows_missing_cant_split",
                                        "table_index": t_idx,
                                        "rows_missing": missing_cant_split,
                                        "total_rows": len(rows),
                                    }
                                )
                            if len(rows) >= 8 and not has_tbl_header:
                                structural_warnings.append(
                                    {
                                        "type": "long_table_missing_repeat_header",
                                        "table_index": t_idx,
                                        "total_rows": len(rows),
                                    }
                                )
                    else:
                        prev_was_page_break = False

    return {
        "chart_count": len(chart_axes),
        "chart_axes": chart_axes,
        "structural_warning_count": len(structural_warnings),
        "structural_warnings": structural_warnings,
    }
