"""
PowerPoint Controller for Microsoft 365 for Mac MCP (m365-mac-mcp).
Handles all PowerPoint automation operations on macOS.
"""

import asyncio
import re
import time
import uuid
from pathlib import Path
from typing import (
    Any,
    Dict,
    List,
    Optional,
)

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from charts.ppt_charts import PowerPointChartManager
from integrations.applescript_bridge import AppleScriptBridge
from utils.config import DEFAULT_CONFIG, get_temp_root, open_office_template, resolve_template_with_profile
from utils.handle_store import HandleLockMixin
from utils.logger import setup_logger
from utils.ooxml_preserve import reconcile_ooxml_package, snapshot_ooxml_package
from utils.validators import (
    assert_safe_write_path,
    atomic_save_via_temp,
    normalize_bcp47_language,
    resolve_file_path,
)

logger = setup_logger(__name__)

class PowerPointController(HandleLockMixin):
    """Controller for PowerPoint operations using python-pptx."""

    _LAYOUT_MAP = {
        "title slide": 0,
        "title_slide": 0,
        "title": 0,
        "title and content": 1,
        "title_and_content": 1,
        "content": 1,
        "bullets": 1,
        "section header": 2,
        "section_header": 2,
        "section": 2,
        "two content": 3,
        "two_content": 3,
        "comparison": 4,
        "title only": 5,
        "title_only": 5,
        "blank": 6,
        "content with caption": 7,
        "content_with_caption": 7,
        "picture with caption": 8,
        "picture_with_caption": 8,
    }

    def __init__(self, max_presentations: int = 20, applescript: Optional[AppleScriptBridge] = None):
        self.applescript = applescript or AppleScriptBridge()
        self.active_presentations: Dict[str, Dict[str, Any]] = {}
        self.max_presentations = max_presentations
        self.temp_dir = get_temp_root() / "powerpoint"
        self.temp_dir.mkdir(parents=True, exist_ok=True)
        self.charts = PowerPointChartManager(self)
        self._init_handle_locks()

    def _evict_if_needed(self) -> None:
        """Keep active presentation count bounded; never silently destroy dirty unsaved presentations."""
        self._evict_clean_handle(
            store=self.active_presentations,
            max_items=self.max_presentations,
            plural_noun="presentations",
            save_hint="Call save_presentation before creating another presentation.",
            on_evict=lambda evict_id, _entry: logger.info(
                f"Evicted in-memory PowerPoint presentation {evict_id} to stay within limit ({self.max_presentations})"
            ),
        )

    def _resolve_presentation_id(self, presentation_id: Optional[str]) -> str:
        """Resolve an optional presentation_id (auto-selects when exactly 1 presentation is active)."""
        return self._resolve_optional_handle_id(
            store=self.active_presentations,
            raw_id=presentation_id,
            not_found_msg="Presentation {hid} not found",
            empty_msg="No active presentation found. Call create_presentation first.",
            multi_msg_fn=lambda: (
                f"Multiple presentations are active ({len(self._visible_entries(self.active_presentations))}). Pass presentation_id explicitly."
            ),
        )

    def _resolve_layout_index(self, prs: Presentation, layout: str) -> int:
        key = str(layout or "Title and Content").strip().lower()
        idx = self._LAYOUT_MAP.get(key, 1)
        if idx >= len(prs.slide_layouts):
            return min(1, len(prs.slide_layouts) - 1)
        return idx

    @staticmethod
    def _clean_bullet_lines(text: str) -> str:
        """Strip redundant leading bullet glyphs so PowerPoint placeholders never render double bullets."""
        return "\n".join(
            re.sub(r"^\s*[•●◦▪▫–—\-*]\s+", "", line)
            for line in text.splitlines()
        )

    def _find_slide(self, slide_id: Optional[str]):
        """Find (presentation_id, slide_id, slide_obj) by slide_id, or latest slide if omitted with 1 active deck."""
        visible = self._visible_entries(self.active_presentations)
        if slide_id and str(slide_id).strip():
            sid = str(slide_id).strip()
            for pres_id, pres_data in visible.items():
                if sid in pres_data["slides"]:
                    return pres_id, sid, pres_data["slides"][sid]["slide_object"]
            raise ValueError(f"Slide {sid} not found")
        if len(visible) == 1:
            pres_id = next(iter(visible))
            slides_dict = visible[pres_id]["slides"]
            if slides_dict:
                sid = list(slides_dict.keys())[-1]
                return pres_id, sid, slides_dict[sid]["slide_object"]
        raise ValueError("Slide not found. Provide slide_id explicitly.")

    async def create_presentation(
        self,
        title: str,
        theme: str = "default",
        template_path: Optional[str] = None,
        template_profile: Optional[str] = None,
        working_dir: Optional[str] = None,
        language: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Create a new PowerPoint presentation.
        
        Args:
            title: Presentation title
            theme: Theme name or path
            template_path: Optional template file path
            template_profile: Optional template profile id or name override
            working_dir: Optional workspace directory for profile matching
            language: Optional BCP-47 proofing language tag (e.g. 'es-DO', 'en-US', 'fr-FR')
            
        Returns:
            Dict with presentation metadata
        """
        try:
            self._evict_if_needed()
            presentation_id = str(uuid.uuid4())
            norm_lang = normalize_bcp47_language(language) if language is not None else None
            
            eff_template = template_path
            if not eff_template and isinstance(theme, str) and theme.strip().lower().endswith((".pptx", ".potx")):
                eff_template = theme.strip()
            resolved_template, matched_profile = resolve_template_with_profile(
                eff_template,
                default_env_var="M365_MCP_PPT_TEMPLATE",
                allowed_extensions=(".pptx", ".potx"),
                template_profile=template_profile,
                working_dir=working_dir,
            )
            if resolved_template is not None:
                tpl_src = await asyncio.to_thread(open_office_template, resolved_template)
                ooxml_snapshot = await asyncio.to_thread(snapshot_ooxml_package, resolved_template)
                prs = await asyncio.to_thread(Presentation, tpl_src)
            else:
                ooxml_snapshot = {}
                prs = Presentation()
                # Modern 16:9 widescreen default instead of python-pptx legacy 4:3
                prs.slide_width = Inches(13.333)
                prs.slide_height = Inches(7.5)
            
            # Set title if first slide exists, otherwise add Title Slide
            if prs.slides:
                title_slide = prs.slides[0]
                if title_slide.shapes.title:
                    title_slide.shapes.title.text = title
            else:
                title_slide_layout = prs.slide_layouts[0]  # Title slide layout
                title_slide = prs.slides.add_slide(title_slide_layout)
                if title_slide.shapes.title:
                    title_slide.shapes.title.text = title
            
            if norm_lang:
                self._apply_presentation_language(prs, norm_lang)

            # Register Slide 1 so callers can immediately add subtitle/text/notes to it
            now_ts = time.time()
            first_slide_id = str(uuid.uuid4())
            first_slide_meta = {
                "slide_id": first_slide_id,
                "presentation_id": presentation_id,
                "layout": "Title Slide",
                "index": 0,
                "created_at": now_ts,
            }
            
            # Store presentation metadata (file_path is None until save_presentation writes to disk)
            presentation_data = {
                "presentation_id": presentation_id,
                "title": title,
                "theme": theme,
                "file_path": None,
                "is_temporary": True,
                "slide_count": len(prs.slides),
                "first_slide_id": first_slide_id,
                "slides": [{"slide_id": first_slide_id, "index": 0, "layout": "Title Slide"}],
                "created_at": now_ts,
            }
            if resolved_template is not None:
                presentation_data["template_used"] = str(resolved_template)
            if matched_profile is not None:
                presentation_data["template_profile"] = matched_profile["name"]
            if norm_lang:
                presentation_data["language"] = norm_lang
            
            self.active_presentations[presentation_id] = {
                "metadata": presentation_data,
                "pptx_object": prs,
                "dirty": True,
                "ooxml_snapshot": ooxml_snapshot,
                "session_id": self._current_session_id(),
                "slides": {
                    first_slide_id: {
                        "metadata": first_slide_meta,
                        "slide_object": title_slide,
                    }
                },
            }
            
            logger.info(f"Created presentation: {title} ({presentation_id})")
            return presentation_data
            
        except Exception as e:
            logger.error(f"Failed to create presentation: {e}")
            raise
    
    async def add_slide(
        self,
        presentation_id: Optional[str] = None,
        layout: str = "Title and Content",
        position: Optional[int] = None
    ) -> Dict[str, Any]:
        """Add a new slide to a presentation."""
        try:
            presentation_id = self._resolve_presentation_id(presentation_id)
            async with self._get_handle_lock(presentation_id):
                prs = self.active_presentations[presentation_id]["pptx_object"]
                slide_id = str(uuid.uuid4())

                layout_index = self._resolve_layout_index(prs, layout)
                slide_layout = prs.slide_layouts[layout_index]
                slide = prs.slides.add_slide(slide_layout)
                slide_index = len(prs.slides) - 1
                if position is not None and 0 <= int(position) < slide_index:
                    target_pos = int(position)
                    sld_id_lst = prs.slides._sldIdLst
                    new_el = sld_id_lst[-1]
                    sld_id_lst.remove(new_el)
                    sld_id_lst.insert(target_pos, new_el)
                    slide_index = target_pos
                    # Keep shifted slide indices synchronized across metadata and per-slide store
                    for existing_s in self.active_presentations[presentation_id]["slides"].values():
                        if existing_s["metadata"]["index"] >= target_pos:
                            existing_s["metadata"]["index"] += 1
                    for meta_s in self.active_presentations[presentation_id]["metadata"].get("slides", []):
                        if meta_s["index"] >= target_pos:
                            meta_s["index"] += 1

                slide_data = {
                    "slide_id": slide_id,
                    "presentation_id": presentation_id,
                    "layout": layout,
                    "index": slide_index,
                    "created_at": time.time(),
                }

                self.active_presentations[presentation_id]["slides"][slide_id] = {
                    "metadata": slide_data,
                    "slide_object": slide,
                }
                self.active_presentations[presentation_id]["dirty"] = True

                self.active_presentations[presentation_id]["metadata"]["slide_count"] = len(prs.slides)
                slides_meta_list = self.active_presentations[presentation_id]["metadata"].setdefault("slides", [])
                slides_meta_list.insert(
                    slide_index,
                    {
                        "slide_id": slide_id,
                        "index": slide_index,
                        "layout": layout,
                    },
                )

            logger.info(f"Added slide to presentation {presentation_id}")
            return slide_data
            
        except Exception as e:
            logger.error(f"Failed to add slide: {e}")
            raise

    async def batch_add_slides(
        self,
        presentation_id: Optional[str] = None,
        slides: Optional[List[Dict[str, Any]]] = None,
    ) -> Dict[str, Any]:
        """Add and populate multiple slides (title, subtitle, bullets/content, speaker notes) in ONE atomic call."""
        try:
            presentation_id = self._resolve_presentation_id(presentation_id)
            if not slides or not isinstance(slides, list):
                raise ValueError("slides must be a non-empty list of slide specification dicts.")
            if not all(isinstance(s, dict) for s in slides):
                raise ValueError("Each slide entry in slides must be a dict.")

            async with self._get_handle_lock(presentation_id):
                return await self._batch_add_slides_locked(presentation_id, slides)
        except Exception as e:
            logger.error(f"Failed to batch-add slides: {e}")
            raise

    async def _batch_add_slides_locked(
        self,
        presentation_id: str,
        slides: List[Dict[str, Any]],
    ) -> Dict[str, Any]:
        entry = self.active_presentations[presentation_id]
        prs = entry["pptx_object"]
        now_ts = time.time()
        added_summaries: List[Dict[str, Any]] = []

        try:
            for spec in slides:
                layout_name = str(spec.get("layout") or "Title and Content")
                layout_index = self._resolve_layout_index(prs, layout_name)
                slide_obj = prs.slides.add_slide(prs.slide_layouts[layout_index])
                slide_id = str(uuid.uuid4())
                slide_index = len(prs.slides) - 1

                title_text = spec.get("title")
                title_shape = slide_obj.shapes.title
                if title_text is not None and title_shape is not None:
                    title_shape.text_frame.text = str(title_text)
                    if spec.get("title_formatting"):
                        self._apply_text_formatting(title_shape.text_frame, spec["title_formatting"])

                body_text: Optional[str] = None
                if spec.get("bullets") is not None:
                    raw_bullets = spec["bullets"]
                    if isinstance(raw_bullets, list):
                        body_text = "\n".join(str(b) for b in raw_bullets)
                    else:
                        body_text = str(raw_bullets)
                    body_text = self._clean_bullet_lines(body_text)
                elif spec.get("content") is not None:
                    body_text = self._clean_bullet_lines(str(spec["content"]))
                elif spec.get("subtitle") is not None:
                    body_text = str(spec["subtitle"])

                if body_text is not None:
                    target_placeholder = None
                    for shape in slide_obj.placeholders:
                        if title_shape is not None and shape == title_shape:
                            continue
                        if hasattr(shape, "text_frame") and shape.text_frame:
                            target_placeholder = shape
                            break
                    if target_placeholder is not None:
                        tf = target_placeholder.text_frame
                        tf.text = body_text
                    else:
                        tb = slide_obj.shapes.add_textbox(Inches(1), Inches(1.8), Inches(11.3), Inches(4.8))
                        tf = tb.text_frame
                        tf.text = body_text
                    if spec.get("content_formatting"):
                        self._apply_text_formatting(tf, spec["content_formatting"])

                if spec.get("notes"):
                    slide_obj.notes_slide.notes_text_frame.text = str(spec["notes"])

                slide_meta = {
                    "slide_id": slide_id,
                    "presentation_id": presentation_id,
                    "layout": layout_name,
                    "index": slide_index,
                    "created_at": now_ts,
                }
                entry["slides"][slide_id] = {"metadata": slide_meta, "slide_object": slide_obj}
                summary = {"slide_id": slide_id, "index": slide_index, "layout": layout_name}
                if title_text is not None:
                    summary["title"] = str(title_text)
                entry["metadata"].setdefault("slides", []).append(summary)
                added_summaries.append(summary)
        finally:
            if added_summaries:
                entry["dirty"] = True
            entry["metadata"]["slide_count"] = len(prs.slides)

        logger.info(f"Batch-added {len(added_summaries)} slides to presentation {presentation_id}")
        return {
            "status": "success",
            "presentation_id": presentation_id,
            "slides_added": len(added_summaries),
            "total_slides": len(prs.slides),
            "slides": added_summaries,
        }
    
    async def add_text(
        self,
        slide_id: Optional[str] = None,
        text: str = "",
        placeholder: str = "content",
        formatting: Optional[Dict[str, Any]] = None
    ) -> Dict[str, Any]:
        """Add text to a slide."""
        try:
            presentation_id, slide_id, slide_obj = self._find_slide(slide_id)
            async with self._get_handle_lock(presentation_id):
                ph = (placeholder or "content").strip().lower()
                title_shape = slide_obj.shapes.title
                if ph == "title" and title_shape:
                    text_frame = title_shape.text_frame
                    text_frame.text = text
                elif ph in {"content", "body", "subtitle"}:
                    target_placeholder = None
                    for shape in slide_obj.placeholders:
                        if title_shape is not None and shape == title_shape:
                            continue
                        if hasattr(shape, "text_frame") and shape.text_frame:
                            target_placeholder = shape
                            break
                    if target_placeholder:
                        cleaned_text = self._clean_bullet_lines(text) if ph in {"content", "body"} else text
                        text_frame = target_placeholder.text_frame
                        text_frame.text = cleaned_text
                    else:
                        left = Inches(1)
                        top = Inches(1.8 if ph != "subtitle" else 3.8)
                        width = Inches(8)
                        height = Inches(4.5 if ph != "subtitle" else 1.2)
                        textbox = slide_obj.shapes.add_textbox(left, top, width, height)
                        text_frame = textbox.text_frame
                        text_frame.text = text
                else:
                    left = Inches(1)
                    top = Inches(1.8)
                    width = Inches(8)
                    height = Inches(4.5)
                    textbox = slide_obj.shapes.add_textbox(left, top, width, height)
                    text_frame = textbox.text_frame
                    text_frame.text = text

                if formatting and text_frame:
                    self._apply_text_formatting(text_frame, formatting)

                self.active_presentations[presentation_id]["dirty"] = True
            logger.info(f"Added text to slide {slide_id}")
            return {
                "status": "success",
                "slide_id": slide_id,
                "text_length": len(text),
                "placeholder": placeholder
            }
            
        except Exception as e:
            logger.error(f"Failed to add text: {e}")
            raise
    
    async def add_image(
        self,
        slide_id: Optional[str] = None,
        image_source: str = "",
        position: Optional[Dict[str, float]] = None,
        size: Optional[Dict[str, float]] = None
    ) -> Dict[str, Any]:
        """Add an image to a slide."""
        try:
            presentation_id, slide_id, slide_obj = self._find_slide(slide_id)
            position = position or {"x": 1.0, "y": 1.0}
            size = size or {"width": 4.0, "height": 3.0}
            
            if image_source.startswith(("http://", "https://")):
                raise NotImplementedError("URL image download not yet implemented")
            image_path = resolve_file_path(image_source, must_exist=True)

            left = Inches(position.get("x", 1))
            top = Inches(position.get("y", 1))
            width = Inches(size.get("width", 4))
            height = Inches(size.get("height", 3))

            async with self._get_handle_lock(presentation_id):
                await asyncio.to_thread(slide_obj.shapes.add_picture, str(image_path), left, top, width, height)
                self.active_presentations[presentation_id]["dirty"] = True
            
            logger.info(f"Added image to slide {slide_id}")
            return {
                "status": "success",
                "slide_id": slide_id,
                "image_source": image_source,
                "position": position,
                "size": size
            }
            
        except Exception as e:
            logger.error(f"Failed to add image: {e}")
            raise
    
    async def add_speaker_notes(
        self,
        slide_id: Optional[str] = None,
        notes: str = ""
    ) -> Dict[str, Any]:
        """Add speaker notes to a slide."""
        try:
            presentation_id, slide_id, slide_obj = self._find_slide(slide_id)
            async with self._get_handle_lock(presentation_id):
                notes_slide = slide_obj.notes_slide
                text_frame = notes_slide.notes_text_frame
                text_frame.text = notes
                self.active_presentations[presentation_id]["dirty"] = True
            logger.info(f"Added speaker notes to slide {slide_id}")
            return {
                "status": "success",
                "slide_id": slide_id,
                "notes_length": len(notes)
            }
            
        except Exception as e:
            logger.error(f"Failed to add speaker notes: {e}")
            raise

    @staticmethod
    def _parse_rgb(raw: Any, fallback: str = "1F4E79") -> RGBColor:
        s = str(raw or fallback).strip().lstrip("#").upper()
        if len(s) == 3 and re.fullmatch(r"[0-9A-F]{3}", s):
            s = "".join(ch * 2 for ch in s)
        if len(s) != 6 or not re.fullmatch(r"[0-9A-F]{6}", s):
            s = fallback
        return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))

    async def save_presentation(
        self,
        presentation_id: Optional[str] = None,
        file_path: str = "",
        format: str = "pptx",
        slide_index: Optional[int] = None,
        shape_index: Optional[int] = None,
        chart_only: bool = False,
    ) -> Dict[str, Any]:
        """Save a PowerPoint presentation (.pptx) or export slides/charts to PNG, JPG, or PDF."""
        try:
            presentation_id = self._resolve_presentation_id(presentation_id)
            entry = self.active_presentations[presentation_id]
            prs = entry["pptx_object"]
            snapshot = entry.get("ooxml_snapshot") or {}
            fmt = (format or "pptx").strip().lower().lstrip(".")
            if fmt == "jpeg":
                fmt = "jpg"
            if fmt not in ("pptx", "png", "jpg", "pdf"):
                raise ValueError(
                    f"Unsupported presentation format '{format}': supported formats are pptx, png, jpg, pdf."
                )

            def _save_pptx_with_preserve(tmp_target: str) -> None:
                pres_lang = entry["metadata"].get("language")
                if pres_lang:
                    self._apply_presentation_language(prs, pres_lang)
                prs.save(tmp_target)
                if snapshot:
                    reconcile_ooxml_package(
                        Path(tmp_target),
                        snapshot,
                        deleted_parts=entry.get("deleted_ooxml_parts"),
                    )

            if fmt == "pptx":
                if file_path and str(file_path).strip():
                    save_path = resolve_file_path(file_path, must_exist=False, for_write=True)
                else:
                    existing_fp = entry["metadata"].get("file_path")
                    if not existing_fp or entry["metadata"].get("is_temporary", True):
                        raise ValueError("Presentation has no saved path yet; provide file_path to save.")
                    save_path = assert_safe_write_path(Path(existing_fp))

                if not save_path.suffix:
                    save_path = assert_safe_write_path(save_path.with_suffix(".pptx"), raw_input=file_path)
                elif save_path.suffix.lower() != ".pptx":
                    raise ValueError(
                        f"Unsupported presentation file extension '{save_path.suffix}': save_presentation with format='pptx' writes '.pptx' files."
                    )
                save_path.parent.mkdir(parents=True, exist_ok=True)
                async with self._get_handle_lock(presentation_id):
                    if presentation_id not in self.active_presentations:
                        raise ValueError(f"Presentation '{presentation_id}' was closed before save could complete.")
                    await asyncio.to_thread(atomic_save_via_temp, _save_pptx_with_preserve, save_path)
                    entry["metadata"]["file_path"] = str(save_path)
                    entry["metadata"]["is_temporary"] = False
                    entry["dirty"] = False

                logger.info(f"Saved presentation to {save_path}")
                return {
                    "status": "success",
                    "presentation_id": presentation_id,
                    "file_path": str(save_path),
                    "format": "pptx",
                }

            # Media / PDF export via focus-safe Microsoft PowerPoint AppleScript
            if not DEFAULT_CONFIG.get("enable_applescript", True):
                raise RuntimeError(
                    f"Exporting presentation to '{fmt}' requires Microsoft PowerPoint AppleScript automation, "
                    "which is disabled (M365_MCP_ENABLE_APPLESCRIPT=false)."
                )
            if not file_path or not str(file_path).strip():
                raise ValueError(f"file_path is required when exporting presentation as '{fmt}'.")
            save_path = resolve_file_path(file_path, must_exist=False, for_write=True)
            if fmt == "pdf" and not save_path.suffix:
                save_path = assert_safe_write_path(save_path.with_suffix(".pdf"), raw_input=file_path)
            elif fmt in ("png", "jpg") and (slide_index is not None or chart_only or shape_index is not None) and not save_path.suffix:
                save_path = assert_safe_write_path(save_path.with_suffix(f".{fmt}"), raw_input=file_path)

            eff_slide_idx = slide_index
            if eff_slide_idx is not None:
                n_slides = len(prs.slides)
                norm_s = n_slides + int(eff_slide_idx) if int(eff_slide_idx) < 0 else int(eff_slide_idx)
                if norm_s < 0 or norm_s >= n_slides:
                    raise IndexError(f"slide_index {slide_index} out of range (0..{n_slides - 1})")
                eff_slide_idx = norm_s

            eff_shape_idx = shape_index
            if chart_only and eff_shape_idx is None:
                target_s_idx = eff_slide_idx if eff_slide_idx is not None else 0
                if 0 <= target_s_idx < len(prs.slides):
                    sp_tree_children = list(prs.slides[target_s_idx].shapes._spTree)[2:]
                    for s_i, el in enumerate(sp_tree_children):
                        if el.xpath(".//*[local-name()='chart']"):
                            eff_shape_idx = s_i
                            break

            # Stage in save_path.parent (already validated by resolve_file_path) to avoid /tmp sandbox Grant Access prompts
            stage_dir = save_path.parent
            stage_dir.mkdir(parents=True, exist_ok=True)
            staged_pptx = stage_dir / f".m365_ppt_stage_{uuid.uuid4().hex[:8]}.pptx"
            try:
                async with self._get_handle_lock(presentation_id):
                    await asyncio.to_thread(_save_pptx_with_preserve, str(staged_pptx))
                exp_res = await self.applescript.export_powerpoint_media(
                    source_pptx=str(staged_pptx),
                    output_path=str(save_path),
                    file_format=fmt,
                    slide_index=eff_slide_idx,
                    shape_index=eff_shape_idx,
                    chart_only=chart_only,
                )
                exp_res["presentation_id"] = presentation_id
                return exp_res
            finally:
                if staged_pptx.exists():
                    try:
                        staged_pptx.unlink()
                    except OSError:
                        pass
            
        except Exception as e:
            logger.error(f"Failed to save presentation: {e}")
            raise
    
    @staticmethod
    def _apply_presentation_language(prs, lang: str) -> None:
        """Set PowerPoint core language, defaultTextStyle defRPr lang, and slide text run lang attributes."""
        a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
        prs.core_properties.language = lang

        # Update <p:defaultTextStyle> <a:defRPr lang="..."/>
        pres_el = prs._element
        dts = pres_el.find(f"{{{p_ns}}}defaultTextStyle")
        if dts is not None:
            for def_rpr in dts.findall(f".//{{{a_ns}}}defRPr"):
                def_rpr.set("lang", lang)

        # Apply lang to all runs and endParaRPr across slides (and speaker notes if present)
        for slide in prs.slides:
            for r in slide._element.findall(f".//{{{a_ns}}}r"):
                rpr = r.find(f"{{{a_ns}}}rPr")
                if rpr is None:
                    rpr = r.makeelement(f"{{{a_ns}}}rPr")
                    r.insert(0, rpr)
                rpr.set("lang", lang)
            for ep in slide._element.findall(f".//{{{a_ns}}}endParaRPr"):
                ep.set("lang", lang)
            if slide.has_notes_slide:
                ns_el = slide.notes_slide._element
                for r in ns_el.findall(f".//{{{a_ns}}}r"):
                    rpr = r.find(f"{{{a_ns}}}rPr")
                    if rpr is None:
                        rpr = r.makeelement(f"{{{a_ns}}}rPr")
                        r.insert(0, rpr)
                    rpr.set("lang", lang)
                for ep in ns_el.findall(f".//{{{a_ns}}}endParaRPr"):
                    ep.set("lang", lang)

    def _apply_text_formatting(
        self,
        text_frame,
        formatting: Dict[str, Any]
    ) -> None:
        """Apply text formatting to a text frame."""
        try:
            align_map = {
                "left": PP_ALIGN.LEFT,
                "center": PP_ALIGN.CENTER,
                "right": PP_ALIGN.RIGHT,
                "justify": PP_ALIGN.JUSTIFY,
            }
            color_val = formatting.get("color") or formatting.get("font_color")
            rgb_color = None
            if isinstance(color_val, str):
                cleaned_c = color_val.strip().lstrip("#")
                if len(cleaned_c) in (3, 6) and re.fullmatch(r"[0-9A-Fa-f]{3}|[0-9A-Fa-f]{6}", cleaned_c):
                    rgb_color = self._parse_rgb(cleaned_c)

            font_size_pt = None
            if "font_size" in formatting and formatting["font_size"] is not None:
                try:
                    font_size_pt = Pt(float(formatting["font_size"]))
                except (TypeError, ValueError):
                    logger.warning(f"Ignoring invalid PowerPoint font_size: {formatting['font_size']!r}")
            align_val = None
            if "alignment" in formatting and formatting["alignment"] is not None:
                align_val = align_map.get(str(formatting["alignment"]).strip().lower())

            for paragraph in text_frame.paragraphs:
                if font_size_pt is not None:
                    paragraph.font.size = font_size_pt
                if "font_name" in formatting and formatting["font_name"]:
                    paragraph.font.name = str(formatting["font_name"])
                if "bold" in formatting:
                    paragraph.font.bold = bool(formatting["bold"])
                if "italic" in formatting:
                    paragraph.font.italic = bool(formatting["italic"])
                if rgb_color is not None:
                    paragraph.font.color.rgb = rgb_color
                if align_val is not None:
                    paragraph.alignment = align_val

        except Exception as e:
            logger.warning(f"Failed to apply some text formatting: {e}")
    
    async def create_chart(self, **kwargs: Any) -> Dict[str, Any]:
        """Insert a native editable PowerPoint chart (classic OOXML, chartEx, native KPI/heatmap, or fallback)."""
        return await self.charts.create_chart(**kwargs)

    async def update_chart(self, **kwargs: Any) -> Dict[str, Any]:
        """Update an existing PowerPoint chart in place (type swap, row/col switch, axes, elements, style, filters, layout)."""
        return await self.charts.update_chart(**kwargs)

    async def chart_data(self, **kwargs: Any) -> Dict[str, Any]:
        """Inspect, edit, link, relink, break, or refresh Excel data for a PowerPoint chart."""
        return await self.charts.chart_data(**kwargs)

    async def list_charts(self, presentation_id: Optional[str] = None) -> Dict[str, Any]:
        """List all charts across a PowerPoint presentation with slide location, tier, theme, and link status."""
        return await self.charts.list_charts(presentation_id=presentation_id)

    async def export_chart_image(
        self,
        presentation_id: Optional[str] = None,
        chart_id: str = "",
        output_path: str = "",
        file_format: str = "png",
    ) -> Dict[str, Any]:
        """Export a single PowerPoint chart to PNG or PDF for visual inspection."""
        return await self.charts.export_chart_image(
            presentation_id=presentation_id,
            chart_id=chart_id,
            output_path=output_path,
            file_format=file_format,
        )

    async def delete_chart(self, presentation_id: Optional[str] = None, chart_id: str = "") -> Dict[str, Any]:
        """Delete a chart and its associated OOXML parts from a PowerPoint presentation."""
        return await self.charts.delete_chart(presentation_id=presentation_id, chart_id=chart_id)

    async def list_presentations(self) -> List[Dict[str, Any]]:
        """List all active presentations visible to the current MCP session."""
        return [
            data["metadata"]
            for data in self._visible_entries(self.active_presentations).values()
        ]