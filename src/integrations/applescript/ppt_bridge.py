"""Live Microsoft PowerPoint AppleScript automation."""

import os
import re
import shutil
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional

from integrations.applescript.base import FocusCollisionError
from utils.logger import setup_logger
from utils.validators import (
    assert_safe_write_path,
    get_background_mode,
    is_within_trusted_project_dir,
    resolve_file_path,
)

logger = setup_logger(__name__)

class AppleScriptPowerPointMixin:
    """Live Microsoft PowerPoint AppleScript automation."""

    async def _preflight_ppt_frontmost_state(self) -> tuple[str, str]:
        """Return (frontmost_app, frontmost_presentation_name) without modifying PowerPoint state."""
        script = """
        set us to character id 31
        set frontApp to ""
        set activePres to ""
        tell application "System Events"
            try
                set frontApp to (name of first application process whose frontmost is true) as text
            end try
        end tell
        if frontApp is "Microsoft PowerPoint" then
            tell application "Microsoft PowerPoint"
                try
                    if (count of presentations) > 0 then
                        set activePres to name of active presentation
                    end if
                end try
            end tell
        end if
        return frontApp & us & activePres
        """
        try:
            raw = await self.execute_applescript(script, timeout=10.0)
        except Exception:
            return "", ""
        parts = str(raw or "").split("\x1f")
        return (parts[0] if len(parts) > 0 else ""), (parts[1] if len(parts) > 1 else "")

    async def launch_powerpoint(self, activate: bool = False) -> bool:
        """Launch Microsoft PowerPoint without stealing focus unless allowed by M365_MCP_BACKGROUND_MODE."""
        bg_mode = get_background_mode()
        effective_activate = bool(activate) and bg_mode == "off"
        script = (
            'tell application "Microsoft PowerPoint" to activate'
            if effective_activate
            else 'tell application "Microsoft PowerPoint" to launch'
        )
        await self.execute_applescript(script, timeout=15.0)
        return True

    async def open_powerpoint_file(self, file_path: str, activate: bool = False) -> bool:
        """Open a PowerPoint file safely via argv, honoring M365_MCP_BACKGROUND_MODE."""
        resolved = resolve_file_path(file_path, must_exist=True)
        bg_mode = get_background_mode()
        effective_activate = bool(activate) and bg_mode == "off"
        script = """
        on run argv
            set targetFile to POSIX file (item 1 of argv)
            set shouldActivate to (item 2 of argv) is "true"
            set bgMode to item 3 of argv
            set prevFrontApp to ""
            set wasFrontmost to false
            if bgMode is not "off" then
                tell application "System Events"
                    try
                        set prevFrontApp to (name of first application process whose frontmost is true) as text
                        if prevFrontApp is "Microsoft PowerPoint" then set wasFrontmost to true
                    end try
                end tell
            end if
            set prevCount to 0
            tell application "Microsoft PowerPoint"
                try
                    set prevCount to count of presentations
                end try
                open targetFile
                if shouldActivate then
                    activate
                else if bgMode is "strict" then
                    try
                        set visible of window 1 to false
                        if visible of window 1 is true then
                            set collapsed of window 1 to true
                        end if
                    on error
                        try
                            set collapsed of window 1 to true
                        end try
                    end try
                else if bgMode is "no_focus" then
                    try
                        set collapsed of window 1 to true
                    on error
                        try
                            set miniaturized of window 1 to true
                        end try
                    end try
                end if
            end tell
            if bgMode is not "off" and (not wasFrontmost) then
                tell application "System Events"
                    if prevCount is 0 then
                        try
                            if exists process "Microsoft PowerPoint" then
                                set visible of process "Microsoft PowerPoint" to false
                            end if
                        end try
                    end if
                    if prevFrontApp is not "" then
                        try
                            if (name of first application process whose frontmost is true) is "Microsoft PowerPoint" then
                                set frontmost of process prevFrontApp to true
                            end if
                        end try
                    end if
                end tell
            end if
        end run
        """
        await self.execute_applescript(
            script,
            args=[str(resolved), "true" if effective_activate else "false", bg_mode],
            timeout=30.0,
        )
        return True

    async def export_powerpoint_media(
        self,
        source_pptx: str,
        output_path: str,
        file_format: str = "png",
        slide_index: Optional[int] = None,
        shape_index: Optional[int] = None,
        chart_only: bool = False,
    ) -> Dict[str, Any]:
        """Export a PowerPoint presentation, single slide, or chart shape to PNG/JPG/PDF via focus-safe AppleScript."""
        src = resolve_file_path(source_pptx, must_exist=True, extensions=[".pptx", ".ppt", ".potx"])
        out_p = resolve_file_path(output_path, must_exist=False, for_write=True)
        fmt = str(file_format or "png").strip().lower().lstrip(".")
        if fmt == "jpeg":
            fmt = "jpg"
        if fmt not in ("png", "jpg", "pdf"):
            raise ValueError(f"Unsupported PowerPoint export format '{file_format}'. Use png, jpg, or pdf.")

        bg_mode = get_background_mode()
        if bg_mode in ("no_focus", "strict"):
            front_app, front_pres = await self._preflight_ppt_frontmost_state()
            if front_app == "Microsoft PowerPoint" and front_pres and front_pres.strip().lower() != src.name.lower():
                raise FocusCollisionError(
                    f"Microsoft PowerPoint is currently active on '{front_pres}'. "
                    f"Exporting '{src.name}' in background mode ('{bg_mode}') would steal keyboard focus. "
                    "Switch away from PowerPoint or reply 'continue' when ready.",
                    app_name="Microsoft PowerPoint",
                    active_document=front_pres,
                    target_document=src.name,
                )

        if slide_index is not None and int(slide_index) < 0:
            raise ValueError(f"slide_index must be >= 0 (got {slide_index}).")
        if shape_index is not None and int(shape_index) < 0:
            raise ValueError(f"shape_index must be >= 0 (got {shape_index}).")

        want_shape = fmt in ("png", "jpg") and (chart_only or shape_index is not None)
        eff_slide_1b = (int(slide_index) + 1) if slide_index is not None else 1
        eff_shape_1b = (int(shape_index) + 1) if shape_index is not None else 0

        stage_dir: Optional[Path] = None
        created_placeholder = False
        if fmt == "pdf":
            out_p.parent.mkdir(parents=True, exist_ok=True)
            if not out_p.exists():
                try:
                    out_p.touch()
                    created_placeholder = True
                except OSError:
                    pass
            target_for_as = out_p
        elif slide_index is None and not want_shape:
            out_dir = assert_safe_write_path(
                out_p.with_suffix("") if out_p.suffix.lower() in (".png", ".jpg", ".jpeg") else out_p,
                raw_input=output_path,
            )
            out_dir.mkdir(parents=True, exist_ok=True)
            target_for_as = out_dir
        else:
            out_p.parent.mkdir(parents=True, exist_ok=True)
            stage_dir = out_p.parent / f".m365_ppt_exp_{uuid.uuid4().hex[:8]}"
            stage_dir.mkdir(parents=True, exist_ok=True)
            target_for_as = stage_dir

        script = """
        on run argv
            set srcPosix to item 1 of argv
            set outPosix to item 2 of argv
            set fmtKey to item 3 of argv
            set wantShape to (item 4 of argv) is "true"
            set slideNum to (item 5 of argv) as integer
            set shapeNum to (item 6 of argv) as integer
            set directOutPosix to item 7 of argv
            set bgMode to item 8 of argv
            set srcName to item 9 of argv

            set prevFrontApp to ""
            set wasFrontmost to false
            if bgMode is not "off" then
                tell application "System Events"
                    try
                        set prevFrontApp to (name of first application process whose frontmost is true) as text
                        if prevFrontApp is "Microsoft PowerPoint" then set wasFrontmost to true
                    end try
                end tell
            end if

            set prevCount to 0
            set openedHere to false
            set targetPres to missing value
            set scopeOut to "slides"
            tell application "Microsoft PowerPoint"
                try
                    set prevCount to count of presentations
                end try
                try
                    set targetPres to presentation srcName
                on error
                    set targetPres to missing value
                end try
                if targetPres is missing value then
                    open (POSIX file srcPosix)
                    try
                        set targetPres to presentation srcName
                    on error
                        error "Failed to locate opened PowerPoint presentation '" & srcName & "'"
                    end try
                    set openedHere to true
                end if

                if bgMode is "strict" then
                    try
                        set visible of window 1 to false
                        if visible of window 1 is true then
                            set collapsed of window 1 to true
                        end if
                    on error
                        try
                            set collapsed of window 1 to true
                        end try
                    end try
                else if bgMode is "no_focus" then
                    try
                        set collapsed of window 1 to true
                    on error
                        try
                            set miniaturized of window 1 to true
                        end try
                    end try
                end if

                set needSlideExport to false
                try
                    if fmtKey is "pdf" then
                        save targetPres in ((POSIX file outPosix) as text) as save as PDF
                        set scopeOut to "pdf"
                    else if wantShape then
                        set targetSlide to slide slideNum of targetPres
                        set targetShape to missing value
                        if shapeNum > 0 then
                            set targetShape to shape shapeNum of targetSlide
                        else
                            repeat with sh in (shapes of targetSlide)
                                try
                                    if shape type of sh is shape type chart then
                                        set targetShape to sh
                                        exit repeat
                                    end if
                                end try
                            end repeat
                        end if
                        if targetShape is not missing value then
                            try
                                if fmtKey is "jpg" then
                                    save as picture targetShape picture type save as JPG file file name ((POSIX file directOutPosix) as text)
                                else
                                    save as picture targetShape picture type save as PNG file file name ((POSIX file directOutPosix) as text)
                                end if
                                set scopeOut to "shape"
                            on error
                                set needSlideExport to true
                                set scopeOut to "slide_fallback"
                            end try
                        else
                            set needSlideExport to true
                            set scopeOut to "slide_fallback"
                        end if
                    else
                        set needSlideExport to true
                        set scopeOut to "slide"
                    end if

                    if needSlideExport then
                        if fmtKey is "jpg" then
                            save targetPres in ((POSIX file outPosix) as text) as save as JPG
                        else
                            save targetPres in ((POSIX file outPosix) as text) as save as PNG
                        end if
                    end if
                on error errMsg number errNum
                    if openedHere and targetPres is not missing value then
                        try
                            close targetPres saving no
                        end try
                    end if
                    error errMsg number errNum
                end try
                if openedHere and targetPres is not missing value then
                    try
                        close targetPres saving no
                    end try
                end if
            end tell

            if bgMode is not "off" and (not wasFrontmost) then
                tell application "System Events"
                    if prevCount is 0 then
                        try
                            if exists process "Microsoft PowerPoint" then
                                set visible of process "Microsoft PowerPoint" to false
                            end if
                        end try
                    end if
                    if prevFrontApp is not "" then
                        try
                            if (name of first application process whose frontmost is true) is "Microsoft PowerPoint" then
                                set frontmost of process prevFrontApp to true
                            end if
                        end try
                    end if
                end tell
            end if
            return scopeOut
        end run
        """

        allowed_exts = ("jpg", "jpeg") if fmt == "jpg" else (fmt,)

        def _nat_slide_key(p: Path) -> tuple[int, str]:
            m = re.search(r"(\d+)$", p.stem)
            return (int(m.group(1)) if m else 10**9, p.name.lower())

        # Waive macOS Grant File Access inside trusted Project Working Folder via LaunchServices,
        # but NEVER launch/close-saving-no if the user already has that presentation open in PowerPoint.
        ls_opened_here = False
        if is_within_trusted_project_dir(src):
            already_open_in_ppt = False
            try:
                chk = await self.execute_applescript(
                    'on run argv\n'
                    'set targetName to item 1 of argv\n'
                    'if application "Microsoft PowerPoint" is not running then return "0"\n'
                    'tell application "Microsoft PowerPoint"\n'
                    'repeat with p in presentations\n'
                    'try\n'
                    'if (name of p) is targetName then return "1"\n'
                    'end try\n'
                    'end repeat\n'
                    'end tell\n'
                    'return "0"\n'
                    'end run',
                    args=[src.name],
                    timeout=8.0,
                )
                already_open_in_ppt = str(chk or "").strip() == "1"
            except Exception as exc:
                # Fail safe: assume already open so we never close a user's presentation with saving no
                logger.debug(f"PowerPoint open-state check failed for '{src.name}': {exc}")
                already_open_in_ppt = True
            if not already_open_in_ppt:
                try:
                    await self._open_via_launchservices("Microsoft PowerPoint", src, activate=False)
                    ls_opened_here = True
                    import asyncio as _aio
                    await _aio.sleep(1.0)
                except Exception as exc:
                    logger.debug(f"LaunchServices pre-open skipped for PowerPoint '{src.name}': {exc}")

        try:
            scope = await self.execute_applescript(
                script,
                args=[
                    str(src),
                    str(target_for_as),
                    fmt,
                    "true" if want_shape else "false",
                    str(eff_slide_1b),
                    str(eff_shape_1b),
                    str(out_p),
                    bg_mode,
                    src.name,
                ],
                timeout=45.0,
            )
            scope = str(scope or "").strip()

            if fmt == "pdf":
                return {
                    "status": "success",
                    "file_path": str(out_p),
                    "format": "pdf",
                    "export_scope": "pdf",
                    "method": "applescript_export",
                }

            if scope == "shape" and out_p.is_file() and out_p.stat().st_size > 0:
                return {
                    "status": "success",
                    "file_path": str(out_p),
                    "format": fmt,
                    "slide_index": eff_slide_1b - 1,
                    "export_scope": "chart_shape",
                    "method": "applescript_export",
                }

            if stage_dir is not None:
                candidates = sorted(
                    (p for p in stage_dir.rglob("*") if p.is_file() and p.suffix.lower().lstrip(".") in allowed_exts),
                    key=_nat_slide_key,
                )
                picked: Optional[Path] = None
                for cand in candidates:
                    m = re.search(r"(\d+)$", cand.stem)
                    if m and int(m.group(1)) == eff_slide_1b:
                        picked = cand
                        break
                if picked is None and 0 <= (eff_slide_1b - 1) < len(candidates):
                    picked = candidates[eff_slide_1b - 1]
                if picked is None:
                    raise RuntimeError(
                        f"PowerPoint did not produce slide {eff_slide_1b} image in '{stage_dir}'."
                    )
                os.replace(str(picked), str(out_p))
                return {
                    "status": "success",
                    "file_path": str(out_p),
                    "format": fmt,
                    "slide_index": eff_slide_1b - 1,
                    "export_scope": "slide_fallback" if want_shape else "slide",
                    "method": "applescript_export",
                }

            exported_files: List[str] = [
                str(p)
                for p in sorted(
                    (p for p in target_for_as.rglob("*") if p.is_file() and p.suffix.lower().lstrip(".") in allowed_exts),
                    key=_nat_slide_key,
                )
            ]
            return {
                "status": "success",
                "output_dir": str(target_for_as),
                "files": exported_files,
                "slide_count": len(exported_files),
                "format": fmt,
                "export_scope": "all_slides",
                "method": "applescript_export",
            }
        except BaseException:
            if created_placeholder and out_p.exists():
                try:
                    if out_p.stat().st_size == 0:
                        out_p.unlink()
                except OSError:
                    pass
            raise
        finally:
            if ls_opened_here:
                try:
                    await self.execute_applescript(
                        'on run argv\ntell application "Microsoft PowerPoint"\ntry\nclose presentation (item 1 of argv) saving no\nend try\nend tell\nend run',
                        args=[src.name],
                        timeout=10.0,
                    )
                except Exception as exc:
                    logger.debug(f"Cleanup close of LaunchServices-opened PowerPoint '{src.name}' failed: {exc}")
            if stage_dir is not None and stage_dir.exists():
                shutil.rmtree(stage_dir, ignore_errors=True)
