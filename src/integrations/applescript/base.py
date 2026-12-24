"""Core osascript execution, delimiters, timeouts, and Office bundle inspection."""

import asyncio
import plistlib
import weakref
from pathlib import Path
from typing import (
    Any,
    Dict,
    Optional,
    Sequence,
)

from utils.config import DEFAULT_CONFIG
from utils.logger import setup_logger

logger = setup_logger(__name__)

# Unambiguous ASCII delimiters for structured AppleScript return values
_US = "\x1f"  # Unit separator (fields / cells)
_RS = "\x1e"  # Record separator (rows / items)
_GS = "\x1d"  # Group separator (sections)
_FS = "\x1c"  # File separator (multi-range blocks)

# Shared AppleScript snippet: recalculate Excel while preserving saved=true on clean workbooks with volatile formulas
_AS_EXCEL_CALC_PRESERVE_SAVED = """
                set cleanWbs to {}
                try
                    repeat with wIdx from 1 to (count of workbooks)
                        try
                            set wChk to workbook wIdx
                            if (saved of wChk) is true then
                                set end of cleanWbs to (name of wChk) as text
                            end if
                        end try
                    end repeat
                end try
                try
                    calculate
                end try
                repeat with wClean in cleanWbs
                    try
                        set wObj to workbook (wClean as text)
                        if (saved of wObj) is false then
                            set saved of wObj to true
                        end if
                    end try
                end repeat
"""

_OFFICE_APPS = {
    "word": "Microsoft Word",
    "excel": "Microsoft Excel",
    "powerpoint": "Microsoft PowerPoint",
}


class AppleScriptTimeoutError(TimeoutError):
    """Raised when an AppleScript call exceeds its timeout (e.g., modal dialog or large batch)."""

    def __init__(
        self,
        message: str,
        *,
        partial_write_possible: bool = False,
        ui_state_restored: Optional[bool] = None,
        batch_progress: Optional[Dict[str, Any]] = None,
    ):
        super().__init__(message)
        self.partial_write_possible = partial_write_possible
        self.ui_state_restored = ui_state_restored
        self.batch_progress = batch_progress


class FocusCollisionError(RuntimeError):
    """Raised when opening/creating a different Office file would steal keyboard focus from the user's active frontmost document."""

    def __init__(
        self,
        message: str,
        *,
        app_name: str,
        active_document: str,
        target_document: str,
    ):
        super().__init__(message)
        self.app_name = app_name
        self.active_document = active_document
        self.target_document = target_document


class AppleScriptBaseMixin:
    """Core osascript runner and macOS Office bundle/status helpers."""

    _LOCK_BY_LOOP: "weakref.WeakKeyDictionary[asyncio.AbstractEventLoop, asyncio.Lock]" = (
        weakref.WeakKeyDictionary()
    )

    def __init__(self, default_timeout: Optional[float] = None):
        self.powerpoint_app = _OFFICE_APPS["powerpoint"]
        self.word_app = _OFFICE_APPS["word"]
        self.excel_app = _OFFICE_APPS["excel"]
        self.default_timeout = (
            float(default_timeout)
            if default_timeout is not None
            else float(DEFAULT_CONFIG.get("applescript_timeout", 30.0))
        )

    def _get_loop_lock(self) -> asyncio.Lock:
        """Return a shared asyncio.Lock bound to the active event loop across all bridge instances."""
        loop = asyncio.get_running_loop()
        lock = self._LOCK_BY_LOOP.get(loop)
        if lock is None:
            lock = asyncio.Lock()
            self._LOCK_BY_LOOP[loop] = lock
        return lock

    @staticmethod
    def _normalize_office_full_name(raw_full_name: str) -> str:
        """Convert macOS HFS path ('Macintosh HD:Users:...' or 'ExternalSSD:Work:...') to POSIX."""
        if not raw_full_name:
            return ""
        s = raw_full_name.strip()
        if s.startswith("/") or s.startswith("http://") or s.startswith("https://"):
            return s
        if ":" in s:
            parts = s.split(":")
            if len(parts) >= 2:
                vol = parts[0]
                rel = [p for p in parts[1:] if p]
                if vol:
                    if vol in ("Users", "Applications", "Library", "System", "Volumes", "private", "tmp", "var"):
                        return "/" + "/".join([vol, *rel])
                    vol_root = Path("/Volumes") / vol
                    try:
                        if vol_root.exists():
                            resolved_vol = vol_root.resolve()
                            if str(resolved_vol) == "/":
                                return "/" + "/".join(rel)
                            return str(resolved_vol.joinpath(*rel))
                    except OSError:
                        pass
                return "/" + "/".join(rel)
        return s

    @staticmethod
    async def _terminate_and_reap(
        proc: asyncio.subprocess.Process, wait_timeout: float = 2.0
    ) -> None:
        """Kill a timed-out or cancelled child process and reap it to prevent zombie leaks."""
        if proc.returncode is None:
            try:
                proc.kill()
            except ProcessLookupError:
                pass
        try:
            await asyncio.shield(asyncio.wait_for(proc.wait(), timeout=wait_timeout))
        except (asyncio.TimeoutError, ProcessLookupError, OSError):
            pass

    async def execute_applescript(
        self,
        script: str,
        args: Optional[Sequence[str]] = None,
        timeout: Optional[float] = None,
    ) -> str:
        """Execute an AppleScript safely with argv parameter passing and timeout.

        Args:
            script: AppleScript source (passed via stdin using `osascript -`).
            args: Positional string arguments delivered to `on run argv`.
            timeout: Timeout in seconds (defaults to self.default_timeout).

        Returns:
            Stripped stdout string from osascript.
        """
        effective_timeout = timeout if timeout is not None else self.default_timeout
        cmd = ["osascript", "-"]
        if args:
            cmd.extend(str(a) for a in args)

        async with self._get_loop_lock():
            process = await asyncio.create_subprocess_exec(
                *cmd,
                stdin=asyncio.subprocess.PIPE,
                stdout=asyncio.subprocess.PIPE,
                stderr=asyncio.subprocess.PIPE,
            )

            try:
                stdout, stderr = await asyncio.wait_for(
                    process.communicate(input=script.encode("utf-8")),
                    timeout=effective_timeout,
                )
            except asyncio.TimeoutError:
                await self._terminate_and_reap(process, wait_timeout=5.0)
                raise AppleScriptTimeoutError(
                    f"AppleScript timed out after {effective_timeout}s. "
                    "Check if Microsoft Word/Excel is showing a modal dialog or "
                    "waiting for macOS Automation permission."
                )
            except asyncio.CancelledError:
                await self._terminate_and_reap(process, wait_timeout=2.0)
                raise

        if process.returncode != 0:
            error_msg = stderr.decode("utf-8", errors="replace").strip()
            if "-1743" in error_msg or "Not authorized to send Apple events" in error_msg:
                raise PermissionError(
                    f"macOS Automation permission denied (-1743): {error_msg}. "
                    "Enable access in System Settings > Privacy & Security > Automation."
                )
            raise RuntimeError(f"AppleScript execution failed: {error_msg}")

        return stdout.decode("utf-8", errors="replace").rstrip("\r\n")

    def get_app_bundle_info(self, app_name: str) -> Dict[str, Any]:
        """Inspect an Office app's Info.plist without launching it."""
        candidates = [
            Path("/Applications") / f"{app_name}.app",
            Path.home() / "Applications" / f"{app_name}.app",
        ]
        for app_path in candidates:
            plist_path = app_path / "Contents" / "Info.plist"
            if plist_path.exists():
                try:
                    with open(plist_path, "rb") as f:
                        plist = plistlib.load(f)
                    return {
                        "installed": True,
                        "path": str(app_path),
                        "version": str(plist.get("CFBundleShortVersionString", "unknown")),
                        "build": str(plist.get("CFBundleVersion", "unknown")),
                        "bundle_id": str(plist.get("CFBundleIdentifier", "")),
                    }
                except Exception as exc:
                    return {
                        "installed": True,
                        "path": str(app_path),
                        "version": "unknown",
                        "build": "unknown",
                        "error": str(exc),
                    }
        return {"installed": False, "path": None, "version": None, "build": None}

    async def is_app_running(self, app_name: str) -> bool:
        """Check if an app is currently running without launching it or needing System Events."""
        script = """
        on run argv
            set appName to item 1 of argv
            return (application appName is running) as text
        end run
        """
        try:
            res = await self.execute_applescript(script, args=[app_name], timeout=5.0)
            return res.lower() == "true"
        except Exception as exc:
            logger.warning(f"Could not check running state for {app_name}: {exc}")
            return False

    async def get_office_version_info(self) -> Dict[str, Any]:
        """Return non-intrusive version & status info for Word, Excel, and PowerPoint in 1 osascript call."""
        word_info = self.get_app_bundle_info(self.word_app)
        excel_info = self.get_app_bundle_info(self.excel_app)
        ppt_info = self.get_app_bundle_info(self.powerpoint_app)

        if any(i["installed"] for i in (word_info, excel_info, ppt_info)):
            script = """
            on run argv
                set us to character id 31
                set outFlags to {}
                repeat with appName in argv
                    set flagStr to "false"
                    if (appName as text) is not "" then
                        try
                            set flagStr to (application (appName as text) is running) as text
                        on error
                            set flagStr to "false"
                        end try
                    end if
                    set end of outFlags to flagStr
                end repeat
                set prevDelims to AppleScript's text item delimiters
                set AppleScript's text item delimiters to us
                set joined to outFlags as text
                set AppleScript's text item delimiters to prevDelims
                return joined
            end run
            """
            try:
                raw = await self.execute_applescript(
                    script,
                    args=[
                        self.word_app if word_info["installed"] else "",
                        self.excel_app if excel_info["installed"] else "",
                        self.powerpoint_app if ppt_info["installed"] else "",
                    ],
                    timeout=10.0,
                )
                parts = raw.strip().split(_US)
                w_run, e_run, p_run = (parts + ["false", "false", "false"])[:3]
            except Exception:
                w_run = e_run = p_run = "false"
            word_info["running"] = word_info["installed"] and w_run.lower() == "true"
            excel_info["running"] = excel_info["installed"] and e_run.lower() == "true"
            ppt_info["running"] = ppt_info["installed"] and p_run.lower() == "true"
        else:
            word_info["running"] = False
            excel_info["running"] = False
            ppt_info["running"] = False

        return {
            "word": word_info,
            "excel": excel_info,
            "powerpoint": ppt_info,
        }

    @staticmethod
    def _verify_live_inplace_write_path(posix_path: str, label: str) -> str:
        """Validate a live Office document/workbook full path against write fences, safely handling cloud URLs."""
        from utils.validators import assert_safe_write_path, is_write_restricted_to_project_dir

        if posix_path.lower().startswith(("http://", "https://")):
            if is_write_restricted_to_project_dir():
                raise PermissionError(
                    f"Refusing to save cloud-hosted file '{label}' ({posix_path}) in-place while "
                    "M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR is enabled. Save to an explicit path inside "
                    "the active Project Working Folder or disable M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR."
                )
            return posix_path
        return str(assert_safe_write_path(Path(posix_path)))

    async def _open_via_launchservices(
        self,
        app_name: str,
        resolved: Path,
        activate: bool = False,
    ) -> None:
        """Open a trusted Project Working Folder file via macOS LaunchServices (`/usr/bin/open`).

        LaunchServices grants the sandboxed Office app a security-scoped token for that exact file
        so macOS does not show a Grant Access dialog. ONLY invoked for files strictly inside the
        active client/Bionic Project Working Folder.
        """
        from utils.validators import get_background_mode

        bg_mode = get_background_mode()
        effective_activate = bool(activate) and bg_mode == "off"
        cmd = ["/usr/bin/open"]
        if not effective_activate:
            cmd.append("-g")
            if bg_mode != "off":
                cmd.append("-j")
        cmd.extend(["-a", app_name, str(resolved)])
        proc = await asyncio.create_subprocess_exec(
            *cmd,
            stdout=asyncio.subprocess.PIPE,
            stderr=asyncio.subprocess.PIPE,
        )
        try:
            _, stderr_bytes = await asyncio.wait_for(proc.communicate(), timeout=15.0)
        except asyncio.TimeoutError as exc:
            await self._terminate_and_reap(proc, wait_timeout=2.0)
            raise AppleScriptTimeoutError(
                f"LaunchServices open timed out after 15.0s for '{resolved.name}'."
            ) from exc
        except asyncio.CancelledError:
            await self._terminate_and_reap(proc, wait_timeout=2.0)
            raise
        if proc.returncode != 0:
            err_txt = stderr_bytes.decode("utf-8", errors="replace").strip()
            raise RuntimeError(f"LaunchServices open failed ({proc.returncode}): {err_txt}")
