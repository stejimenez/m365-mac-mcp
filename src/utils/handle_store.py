"""
Shared per-handle asyncio lock, optional ID auto-resolution, and clean-handle eviction
for ExcelController, WordController, and PowerPointController.
"""

from __future__ import annotations

import asyncio
import weakref
from typing import Any, Callable, Dict, Optional

from utils.validators import get_current_session_id


class HandleLockMixin:
    """Event-loop-safe per-handle asyncio.Lock, session-scoped visibility, and bounded handle-store helpers."""

    def _init_handle_locks(self) -> None:
        self._handle_locks_by_loop: "weakref.WeakKeyDictionary[asyncio.AbstractEventLoop, Dict[str, asyncio.Lock]]" = (
            weakref.WeakKeyDictionary()
        )
        self._fallback_handle_locks: Dict[str, asyncio.Lock] = {}

    def _ensure_lock_containers(self) -> None:
        if not hasattr(self, "_handle_locks_by_loop"):
            self._init_handle_locks()

    def _get_handle_lock(self, handle_id: str) -> asyncio.Lock:
        """Return an asyncio.Lock weakly bound to the active event loop for `handle_id`."""
        self._ensure_lock_containers()
        try:
            loop = asyncio.get_running_loop()
        except RuntimeError:
            lock = self._fallback_handle_locks.get(handle_id)
            if lock is None:
                lock = asyncio.Lock()
                self._fallback_handle_locks[handle_id] = lock
            return lock

        per_loop = self._handle_locks_by_loop.get(loop)
        if per_loop is None:
            per_loop = {}
            self._handle_locks_by_loop[loop] = per_loop
        lock = per_loop.get(handle_id)
        if lock is None:
            lock = asyncio.Lock()
            per_loop[handle_id] = lock
        return lock

    def _drop_handle_locks(self, handle_id: str) -> None:
        """Remove cached locks across active event loops when a handle is closed or evicted."""
        if hasattr(self, "_handle_locks_by_loop"):
            for per_loop in self._handle_locks_by_loop.values():
                per_loop.pop(handle_id, None)
        if hasattr(self, "_fallback_handle_locks"):
            self._fallback_handle_locks.pop(handle_id, None)

    @staticmethod
    def _current_session_id() -> Optional[str]:
        return get_current_session_id()

    @staticmethod
    def _entry_visible_to_session(entry: Dict[str, Any]) -> bool:
        """Return True when `entry` belongs to the caller's active MCP session (or direct un-scoped Python calls)."""
        cur_sess = get_current_session_id()
        owner = entry.get("session_id")
        if cur_sess is None and owner is None:
            return True
        return cur_sess == owner

    @classmethod
    def _visible_entries(cls, store: Dict[str, Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
        """Filter a controller handle store to entries owned by the active MCP session."""
        return {
            hid: entry
            for hid, entry in store.items()
            if cls._entry_visible_to_session(entry)
        }

    def _evict_clean_handle(
        self,
        store: Dict[str, Dict[str, Any]],
        max_items: int,
        plural_noun: str,
        save_hint: str,
        on_evict: Optional[Callable[[str, Dict[str, Any]], None]] = None,
    ) -> None:
        """Keep active handle count bounded; never silently destroy dirty unsaved work."""
        while len(store) >= max_items:
            evict_id = next(
                (
                    hid
                    for hid, entry in store.items()
                    if not entry.get("dirty") and self._entry_visible_to_session(entry)
                ),
                None,
            )
            if evict_id is None and self._current_session_id() is None:
                evict_id = next(
                    (hid for hid, entry in store.items() if not entry.get("dirty")),
                    None,
                )
            if evict_id is None:
                raise RuntimeError(
                    f"Maximum active {plural_noun} ({max_items}) reached and all have unsaved edits. "
                    f"{save_hint}"
                )
            entry = store.pop(evict_id)
            self._drop_handle_locks(evict_id)
            if on_evict is not None:
                on_evict(evict_id, entry)

    @classmethod
    def _resolve_optional_handle_id(
        cls,
        store: Dict[str, Dict[str, Any]],
        raw_id: Optional[str],
        not_found_msg: str,
        empty_msg: str,
        multi_msg_fn: Callable[[], str],
    ) -> str:
        """Resolve an optional handle ID within the caller's active MCP session."""
        visible = cls._visible_entries(store)
        if raw_id and str(raw_id).strip():
            hid = str(raw_id).strip()
            if hid not in visible:
                raise ValueError(not_found_msg.format(hid=hid))
            return hid
        if len(visible) == 1:
            return next(iter(visible))
        if not visible:
            raise ValueError(empty_msg)
        raise ValueError(multi_msg_fn())
