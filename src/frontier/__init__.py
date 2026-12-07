"""
Isolated Frontier Mode (M365_MCP_MODE=frontier) for 15 to 25 worksheet workbooks.

This package is only imported and registered when M365_MCP_MODE=frontier is set,
leaving local LLM / Bionic code paths, tool schemas, and defaults untouched.
"""

from __future__ import annotations

import os

VALID_MCP_MODES = ("standard", "frontier")


def get_mcp_mode() -> str:
    """Return validated M365_MCP_MODE ('standard' or 'frontier')."""
    raw = os.environ.get("M365_MCP_MODE", "standard").strip().lower()
    if not raw or raw in ("standard", "local", "default"):
        return "standard"
    if raw == "frontier":
        return "frontier"
    raise ValueError(
        f"Invalid M365_MCP_MODE='{raw}'. Valid values: {', '.join(VALID_MCP_MODES)}."
    )


def is_frontier_mode() -> bool:
    """Return True only when M365_MCP_MODE=frontier is explicitly active."""
    return get_mcp_mode() == "frontier"
