#!/usr/bin/env python3
"""
Basic smoke tests for Microsoft 365 for Mac MCP (m365-mac-mcp).
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / "src"))


def test_imports():
    """Verify core modules and controllers import cleanly."""
    from controllers.excel_controller import ExcelController
    from controllers.powerpoint_controller import PowerPointController
    from controllers.word_controller import WordController
    from integrations.applescript_bridge import AppleScriptBridge
    from utils.config import Config
    from utils.logger import setup_logger
    from utils.validators import resolve_file_path, validate_cell_ref, validate_range_ref

    assert callable(setup_logger)
    assert callable(resolve_file_path)
    assert validate_cell_ref("B12") == "B12"
    assert validate_range_ref("A1:D10") == "A1:D10"
    assert all((Config, AppleScriptBridge, ExcelController, WordController, PowerPointController))


def test_logger():
    """Verify logger initializes and routes handlers safely."""
    from utils.logger import setup_logger

    logger = setup_logger("test_basic_logger")
    assert logger.handlers
    logger.info("Test log message")


def test_config():
    """Verify configuration loads valid defaults."""
    from utils.config import Config

    cfg = Config()
    assert isinstance(cfg.get("log_level", "INFO"), str)
    assert cfg.get("max_workbooks") >= 1


def test_applescript():
    """Verify AppleScript bridge initializes with shared loop lock support."""
    from integrations.applescript_bridge import AppleScriptBridge

    bridge = AppleScriptBridge()
    assert bridge.excel_app == "Microsoft Excel"
    assert bridge.word_app == "Microsoft Word"


def test_controllers():
    """Verify all three Office controllers initialize cleanly."""
    from controllers.excel_controller import ExcelController
    from controllers.powerpoint_controller import PowerPointController
    from controllers.word_controller import WordController

    ec = ExcelController()
    wc = WordController()
    pc = PowerPointController()
    assert ec.max_workbooks >= 1
    assert wc.max_documents >= 1
    assert pc.max_presentations >= 1


def test_gemini_schema_and_tool_annotations():
    """Verify Gemini-safe schemas (0 anyOf/oneOf/$ref), numeric-safe 2D arrays, and ToolAnnotations."""
    import m365_mac_mcp_server as srv

    tools = srv.mcp._tool_manager._tools
    assert len(tools) >= 80

    def _walk(node):
        if isinstance(node, dict):
            assert "anyOf" not in node, f"Unexpected anyOf in schema: {node}"
            assert "oneOf" not in node, f"Unexpected oneOf in schema: {node}"
            assert "$ref" not in node and "$defs" not in node
            for v in node.values():
                _walk(v)
        elif isinstance(node, list):
            for item in node:
                _walk(item)

    for name, tool in tools.items():
        _walk(tool.parameters)
        ann = getattr(tool, "annotations", None)
        assert ann is not None, f"Missing ToolAnnotations on {name}"
        assert ann.open_world_hint is False

    # save_changes advertises clean 'string' in schema while keeping bool|str at runtime
    for close_name in ("word_live_close", "excel_live_close"):
        prop = tools[close_name].parameters["properties"]["save_changes"]
        assert prop.get("type") == "string"
        assert "anyOf" not in prop

    # 2D cell arrays remain numeric-safe (do not force string-only items)
    for arr_tool in ("add_table", "write_range", "excel_live_write_range"):
        inner_items = tools[arr_tool].parameters["properties"]["data"]["items"]["items"]
        assert inner_items.get("type") != "string"

    # Spot-check readOnlyHint and destructiveHint classification
    for ro in ("check_office_status", "inspect_workbook", "read_range", "excel_live_read_range", "audit_workbook_formulas"):
        assert tools[ro].annotations.read_only_hint is True
        assert tools[ro].annotations.destructive_hint is False
    for dest in ("delete_worksheet", "save_workbook", "excel_live_close"):
        assert tools[dest].annotations.read_only_hint is False
        assert tools[dest].annotations.destructive_hint is True


def test_transport_settings_and_bearer_auth(monkeypatch):
    """Verify stdio default, opt-in Streamable HTTP CLI/env config, loopback guard, and Bearer middleware."""
    import asyncio
    import pytest
    import m365_mac_mcp_server as srv

    for key in (
        "M365_MCP_TRANSPORT",
        "M365_MCP_HOST",
        "M365_MCP_PORT",
        "M365_MCP_HTTP_PATH",
        "M365_MCP_HTTP_STATELESS",
        "M365_MCP_AUTH_TOKEN",
        "M365_MCP_ALLOWED_HOSTS",
        "M365_MCP_ALLOW_UNAUTHENTICATED_REMOTE",
    ):
        monkeypatch.delenv(key, raising=False)

    # Default (zero args/env) stays stdio for Antigravity, Bionic/LM Studio, and CLI clients
    default_cfg = srv._resolve_transport_settings([])
    assert default_cfg["transport"] == "stdio"
    assert default_cfg["host"] == "127.0.0.1"
    assert default_cfg["port"] == 8000
    assert default_cfg["http_path"] == "/mcp"

    # Opt-in streamable-http via CLI flags
    cli_cfg = srv._resolve_transport_settings(
        ["--transport", "streamable-http", "--port", "8765", "--path", "custom-mcp", "--stateless"]
    )
    assert cli_cfg["transport"] == "streamable-http"
    assert cli_cfg["port"] == 8765
    assert cli_cfg["http_path"] == "/custom-mcp"
    assert cli_cfg["stateless_http"] is True

    # Non-loopback bind refused without M365_MCP_AUTH_TOKEN
    with pytest.raises(PermissionError):
        srv._resolve_transport_settings(["--transport", "streamable-http", "--host", "0.0.0.0"])

    # Non-loopback bind allowed when M365_MCP_AUTH_TOKEN is configured
    monkeypatch.setenv("M365_MCP_AUTH_TOKEN", "secret-test-token")
    monkeypatch.setenv("M365_MCP_ALLOWED_HOSTS", "mac.example.ts.net")
    remote_cfg = srv._resolve_transport_settings(["--transport", "streamable-http", "--host", "0.0.0.0"])
    assert remote_cfg["auth_token"] == "secret-test-token"
    sec = srv._build_transport_security(remote_cfg["host"], remote_cfg["allowed_hosts"])
    assert sec is not None
    assert "mac.example.ts.net" in sec.allowed_hosts
    assert "mac.example.ts.net:*" in sec.allowed_hosts
    assert "127.0.0.1:*" in sec.allowed_hosts
    assert "https://mac.example.ts.net" in sec.allowed_origins
    assert "http://mac.example.ts.net" in sec.allowed_origins
    assert "http://localhost:*" in sec.allowed_origins

    # LAN IP host without M365_MCP_ALLOWED_HOSTS still enables DNS-rebinding & Origin protection
    lan_sec = srv._build_transport_security("192.168.1.50", [])
    assert lan_sec is not None
    assert "192.168.1.50:*" in lan_sec.allowed_hosts
    assert "http://192.168.1.50:*" in lan_sec.allowed_origins

    # Bearer middleware rejects missing/invalid tokens and accepts valid token (case-insensitive scheme)
    async def _ok_app(scope, receive, send):
        await send({"type": "http.response.start", "status": 200, "headers": []})
        await send({"type": "http.response.body", "body": b"ok"})

    mw = srv._BearerAuthMiddleware(_ok_app, "secret-test-token")

    async def _call(headers):
        sent = []

        async def _send(msg):
            sent.append(msg)

        await mw({"type": "http", "headers": headers}, None, _send)
        return sent[0]["status"]

    assert asyncio.run(_call([])) == 401
    assert asyncio.run(_call([(b"authorization", b"Bearer wrong")])) == 401
    assert asyncio.run(_call([(b"authorization", b"Bearer secret-test-token")])) == 200
    assert asyncio.run(_call([(b"authorization", b"bearer secret-test-token")])) == 200
