# Sjr Excel 365 Mac MCP (`m365-mac-mcp` v3.6.2)

Sjr's `m365-mac-mcp` (Excel Frontier + Compact, 34 tools) for mapping, diffing, auditing, reading, building, formatting, reordering tabs, 1-call live scenario stress-testing, and 1-call live recalculating `.xlsx` and `.xlsm` workbooks on macOS, bundled with its own **Excel MCP Settings** left-panel configuration UI (visible only while this plugin is enabled).

## MCP Servers (`mcp_config.json`)

Installed and rendered automatically by `python3 antigravity/install.py` into `~/.gemini/config/plugins/excel-365-mac-mcp-sjr/mcp_config.json` (mode `0600`).

### 1. `excel` (`excel-365-mac-mcp-sjr_excel`)
- **Command:** `<PYTHON_BIN>` (auto-detected virtual environment Python)
- **Arguments:** `<REPO_ROOT>/src/m365_mac_mcp_server.py`
- **Working Directory:** `<REPO_ROOT>`
- **Timeout:** `90s`
- **Default Environment Variables:**
  - `M365_MCP_MODE=frontier`
  - `M365_MCP_PROFILE=EXCEL,COMPACT`
  - `M365_MCP_LIVE_SYNC=AUTO`
  - `M365_MCP_FORMULA_GUARD=literals_only`
  - `M365_MCP_BACKGROUND_MODE=no_focus`
  - `M365_MCP_APPLESCRIPT_TIMEOUT=30`
  - `M365_MCP_LOG_LEVEL=INFO`

### 2. `settings` (`excel-365-mac-mcp-sjr_settings` / **Excel MCP Settings**)
- **Lifecycle:** Appears in Antigravity's left sidebar (`global`) and `+` side-pane menu (`aux_pane`) only when **Sjr Excel 365 Mac MCP** is enabled, and disappears automatically when this plugin is disabled.
- **Scope:** Configures all 23 stdio-applicable `M365_MCP_*` environment variables (including `M365_MCP_EXCEL_TEMPLATE`, curated + validated custom `M365_MCP_PROFILE` options with `CHARTS` excluded from `COMPACT`, Multi-Workspace Template Profiles, dynamic cross-suite Word/PPT controls, and timeouts) for **Sjr Excel 365 Mac MCP** via native `<select>` pulldowns, writing atomically at mode `0600` (with `.bak` backups) without affecting Bionic, CLI harnesses, or the `m365-mac-mcp` repository.
