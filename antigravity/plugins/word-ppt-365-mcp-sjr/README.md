# Sjr Word and PPT 365 MCP (`m365-mac-mcp` v3.6.4)

Sjr's `m365-mac-mcp` (Word and PowerPoint Frontier, 38 tools; 50 with `CHARTS`) for creating, reading, styling, native editable classic/`chartEx` charts, and exporting `.docx`, `.pdf`, and `.rtf` documents, live Microsoft Word and PowerPoint automation, and building `.pptx` slide decks on macOS, bundled with its own **Word and PPT MCP Settings** left-panel configuration UI (visible only while this plugin is enabled).

## MCP Servers (`mcp_config.json`)

Installed and rendered automatically by `python3 antigravity/install.py` into `~/.gemini/config/plugins/word-ppt-365-mcp-sjr/mcp_config.json` (mode `0600`).

### 1. `word-ppt` (`word-ppt-365-mcp-sjr_word-ppt`)
- **Command:** `<PYTHON_BIN>` (auto-detected virtual environment Python)
- **Arguments:** `<REPO_ROOT>/src/m365_mac_mcp_server.py`
- **Working Directory:** `<REPO_ROOT>`
- **Timeout:** `60s`
- **Default Environment Variables:**
  - `M365_MCP_MODE=frontier`
  - `M365_MCP_PROFILE=WORD,POWERPOINT`
  - `M365_MCP_BACKGROUND_MODE=no_focus`
  - `M365_MCP_APPLESCRIPT_TIMEOUT=30`
  - `M365_MCP_LOG_LEVEL=WARNING`

### 2. `settings` (`word-ppt-365-mcp-sjr_settings` / **Word and PPT MCP Settings**)
- **Lifecycle:** Appears in Antigravity's left sidebar (`global`) and `+` side-pane menu (`aux_pane`) only when **Sjr Word and PPT 365 MCP** is enabled, and disappears automatically when this plugin is disabled.
- **Scope:** Configures all 23 stdio-applicable `M365_MCP_*` environment variables (including curated `WORD,POWERPOINT,CHARTS` / `WORD,CHARTS` / `POWERPOINT,CHARTS` + validated custom `M365_MCP_PROFILE` options with `CHARTS` excluded from `COMPACT`, corporate templates, Multi-Workspace Template Profiles, dynamic cross-suite Excel controls, and timeouts) for **Sjr Word and PPT 365 MCP** via native `<select>` pulldowns, writing atomically at mode `0600` (with `.bak` backups) without affecting Bionic, CLI harnesses, or the `m365-mac-mcp` repository.
