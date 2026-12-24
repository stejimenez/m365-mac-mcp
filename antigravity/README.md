# Google Antigravity Suite (`m365-mac-mcp` Frontier Plugins, Settings Apps & `/sjr-agwsofficeinit`)

Everything needed to install, configure, initialize, and stress-test **Microsoft 365 for Mac MCP (`m365-mac-mcp`)** on **Google Antigravity** from scratch.

## Folder Contents

```text
antigravity/
├── README.md                                  # Complete setup, workspace init, settings UI, and stress-test guide
├── install.py                                 # Zero-dependency installer/updater for plugins, Settings Apps, and skill
├── ANTIGRAVITY_STRESS_TEST_SUITE.md           # Canonical 9-Phase / 13-Chat / 92-Endpoint Workspace-scoped stress test
├── plugins/
│   ├── excel-365-mac-mcp-sjr/                 # Sjr Excel 365 Mac MCP (34 Frontier+Compact tools + Excel MCP Settings UI)
│   │   ├── plugin.json
│   │   ├── README.md
│   │   ├── mcp_config.example.json
│   │   ├── assets/logo.svg
│   │   └── app/                               # Dedicated Antigravity left-panel & side-pane Settings MCP App
│   │       ├── server.py
│   │       ├── settings_core.py
│   │       └── app.html
│   └── word-ppt-365-mcp-sjr/                  # Sjr Word and PPT 365 MCP (38 Frontier tools, 50 with CHARTS + Word and PPT MCP Settings UI)
│       ├── plugin.json
│       ├── README.md
│       ├── mcp_config.example.json
│       ├── assets/logo.svg
│       └── app/                               # Dedicated Antigravity left-panel & side-pane Settings MCP App
│           ├── server.py
│           ├── settings_core.py
│           └── app.html
└── skills/
    └── sjr-agwsofficeinit/                    # Global `/sjr-agwsofficeinit` Work Agent Workspace Initializer skill
        ├── SKILL.md
        ├── scripts/init_workspace.py
        └── references/work-agent-templates.md
```

---

## 1. Quick Start: Setup from Scratch

### Step 1: Create the Python Virtual Environment
From the root of the `m365-mac-mcp` repository:

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt -r requirements-frontier.txt
```

*(If you maintain an external runtime venv at `~/runtimes/mcp-servers/office-mac-mcp/.venv`, `antigravity/install.py` auto-detects it automatically.)*

### Step 2: Run the 1-Command Antigravity Installer
```bash
python3 antigravity/install.py
```

What `install.py` does:
- Auto-detects your Python virtual environment and `m365-mac-mcp` repository path (verify anytime with `python3 antigravity/install.py --check`).
- Installs **`Sjr Excel 365 Mac MCP`** into `~/.gemini/config/plugins/excel-365-mac-mcp-sjr/` and **`Sjr Word and PPT 365 MCP`** into `~/.gemini/config/plugins/word-ppt-365-mcp-sjr/`, rendering each `mcp_config.json` atomically at mode `0600`.
- Preserves any existing `env` or `timeoutSeconds` overrides you already saved in `mcp_config.json` (pass `--reset-config` only when you want clean template defaults).
- Installs the global **`/sjr-agwsofficeinit`** skill into `~/.gemini/config/skills/sjr-agwsofficeinit/` so it is always available in any brand-new project folder.

Useful installer flags:
```bash
python3 antigravity/install.py --check          # Inspect installed status & Python package health
python3 antigravity/install.py --dry-run        # Preview target paths without writing files
python3 antigravity/install.py --venv /path     # Point to a custom virtual environment
python3 antigravity/install.py --reset-config   # Reset plugin mcp_config.json env vars to defaults
python3 antigravity/install.py --uninstall      # Remove both plugins and /sjr-agwsofficeinit cleanly
```

### Step 3: Enable Both Plugins in Antigravity
Open **Customizations -> Plugins** in Antigravity (or ask the agent for clickable `customization://excel-365-mac-mcp-sjr` and `customization://word-ppt-365-mcp-sjr` links) and ensure both plugins are **Enabled**:
1. **Sjr Excel 365 Mac MCP** (`M365_MCP_MODE=frontier`, `M365_MCP_PROFILE=EXCEL,COMPACT`, 34 Excel tools + 1 Settings UI tool)
2. **Sjr Word and PPT 365 MCP** (`M365_MCP_MODE=frontier`, `M365_MCP_PROFILE=WORD,POWERPOINT`, 38 Word/PPT tools or 50 with `CHARTS` + 1 Settings UI tool)

Because Antigravity lazy-loads MCP tool schemas on demand, keeping both plugins enabled simultaneously adds zero schema bloat to general conversations.

### Step 4: One-Time macOS TCC Automation Approval
The first time an Antigravity agent calls a live Office tool (`excel_live_*` or `word_live_*`), macOS displays a one-time permission prompt (`"Antigravity" wants access to control "System Events"` and `"Microsoft Excel"` / `"Microsoft Word"`). Click **Allow** once; macOS saves this permanently under `System Settings -> Privacy & Security -> Automation -> Antigravity`.

---

## 2. Initializing a "Work Agent" Workspace (`/sjr-agwsofficeinit`)

Whenever you open a new project folder in Antigravity where you want an autonomous Office 365 or Financial Modeling Work Agent:

1. Open your target project folder as the **Active Workspace** in Antigravity (never use the `m365-mac-mcp` server repository itself as a user deliverable workspace; `/sjr-agwsofficeinit` automatically blocks initializing inside the server repo or OS roots).
2. Type **`/sjr-agwsofficeinit`** in chat (in **English**, **French**, or **Spanish**).
3. Select your preferences in the 1-turn setup prompt:
   - **Work Agent Persona:**
     - **Institutional Finance & Valuation Specialist (`v3.6.2 + Frontier`):** Enforces IFRS / US GAAP / SOX 404 discipline, 4-line institutional `header_metadata`, pure-input `Assumptions` tabs in exact base currency, Smart Halt (`0` tools) when core numeric drivers are missing, Smart Split native style discovery, Smart Hybrid Live-First editing, and 15 to 30 tab Frontier analysis.
     - **Executive M365 Office & Operations Analyst (`Frontier`):** General business spreadsheets, tables, charts, executive Word memos/PDFs, PowerPoint decks, and Frontier large-workbook reads without strict DCF/GAAP halts on casual spreadsheets.
     - **Custom Domain Work Agent:** Injects your custom business role alongside full Frontier and AFK safety guards.
   - **9 Finance Playbooks Toggle (`Yes` / `No`):**
     - Choosing **Yes** routes finance tasks through `check_office_status(working_dir="...", skill_name="...")` as the single source of truth (zero duplicate skill copies and zero Finance skill clutter in non-finance coding workspaces).
     - Choosing **No** skips Finance modeling playbooks while keeping full Office and Frontier capabilities.
   - **Folder Layout (`Flat` vs. `Structured`):**
     - **Flat:** Generates only the hidden `<WORKSPACE>/.agents/rules/work-agent.md` file (100% invisible in Finder so your folder stays clean, and 100% auto-loaded as an always-on rule by Antigravity).
     - **Structured:** Generates hidden `.agents/rules/work-agent.md` plus `inputs/`, `deliverables/`, `templates/`, and a `.gitignore` excluding Office temporary lock files (`~$*`) and `.DS_Store`.
   - **Active Apps:** Full M365 Suite (`Excel + Word + PowerPoint + PDF`) or `Excel-Only`.
4. `/sjr-agwsofficeinit` finishes by calling `check_office_status(working_dir="<WORKSPACE>")` live to register your Workspace folder (enabling zero-prompt `Grant Access`-free live opens inside `<WORKSPACE>`) and confirming installed Office versions.

---

## 3. Left-Panel Settings Apps (`Excel MCP Settings` & `Word and PPT MCP Settings`)

While enabled, each plugin registers a dedicated interactive configuration panel in Antigravity's left sidebar and `+` side-pane menu. Both panels expose all 23 stdio-applicable `M365_MCP_*` environment variables (with `M365_MCP_TRANSPORT=stdio` locked), curated + validated custom `M365_MCP_PROFILE` inputs (strictly keeping `COMPACT` free of charting tools), Multi-Workspace Template Profiles (`m365_template_profiles.json`), and dynamic cross-suite Advanced controls:
- **Excel MCP Settings** (`open_excel_mcp_settings`): Configure `M365_MCP_MODE` (`frontier` / `standard`), `M365_MCP_PROFILE` (`EXCEL,COMPACT` 34 tools, `EXCEL` 59 tools, `EXCEL,WORD`, `EXCEL,WORD,CHARTS`, `EXCEL,POWERPOINT`, `EXCEL,POWERPOINT,CHARTS`, `EXCEL,WORD,POWERPOINT`, `COMPACT`, `FULL`, or custom), `M365_MCP_BACKGROUND_MODE` (`no_focus` / `strict` / `off`), `M365_MCP_LIVE_SYNC`, `M365_MCP_FORMULA_GUARD`, `M365_MCP_EXCEL_TEMPLATE`, timeouts, write fences, cross-suite Word/PPT controls, and optional `M365_MCP_DEBUG_LOG`.
- **Word and PPT MCP Settings** (`open_word_ppt_mcp_settings`): Configure `M365_MCP_MODE`, `M365_MCP_PROFILE` (`WORD,POWERPOINT` 38 tools, `WORD,POWERPOINT,CHARTS` 50 tools, `WORD` 30 tools, `WORD,CHARTS` 36 tools, `POWERPOINT` 9 tools, `POWERPOINT,CHARTS` 15 tools, `COMPACT`, `FULL`, or custom), `M365_MCP_BACKGROUND_MODE`, corporate `.dotx`/`.potx` template directories, timeouts, cross-suite Excel controls, and debug logging.

After clicking **Save** in either Settings panel, click **Restart** (or toggle Off -> On) on that plugin under **MCP Servers** so the updated environment variables take effect.

> **Tip on `M365_MCP_BACKGROUND_MODE`:** The fresh-install default `no_focus` prevents Excel and Word from stealing OS keyboard focus or flashing windows while the agent calculates in the background. If you want live Excel and Word windows to appear visibly in front during interactive demos or visual stress testing, switch `M365_MCP_BACKGROUND_MODE` to `off` in the Settings panel.

---

## 4. Running the Antigravity Stress-Test Suite

Open [`ANTIGRAVITY_STRESS_TEST_SUITE.md`](./ANTIGRAVITY_STRESS_TEST_SUITE.md) for the complete **9-Phase (0A-0D Baseline + 1-8 Institutional) / 13-Chat** validation battery covering all **92 endpoints** strictly inside your initialized `<WORKSPACE>` folder.
