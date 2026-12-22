---
name: sjr-agwsofficeinit
description: >-
  Initialize an Antigravity "Work Agent" Workspace for Microsoft 365 for Mac
  (`m365-mac-mcp` Excel, Word, PowerPoint, and PDF in Frontier Mode) with a
  hidden `.agents/rules/work-agent.md` rule file, optional Finance Playbooks
  routing, optional structured folders, and live Office MCP verification. Also
  triggered by the `/sjr-agwsofficeinit` slash command.
---

# Office 365 Work Agent Workspace Initializer (`sjr-agwsofficeinit`)

Initialize the active Antigravity Workspace as a dedicated Microsoft 365 Work Agent environment (`Excel`, `Word`, `PowerPoint`, and `PDF`) powered by `m365-mac-mcp` in Frontier Mode.

## Language & Communication Floor

- **Multilingual (`EN / FR / ES`):** Detect the user's language (English, French, or Spanish) and conduct every question, confirmation, and summary in that same language.
- **Plain Domain Language:** Keep user-facing prompts and summaries concise and free of internal developer jargon unless reporting plugin installation fixes.

---

## Step 1: Pre-Flight Workspace Safety & Existing-Rule Inspection

1. Identify the target `<WORKSPACE>` path from `Active Workspaces` in `<user_information>` (if multiple workspaces are mounted, ask the user which workspace folder to initialize before touching any file).
2. Run the zero-dependency inspection check (resolving `<SKILL_DIR>` to this `SKILL.md`'s parent directory):
   ```bash
   python3 "<SKILL_DIR>/scripts/init_workspace.py" --inspect --workspace "<WORKSPACE>"
   ```
3. **Hard Stop Conditions (Exit Code `2`):**
   - If `--inspect` reports `HARD_STOP_MCP_SERVER_REPO` (the folder contains `src/m365_mac_mcp_server.py`) or `HARD_STOP_UNSAFE_ROOT` (`$HOME`, `/`, `/tmp`, or system tree), **stop immediately**: explain in 1-2 sentences that `/sjr-agwsofficeinit` initializes end-user Work Agent workspaces rather than the `m365-mac-mcp` server repository or OS roots, and make zero edits.

---

## Step 2: 1-Turn Interactive Configuration Wizard (`ask_question`)

Unless the user already specified all choices inline in their prompt, call `ask_question` **once** (translating question text and options into the user's language: English, French, or Spanish) covering:

1. **Work Agent Persona (`persona`):**
   - `(Recommended) Institutional Finance & Valuation Specialist (v3.5.0 + Frontier)`: IFRS / US GAAP / SOX 404 discipline, 4-line `header_metadata`, pure-input `Assumptions` tab, Smart Halt (`0` tools) on missing numeric model drivers, Smart Split native style discovery, Smart Hybrid Live-First editing, and 15 to 30 tab Frontier analysis.
   - `Executive M365 Office & Operations Analyst (Frontier)`: Clean Excel spreadsheets/tables/charts, Word memos/PDFs, PowerPoint slide decks, 15-25 tab Frontier reads, and AFK `HARD STOP` safety without strict DCF/GAAP modeling halts on casual workbooks.
   - `Custom Domain Work Agent`: Custom business role layered onto the `m365-mac-mcp` Frontier and AFK safety floor.
2. **9 Finance Playbooks (`finance_skills`):**
   - `(Recommended) Yes: Enable the 9 live Finance Playbooks on demand via check_office_status(skill_name=...)`: Single source of truth on the MCP server with zero duplicate skill files and zero Finance skill noise in non-finance coding workspaces.
   - `No: General M365 Office & Frontier tools only`: Skip Finance modeling playbook loading.
3. **Workspace Folder Layout (`layout`):**
   - `(Recommended) Flat Workspace`: Only create hidden `<WORKSPACE>/.agents/rules/work-agent.md` (invisible in Finder); store deliverables directly in `<WORKSPACE>`.
   - `Structured Project Folders`: Create hidden `<WORKSPACE>/.agents/rules/work-agent.md` plus `inputs/`, `deliverables/`, `templates/`, and a `.gitignore` excluding Office temporary lock files (`~$*`) and `.DS_Store`.
4. **Active Office App Scope (`apps`):**
   - `(Recommended) Full M365 Suite (Excel + Word + PowerPoint + PDF)`
   - `Excel-Only Workspace (Excel Frontier + Compact)`

**Follow-up checks (only when applicable):**
- If the user chose `Custom Domain Work Agent` and did not describe the custom role yet, ask one short question for their role title and domain conventions (for example, `"Supply Chain & Inventory Operations Analyst, USD"`).
- If Step 1 `--inspect` reported `existing_hidden_rule: true` (`.agents/rules/work-agent.md`) or `existing_root_agents_md: true` (visible `<WORKSPACE>/AGENTS.md`), confirm whether to:
  1. Overwrite `.agents/rules/work-agent.md` (and optionally archive/remove a duplicate visible root `AGENTS.md` so the folder stays clean in Finder), or
  2. Cancel without modifying existing rules.

---

## Step 3: Scaffold Hidden `.agents/rules/work-agent.md` & Optional Folders

Run [init_workspace.py](./scripts/init_workspace.py) in `--apply` mode (see [work-agent-templates.md](./references/work-agent-templates.md) for the exact rule architecture it renders):

```bash
python3 "<SKILL_DIR>/scripts/init_workspace.py" \
  --apply \
  --workspace "<WORKSPACE>" \
  --persona "<finance|executive|custom>" \
  --finance-skills "<yes|no>" \
  --layout "<flat|structured>" \
  --apps "<full|excel>" \
  --custom-role "<optional custom role summary>" \
  --force
```

*(Pass `--remove-root-agents-md` only when the user explicitly approved migrating and removing an old visible `<WORKSPACE>/AGENTS.md`.)*

Verify the JSON output from `init_workspace.py` confirms `"status": "applied"` and `"rule_bytes"` is well below Antigravity's `24000`-byte per-rule ceiling.

---

## Step 4: Live MCP Connection & Plugin Readiness Check

1. Check the plugin status reported by `init_workspace.py`:
   - If `excel_plugin_installed` is `false` (or `word_ppt_plugin_installed` is `false` when `apps=full`), tell the user to run `python3 "<m365-mac-mcp-repo>/antigravity/install.py"` once to install the plugins.
2. Read the lazy schema `<appDataDir>/mcp/excel-365-mac-mcp-sjr_excel/check_office_status.json` (if present in `<mcp_servers>`) and invoke `call_mcp_tool`:
   - Server: `excel-365-mac-mcp-sjr_excel`
   - Tool: `check_office_status`
   - Arguments: `{"working_dir": "<WORKSPACE>"}`
3. If `excel-365-mac-mcp-sjr_excel` (or `word-ppt-365-mcp-sjr_word-ppt` when `apps=full`) is missing from `<mcp_servers>`, provide clickable Antigravity Customizations links keyed on the exact plugin directory names so the user can enable them live:
   - `[Sjr Excel 365 Mac MCP](customization://excel-365-mac-mcp-sjr)`
   - `[Sjr Word and PPT 365 MCP](customization://word-ppt-365-mcp-sjr)`
4. Output a concise 5-bullet readiness confirmation in the user's language (`EN / FR / ES`):
   - **Workspace Root Registered:** `<WORKSPACE>`
   - **Hidden Rule Active:** `.agents/rules/work-agent.md` (hidden in Finder, auto-loaded by Antigravity on the next turn / new chat)
   - **Persona & Playbooks:** Chosen persona + whether the 9 live Finance Playbooks are enabled
   - **Folder Layout:** Flat or Structured (`inputs/`, `deliverables/`, `templates/`)
   - **Office Connection:** Detected Excel / Word / PowerPoint status, active mode (`frontier`), and background mode (`no_focus` / `off`, editable anytime in **Excel MCP Settings** or **Word and PPT MCP Settings**).
