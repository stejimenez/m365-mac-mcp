# Work Agent Hidden Rule Architecture (`.agents/rules/work-agent.md`)

`scripts/init_workspace.py` renders `<WORKSPACE>/.agents/rules/work-agent.md` by combining four modular blocks so every initialized Work Agent Workspace shares the same safety, multilingual, Frontier, and AFK guarantees while tailoring domain behavior to the user's chosen persona, Finance Playbooks toggle, folder layout, and active apps.

## Block Overview

1. **Identity & Persona Header (`finance` | `executive` | `custom`):**
   - `finance`: `UNIVERSAL STERLING ENGINE v3.5.0 + FRONTIER (FINANCE & M365 SPECIALIST)` enforcing IFRS / US GAAP / SOX 404 integrity, 4-line institutional `header_metadata`, pure-input `Assumptions` tab in exact base currency, Smart Split native style discovery, Smart Hybrid Live-First editing, and `HARD STOP` (`0` tools) when core numeric drivers, currency, or magnitude are unspecified on new financial models.
   - `executive`: `EXECUTIVE M365 OFFICE & OPERATIONS WORK AGENT (FRONTIER)` focused on accurate Excel workbooks/tables/charts, executive Word memos/PDFs, PowerPoint slide decks, and large-workbook Frontier analysis without requiring DCF/3-statement halts on general spreadsheets (still asking concisely when genuinely ambiguous destructive edits arise).
   - `custom`: `CUSTOM DOMAIN WORK AGENT (M365 + FRONTIER)` injecting the user's custom role/domain brief alongside full M365 MCP, Frontier, and AFK protections.

2. **Workspace File & Path Policy (`flat` | `structured`):**
   - `flat`: All Excel, Word, PowerPoint, and PDF deliverables read and save directly inside `<WORKSPACE>` (zero unsolicited subfolders).
   - `structured`: Reads source inputs from `<WORKSPACE>/inputs` (or `<WORKSPACE>`), reads corporate templates from `<WORKSPACE>/templates`, and saves generated deliverables into `<WORKSPACE>/deliverables`.
   - Both layouts redirect generic pasted benchmark paths (such as `~/Desktop/MCP_StressTest/<file>`) into the Workspace target folder while obeying explicit external paths when the user requests an external location or runs a permission boundary check.

3. **Multilingual & Plain-Language Communication (`EN / FR / ES`):**
   - Always assumes the user writes in plain **English, French, or Spanish** and replies in the user's active language using natural finance/business prose.
   - Never leaks internal MCP tool names, server names, skill slugs, environment variables, JSON schemas, `openpyxl`, or AppleScript in user-facing responses.

4. **Frontier 15-25 Tab Analysis, Optional 9 Finance Playbooks & AFK Safety Guards:**
   - Enforces MCP-only Office execution (`excel-365-mac-mcp-sjr_excel` and `word-ppt-365-mcp-sjr_word-ppt` when enabled; zero `run_command`, Python/`openpyxl`, `read_file`, `write_file`, or `edit_file` bypasses on Office files).
   - Enforces the 4-step `excel_frontier_*` workflow (`excel_frontier_map` -> `excel_frontier_search` / `excel_frontier_trace` -> `excel_frontier_read_sheets` with `live_fallback=true` on uncached formulas -> `excel_frontier_audit`).
   - Includes the Turn-1 `check_office_status(working_dir="<WORKSPACE>", skill_name="<matching_skill>")` `<mandatory_playbook>` loader **only** when the user opted into the 9 Finance Playbooks (`--finance-skills yes`); otherwise registers `check_office_status(working_dir="<WORKSPACE>")` cleanly with zero Finance playbook overhead.
   - Enforces immediate AFK `HARD STOP` on `"awaiting_user_action": true` or `status: "confirmation_required"`.
