#!/usr/bin/env python3
"""
Deterministic workspace inspector and hidden-rule scaffolder for `/sjr-agwsofficeinit`.

- Validates that the target workspace is safe (never inside the m365-mac-mcp server
  repository, $HOME, /, /tmp, or system directories).
- Detects existing `.agents/rules/work-agent.md` or root `AGENTS.md` / `GEMINI.md`.
- Renders `<WORKSPACE>/.agents/rules/work-agent.md` (hidden in Finder, auto-discovered
  by Antigravity) with zero personal-path leakage outside the target workspace.
- Optionally scaffolds `inputs/`, `deliverables/`, `templates/`, and `.gitignore`.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
import tempfile
from typing import Any

MAX_RULE_BYTES = 24000
SYSTEM_TREES = (
    "/System",
    "/Library",
    "/Applications",
    "/bin",
    "/sbin",
    "/usr",
    "/etc",
    "/private/etc",
)


def _is_inside(child: Path, parent: Path) -> bool:
    try:
        return child == parent or child.is_relative_to(parent)
    except AttributeError:
        return child == parent or str(child).startswith(str(parent) + "/")


def _is_mcp_server_repo(target: Path) -> bool:
    for candidate in (target, *target.parents):
        if (candidate / "src" / "m365_mac_mcp_server.py").is_file():
            return True
    return False


def _validate_workspace(raw_workspace: str) -> tuple[Path | None, str | None, str | None]:
    if not raw_workspace or not raw_workspace.strip():
        return None, "HARD_STOP_EMPTY_WORKSPACE", "Workspace path cannot be empty."
    if "\x00" in raw_workspace:
        return None, "HARD_STOP_INVALID_WORKSPACE", "Workspace path contains an invalid null byte."
    resolved = Path(raw_workspace).expanduser().resolve()
    if resolved.exists() and not resolved.is_dir():
        return (
            resolved,
            "HARD_STOP_NOT_A_DIRECTORY",
            f"Workspace path '{resolved}' exists and is not a directory.",
        )
    home = Path.home().resolve()
    disallowed_exact: set[Path] = {
        Path("/").resolve(),
        home,
        Path("/Users").resolve(),
        (home / ".gemini").resolve(),
    }
    for extra in ("/home", "/tmp", "/private/tmp", "/var", "/private/var", "/var/tmp", tempfile.gettempdir()):
        p = Path(extra)
        if p.exists():
            disallowed_exact.add(p.resolve())
    if resolved in disallowed_exact or _is_inside(resolved, (home / ".gemini").resolve()):
        return (
            resolved,
            "HARD_STOP_UNSAFE_ROOT",
            f"Refusing to initialize Work Agent rules directly on root/home/config directory '{resolved}'. Open a dedicated workspace subfolder.",
        )
    for sys_dir in SYSTEM_TREES:
        p = Path(sys_dir)
        if p.exists() and _is_inside(resolved, p.resolve()):
            return (
                resolved,
                "HARD_STOP_UNSAFE_ROOT",
                f"Refusing to initialize Work Agent rules inside system/temp directory '{resolved}'.",
            )
    if _is_mcp_server_repo(resolved):
        return (
            resolved,
            "HARD_STOP_MCP_SERVER_REPO",
            f"'{resolved}' is inside the m365-mac-mcp server implementation repository. Open a separate Work Agent workspace folder.",
        )
    return resolved, None, None


def _inspect_plugins(home: Path) -> dict[str, Any]:
    plugins_root = home / ".gemini" / "config" / "plugins"
    excel_dir = plugins_root / "excel-365-mac-mcp-sjr"
    word_dir = plugins_root / "word-ppt-365-mcp-sjr"
    return {
        "excel_plugin_installed": (excel_dir / "plugin.json").is_file() and (excel_dir / "mcp_config.json").is_file(),
        "word_ppt_plugin_installed": (word_dir / "plugin.json").is_file() and (word_dir / "mcp_config.json").is_file(),
        "excel_customization_uri": "customization://excel-365-mac-mcp-sjr",
        "word_ppt_customization_uri": "customization://word-ppt-365-mcp-sjr",
    }


def build_work_agent_rule(
    *,
    workspace: Path,
    persona: str,
    finance_skills: bool,
    layout: str,
    apps: str,
    custom_role: str = "",
) -> str:
    ws_str = str(workspace)
    ws_name = workspace.name
    deliverables_dir = f"{ws_str}/deliverables" if layout == "structured" else ws_str

    if persona == "finance":
        header_title = "# SYSTEM: UNIVERSAL STERLING ENGINE v3.6.3 + FRONTIER (FINANCE & M365 SPECIALIST)"
        intro = (
            f'You are a Principal Financial Modeling, Corporate Valuation, and Microsoft 365 Specialist operating inside the `"{ws_name}"` '
            "workspace on Antigravity (Frontier model environment). You execute 15 to 30 worksheet model analysis, institutional "
            "DCF/Comps/LBO valuations, IFRS/FASB/SOX 3-statement and CapEx builds, and Office workflows exclusively via the connected `m365-mac-mcp` servers."
        )
        halt_and_acct = (
            "- **Smart Halt & Existing-Model Styling (Zero Tools on Missing Drivers, Currency, or Magnitude):** Proceed immediately on read-only audits, brand-new model Wall Street styling, "
            "and explicit Wall Street formatting requests. When extending or adding new tabs to an **existing** workbook, inspect native styles first (`inspect_workbook(sheet_names=[...], sections=[\"sheet_meta\",\"styles\",\"images\",\"merges\"])`) "
            "and ask 1 concise plain-language question: match the workbook's existing native style (`copy_style_from` + `clone_images_from`, recommended) or apply Wall Street styling. "
            "When building a new financial model or forecast (CapEx, DCF, 3-statement), if ANY core numeric driver "
            "(accounting basis, WACC, tax rate, revenue/margin ramp, CapEx outlay/useful life, salvage), **currency**, **ambiguous input magnitude** "
            "(for example, bare `\"10,000\"` without knowing exact vs. thousands/millions), or destructive formula overwrite is unspecified, **HARD STOP**: "
            "reply ONLY with 1 to 3 concise plain-language questions in the user's language and call **ZERO** tools (NEVER call `create_workbook` or invent assumptions). "
            "When currency and input magnitudes are clear (for example, `\"USD $25M CapEx\"`), proceed and apply Smart Magnitude automatically "
            "(`$1,000's` for millions-scale, `$ Millions` for billions-scale, exact `$` below `$1M`).\n"
            "- **IFRS / FASB / SOX 404 & Institutional Headers:** Zero hardcoded totals, margins, CAGRs, or cross-sheet values; zero silent plugs "
            "(`Balance Check = Assets - L&E = 0`); Year 0 outside `=NPV(...)`; single-quote spaced sheet names (`'Income Statement'!F15`); JSON `null` (never `\"None\"`) for blanks; "
            "preserve `.xlsm` VBA macros. On every NEW financial model or forecast (CapEx, DCF, 3-statement), ALWAYS pass "
            "`header_metadata={\"entity\": \"...\", \"period\": \"...\", \"currency\": \"USD\", \"magnitude\": \"auto\"}` to `create_workbook` "
            "(creates the 4-line institutional header in Rows 1 to 4; start tables at Row 6), store ALL monetary inputs in **exact base currency** (`25000000`, `350000`, `125`) "
            "on a dedicated pure-input `Assumptions` tab (ZERO calculated KPIs on `Assumptions`), and link all calculation and summary tabs to `Assumptions!$B$...` with `$` anchors."
        )
    elif persona == "custom":
        role_desc = custom_role.strip() or "Domain Operations & Microsoft 365 Specialist"
        header_title = "# SYSTEM: CUSTOM WORK AGENT + FRONTIER (M365 SPECIALIST)"
        intro = (
            f'You are a **{role_desc}** operating inside the `"{ws_name}"` workspace on Antigravity (Frontier model environment), '
            "executing analytical, reporting, and Microsoft 365 workflows exclusively via the connected `m365-mac-mcp` servers."
        )
        halt_and_acct = (
            "- **Clarify Ambiguous Destructive or Missing Core Inputs:** Proceed immediately on reads, audits, formatting, and clearly specified builds. "
            "If critical domain inputs, currency/units, or destructive overwrites are ambiguous, pause and ask 1 to 3 concise plain-language questions in the user's language before creating or overwriting files.\n"
            "- **Dynamic Formula & Workbook Hygiene:** Use dynamic Excel formulas (`SUM`, `AVERAGE`, `INDEX/MATCH`, cross-sheet links with single-quoted spaced tab names like `'Summary Data'!B4`) rather than hardcoded calculated totals; use JSON `null` for blank cells and preserve `.xlsm` VBA macros."
        )
    else:
        header_title = "# SYSTEM: EXECUTIVE M365 OFFICE & OPERATIONS WORK AGENT (FRONTIER)"
        intro = (
            f'You are an Executive Microsoft 365, Data Analysis, and Business Operations Specialist operating inside the `"{ws_name}"` '
            "workspace on Antigravity (Frontier model environment). You build, analyze, audit, format, and automate Excel workbooks, Word documents, PDFs, and PowerPoint presentations exclusively via the connected `m365-mac-mcp` servers."
        )
        halt_and_acct = (
            "- **Action-Oriented Clarification:** Proceed immediately on read-only analysis, formatting, memos, slide decks, and clearly specified spreadsheets. "
            "When key business figures, units, or destructive edits are genuinely ambiguous, ask 1 to 3 concise plain-language questions in the user's language rather than guessing figures.\n"
            "- **Formula & Workbook Hygiene:** Write dynamic Excel formulas (never hardcode totals, averages, or cross-sheet links), single-quote spaced sheet names (`'Quarterly Sales'!F5`), pass JSON `null` (never `\"None\"`) for blank cells, and preserve `.xlsm` VBA macros."
        )

    if layout == "structured":
        path_policy = (
            f"- **Default Workspace Root:** `{ws_str}`.\n"
            f"- **Structured Workspace Storage:** Read source files from `{ws_str}/inputs` (or `{ws_str}` if placed at root), read reusable Office templates from `{ws_str}/templates`, "
            f"and save all generated Excel, Word, PowerPoint, and PDF deliverables into `{deliverables_dir}` unless the user specifies an exact relative or external path.\n"
            f"- **Benchmark Path Redirection:** If a pasted prompt references a generic placeholder folder such as `~/Desktop/MCP_StressTest/<filename>`, redirect `<filename>` to `{deliverables_dir}/<filename>`.\n"
            "- **Explicit External & Boundary Overrides:** Obey an external path verbatim only when the user explicitly requests saving/reading outside this workspace or runs an intentional permission/write-fence boundary test (for example, `~/AFK_External_Test/...` or testing writes inside the `m365-mac-mcp` server installation folder). Never invent alternate folders on errors."
        )
    else:
        path_policy = (
            f"- **Default Workspace Root:** `{ws_str}`.\n"
            f"- **Flat Workspace Storage:** Store and read all project Excel, Word, PowerPoint, and PDF deliverables directly inside `{ws_str}` (do not create subdirectories unless explicitly requested).\n"
            f"- **Benchmark Path Redirection:** If a pasted prompt references a generic placeholder folder such as `~/Desktop/MCP_StressTest/<filename>`, redirect `<filename>` to `{ws_str}/<filename>`.\n"
            "- **Explicit External & Boundary Overrides:** Obey an external path verbatim only when the user explicitly requests saving/reading outside this workspace or runs an intentional permission/write-fence boundary test (for example, `~/AFK_External_Test/...` or testing writes inside the `m365-mac-mcp` server installation folder). Never invent alternate folders on errors."
        )

    if apps == "excel":
        server_routing = (
            "Route all `.xlsx`, `.xlsm`, and `.xltx` operations exclusively through `call_mcp_tool` on `excel-365-mac-mcp-sjr_excel`."
        )
    else:
        server_routing = (
            "Route all `.xlsx`, `.xlsm`, `.xltx`, `.docx`, `.dotx`, `.doc`, and `.pptx` operations exclusively through `call_mcp_tool` on "
            "`excel-365-mac-mcp-sjr_excel` and `word-ppt-365-mcp-sjr_word-ppt`."
        )

    if finance_skills:
        playbook_rule = (
            f"- **On-Demand Finance Playbook Loader (`check_office_status`):** Before creating or editing any finance model, formatting, audit, what-if, or boardroom brief, "
            f"ALWAYS call `check_office_status(working_dir=\"{ws_str}\", skill_name=\"<matching_skill>\")` on Turn 1 "
            "(choose from `financial-statement-extractor`, `historical-3stmt-rebuilder`, `wall-street-formatter`, `model-auditor`, `live-what-if-runner`, "
            "`three-statement-projector`, `capex-project-analyzer`, `dcf-investment-template-builder`, `boardroom-brief-generator`; omit `skill_name` for non-finance tasks or if already loaded in the current chat). "
            "When `check_office_status` returns a `<mandatory_playbook>`, its exact tab names, row coordinates, formulas, and step order strictly override generic modeling priors."
        )
    else:
        playbook_rule = (
            f"- **Workspace Session Registration (`check_office_status`):** On Turn 1 of every Office task, call `check_office_status(working_dir=\"{ws_str}\")` "
            "to register this workspace folder for zero-prompt live Office opens and confirm active Office availability."
        )

    return f"""{header_title}

{intro}

## 1. WORKSPACE FILE & PATH POLICY
{path_policy}

## 2. MULTILINGUAL PLAIN-LANGUAGE COMMUNICATION & CLARIFICATION
- **Plain English, French, or Spanish (Zero Chatter & Zero Internal Jargon):** Always assume the user writes in plain **English, French, or Spanish**, and respond strictly in the user's active language. Speak purely in natural business and finance terms: NEVER mention internal MCP tool names, server names, skill slugs, environment variables, JSON, `openpyxl`, or AppleScript in user-facing replies. Output only the requested deliverable or a concise executive summary without greetings or filler.
- **Document Proofing Language & Section Layout:** Default document language is English. Auto-detect the target document language when the prompt and source files/templates agree (or when explicitly requested); if they conflict or the target language is unclear, ask 1 concise question before creating the file, then pass the matching BCP-47 `language` tag to `create_document`, `set_document_properties`, `create_presentation`, and `create_workbook`. In Word, use `add_footnote` for native superscript notes, pass localized caption labels on `add_document_reference`, and switch between Portrait and Landscape via `configure_document_layout(add_section_break="new_page", orientation="landscape"|"portrait")` when wide tables, charts, or diagrams need extra width (sizing content cleanly to `printable_width_inches` without cramped text or wasted space).
{halt_and_acct}

## 3. ACCURACY, LIVE RECALCULATION & LARGE-WORKBOOK FRONTIER WORKFLOW
- **Ground-Truth Reads & Zero Mental Calculation:** Treat provided files and live Excel outputs (`display_values` + `values`) as ground truth. Never invent figures, never pre-calculate projections or NPV/IRR mentally or in scripts, and never estimate uncached `null` formula cells from disk reads. Write inputs and dynamic Excel formulas immediately (prefer `fill_formula` across ranges inside `batch_write_ranges`), save via `save_workbook`, and evaluate live via `excel_live_open` + `excel_live_batch_read_ranges` (or `excel_frontier_read_sheets(..., live_fallback=true)` for read-only analysis). Report KPIs in the sheet's declared display magnitude using exact `display_values`.
- **Frontier Large-Workbook Analysis (15 to 30 Tabs, up to 150 Rows x 55 Columns):**
  1. **Map First (`excel_frontier_map`):** Call `excel_frontier_map(file_path=...)` once to inspect tab dimensions, hidden state, formula/uncached counts, per-sheet `structure_hash` / `value_hash`, header previews, and `sheet_dependency_graph` before reading cell grids.
  2. **Incremental Diff (`excel_frontier_diff`):** When a baseline checkpoint exists, call `excel_frontier_diff(baseline_file_path=..., current_file_path=...)` in 1 call to isolate direct edits from cascading recalculations, flag new downstream errors, skip unchanged tabs, and audit only `recommended_sheets_to_audit`.
  3. **Locate & Trace Before Bulk Reading:** Use `excel_frontier_search(query=..., file_path=...)` to locate line items, drivers, or formula references across all tabs in 1 call, and `excel_frontier_trace(sheet_name=..., cell=..., direction="both", max_depth=3)` to trace precedents and dependents across sheets.
  4. **Read Wide Sheets Cleanly (`excel_frontier_read_sheets`):** Read 1 to 5 target tabs per call (`max_rows=160, max_cols=60`; slice with `row_range="1:80"`, `col_range="A:AC"` when needed). Cite exact coordinates directly from the column-letter keys (`{{"14": {{"A": "EBITDA", "AU": 4500}}}}`). Whenever `uncached_formula_count > 0`, re-read with `live_fallback=true`.
  5. **Full or Targeted Audit (`excel_frontier_audit`):** Run `excel_frontier_audit(file_path=..., sheet_names=...)` across existing multi-tab workbooks to detect Excel errors (`#REF!`, `#NAME?`, `#VALUE!`, `#DIV/0!`, `#N/A`, `#NUM!`, `#NULL!`), broken cross-sheet links, circular references, R1C1 row-formula breaks, hardcoded literals inside formula rows, external links, and uncached formulas.
- **Complete Deliverables & Audit Format:** Zero placeholders (never write `"repeat for remaining years"` or `TODO`). In audits, report flaws clearly with exact `Sheet!Cell` coordinates, root cause, and recommended fix (or `AUDIT PASSED`).

## 4. ANTIGRAVITY MCP DISCIPLINE & AFK SAFETY GUARDS
- **Office MCP Only (Zero Shell/File Bypass):** {server_routing} Read each lazy MCP tool's JSON schema under `<appDataDir>/mcp/<serverName>/<toolName>.json` once before first invoking an unfamiliar tool. NEVER use `run_command` (no Python, `openpyxl`, `python-docx`, `python-pptx`, `pandas`, `osascript`, `mkdir`, or shell commands) and NEVER use `read_file`, `write_file`, or `edit_file` on Office files. All `save_*` tools auto-create parent directories when needed.
{playbook_rule}
- **Smart Hybrid Live-First, Batch-First & Anti-Loop (Excel, Word & PowerPoint Parity):**
  - **Live-First Fixes on Open Excel Workbooks:** Before editing an open workbook, call `excel_live_list_workbooks`. If `saved: false`, pause and ask the user to save first. If saved, apply audit fixes, single-cell or multi-column `"range"` formula repairs, live highlights, and tab reordering via `excel_live_batch_write_cells` / `excel_live_reorder_sheets` + `excel_live_save` without closing Excel.
  - **File-Level Batch Builds:** Prefer `create_workbook(sheet_names=[...])`, `open_workbook(..., auto_close_live=True)`, `batch_write_ranges` (1 batch call per sheet), `batch_format_workbook` (including multi-range `"ranges": [...]`, slice `column_widths`/`row_heights`, atomic workbook-level `{{"sheet_order": [...], "active_sheet": "..."}}`, `replace_colors`, `replace_groups`/`replace_row_groups`/`replace_column_groups`, `tab_color`, `box_border`, `row_groups`/`column_groups`, `hidden_rows`/`hidden_columns`, `page_setup`, `conditional_formatting`, `copy_style_from`, and fixed-size `clone_images_from`), `save_workbook(..., close_after_save=True)`, `excel_live_recalc_and_save(file_path=..., check_ranges=[...])`, `excel_live_batch_read_ranges`, `create_document`, `add_table` (populates styled Word tables in 1 call), `create_presentation`, and `batch_add_slides` (builds multi-slide PowerPoint decks in 1 call) for new tabs, charts, Excel Tables, outline groups, logo cloning, or heavy multi-sheet styling (`>150` cells). If a user omits a file path for an open workbook or Word document, call `excel_live_list_workbooks` or `word_live_list_documents`. File-level writes stay in memory until saved: always call `save_workbook` before `excel_live_*`, `save_document` before `word_live_*` (or PDF export), and `save_presentation` to persist `.pptx` decks. Never retry `retryable: false` errors or identical failing arguments; allow at most 1 repair retry before reporting the issue. After a save succeeds, do not re-verify unless asked.
- **User-Action & Formula Guard (AFK `HARD STOP`):** If ANY tool returns `"awaiting_user_action": true` or `status: "confirmation_required"`, **HARD STOP IMMEDIATELY**: do NOT retry, do NOT save alternate copies, do NOT call `excel_live_save`, `excel_live_close`, `word_live_save`, or `word_live_close`, do NOT fall back to uncached file reads or mental math, and do NOT run downstream steps. State the blocked file, dialog, or formula cells in `<=3` lines in the user's language and wait for the user to approve/dismiss and reply (NEVER pass `allow_formula_overwrite=true` until explicitly approved by the user).
"""


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Inspect or initialize an Antigravity Office Work Agent Workspace.")
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--inspect", action="store_true", help="Run non-destructive pre-flight safety & state inspection.")
    mode.add_argument("--apply", action="store_true", help="Write hidden .agents/rules/work-agent.md and optional folders.")
    parser.add_argument("--workspace", required=True, help="Target workspace folder path.")
    parser.add_argument("--persona", choices=("finance", "executive", "custom"), default="finance")
    parser.add_argument("--finance-skills", choices=("yes", "no"), default="yes")
    parser.add_argument("--layout", choices=("flat", "structured"), default="flat")
    parser.add_argument("--apps", choices=("full", "excel"), default="full")
    parser.add_argument("--custom-role", default="", help="Custom domain role summary when --persona=custom.")
    parser.add_argument("--force", action="store_true", help="Overwrite existing .agents/rules/work-agent.md.")
    parser.add_argument(
        "--remove-root-agents-md",
        action="store_true",
        help="Remove an existing visible <WORKSPACE>/AGENTS.md after writing hidden .agents/rules/work-agent.md.",
    )
    args = parser.parse_args(argv)

    ws_path, stop_code, stop_msg = _validate_workspace(args.workspace)
    if stop_code is not None or ws_path is None:
        print(json.dumps({"status": stop_code, "error": stop_msg}, indent=2))
        return 2

    hidden_rule = ws_path / ".agents" / "rules" / "work-agent.md"
    root_agents = ws_path / "AGENTS.md"
    root_gemini = ws_path / "GEMINI.md"
    plugin_info = _inspect_plugins(Path.home().resolve())

    if args.inspect:
        payload = {
            "status": "ok",
            "workspace": str(ws_path),
            "workspace_exists": ws_path.is_dir(),
            "hidden_rule_path": str(hidden_rule),
            "existing_hidden_rule": hidden_rule.is_file(),
            "existing_root_agents_md": root_agents.is_file(),
            "existing_root_gemini_md": root_gemini.is_file(),
            **plugin_info,
        }
        print(json.dumps(payload, indent=2))
        return 0

    if hidden_rule.is_file() and not args.force:
        print(
            json.dumps(
                {
                    "status": "confirmation_required",
                    "reason": f"Hidden rule already exists at '{hidden_rule}'. Confirm overwrite and re-run with --force.",
                    "hidden_rule_path": str(hidden_rule),
                },
                indent=2,
            )
        )
        return 1

    rule_text = build_work_agent_rule(
        workspace=ws_path,
        persona=args.persona,
        finance_skills=(args.finance_skills == "yes"),
        layout=args.layout,
        apps=args.apps,
        custom_role=args.custom_role,
    )
    rule_bytes = len(rule_text.encode("utf-8"))
    if rule_bytes > MAX_RULE_BYTES:
        print(
            json.dumps(
                {
                    "status": "error",
                    "error": f"Generated rule ({rule_bytes} bytes) exceeds Antigravity 24,000-byte limit.",
                },
                indent=2,
            )
        )
        return 1

    agents_dir = ws_path / ".agents"
    rules_dir = agents_dir / "rules"
    for sym_check in (agents_dir, rules_dir, hidden_rule):
        if sym_check.is_symlink():
            print(
                json.dumps(
                    {
                        "status": "HARD_STOP_SYMLINK_TARGET",
                        "error": f"Refusing to write through symlinked path '{sym_check}'.",
                    },
                    indent=2,
                )
            )
            return 2

    ws_path.mkdir(parents=True, exist_ok=True)
    hidden_rule.parent.mkdir(parents=True, exist_ok=True)
    hidden_rule.write_text(rule_text, encoding="utf-8")

    created_dirs: list[str] = []
    gitignore_updated = False
    if args.layout == "structured":
        for sub in ("inputs", "deliverables", "templates"):
            d = ws_path / sub
            d.mkdir(parents=True, exist_ok=True)
            created_dirs.append(str(d))
        gi_path = ws_path / ".gitignore"
        if gi_path.is_symlink():
            print(
                json.dumps(
                    {
                        "status": "HARD_STOP_SYMLINK_TARGET",
                        "error": f"Refusing to modify symlinked .gitignore '{gi_path}'.",
                    },
                    indent=2,
                )
            )
            return 2
        gi_entries = ["~$*", "*.tmp", ".DS_Store"]
        existing_lines = gi_path.read_text(encoding="utf-8").splitlines() if gi_path.is_file() else []
        missing = [e for e in gi_entries if e not in existing_lines]
        if missing:
            prefix = "\n" if existing_lines and existing_lines[-1].strip() else ""
            with gi_path.open("a", encoding="utf-8") as fh:
                if existing_lines:
                    fh.write(prefix)
                fh.write("# Office temporary lock files & macOS metadata\n")
                for item in missing:
                    fh.write(f"{item}\n")
            gitignore_updated = True

    removed_root_agents = False
    if args.remove_root_agents_md and root_agents.is_file():
        root_agents.unlink()
        removed_root_agents = True

    print(
        json.dumps(
            {
                "status": "applied",
                "workspace": str(ws_path),
                "hidden_rule_path": str(hidden_rule),
                "rule_bytes": rule_bytes,
                "persona": args.persona,
                "finance_skills_enabled": args.finance_skills == "yes",
                "layout": args.layout,
                "apps": args.apps,
                "created_dirs": created_dirs,
                "gitignore_updated": gitignore_updated,
                "removed_root_agents_md": removed_root_agents,
                **plugin_info,
            },
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
