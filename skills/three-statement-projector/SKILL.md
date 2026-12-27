---
name: three-statement-projector
version: 3.6.5A
description: "[v3.6.5A] Build dynamic IFRS/FASB multi-year 3-statement Excel projections with Base/Bull/Bear scenarios, Smart Magnitude & live Balance Check = 0."
---

# 3-Statement Financial Projector (IFRS / FASB / SOX) (v3.6.5A)

## 1. Trigger & Scope
- **Triggers:** *"Project FY26–FY30 with Base/Bull/Bear scenarios"*, *"Build a 5-year 3-statement forecast from these historicals."*
- **Deliverable:** Dynamically linked multi-year IS, BS, and CF projections driven by an `Assumptions` tab with a `Base`/`Bull`/`Bear` dropdown and live-verified `Balance Check = 0`.

## 2. Mandatory Pre-Flight / HALT Inputs
**HARD STOP (ZERO TOOLS):** If ANY item below is missing from the user's prompt, reply ONLY with 1–3 concise questions and call **ZERO tools** (do NOT call `create_workbook` or invent assumptions):
- Accounting basis: **IFRS** or **US GAAP (FASB)** (`IAS 7` vs. `ASC 230` Cash Flow classification; `IFRS 16` vs. `ASC 842` leases).
- Forecast horizon (e.g., 5 years), **currency**, and **clear input magnitude** (HALT if ambiguous).
- Core drivers (or approval to use trailing historical averages as Base): Revenue growth %, Gross Margin %, OpEx % of Rev, Tax Rate %, D&A %, CapEx %, DSO/DIO/DPO, and Debt/Distributions.

## 3. Exact Office MCP Tool Sequence
1. **Audit Historicals:** Call `inspect_workbook(file_path=...)` and `audit_workbook_formulas(file_path=...)` to verify the base & detected tables.
2. **Open & Add Assumptions Tab:** Call `open_workbook`, then `add_worksheet(workbook_id, "Assumptions", position=0)`.
3. **Add Scenario Dropdown:** Call `add_data_validation(validation_type="list", formula1=["Base", "Bull", "Bear"])` on the active scenario cell (`Assumptions!B7` under 4-line headers, or `B2` on legacy Row-1 tabs) and wire active drivers to that **exact** anchored cell (`=IF(Assumptions!$B$7="Bull", ..., IF(Assumptions!$B$7="Bear", ..., ...))`).
4. **Write Projections (1 `batch_write_ranges` Call/Sheet — Labels/Inputs + `fill_formula` across projected columns, ZERO mental math):** Across `Assumptions`, `Income Statement`, `Balance Sheet`, and `Cash Flow`:
   - **IS:** Dynamic Revenue, COGS, OpEx, EBIT, Taxes (`IAS 12`/`ASC 740`), Net Income.
   - **BS:** Working capital via DSO/DIO/DPO, PP&E roll-forward (`Prior + CapEx - D&A` per `IAS 16`/`ASC 360`), Retained Earnings (`Prior RE + 'Income Statement'!NI - Distributions`), **Cash linked to `'Cash Flow'!Ending Cash`**, and `Balance Check = Assets - L&E`.
   - **CF:** Net Income link, `+D&A`, Working Capital deltas (`-Chg AR`, `-Chg Inv`, `+Chg AP`), CapEx, Financing, Net Change in Cash, Ending Cash.
5. **Format, Save & Close:** Call `batch_format_workbook(operations=[{"auto_color_financial_model": true, "auto_fit_columns": true, "freeze_panes": "auto"}])` (auto-detects multi-table headers/totals on ANY row/col & applies Smart Magnitude), then `save_workbook` (resolve any `sanity_warnings`) and `close_workbook(workbook_id=...)`.

## 4. Accounting (IFRS / FASB), SOX & Formula Guardrails
- **IFRS / FASB:** Interest Paid = Operating and Dividends Paid = Financing under FASB `ASC 230` (or consistently labeled per `IAS 7` under IFRS). Zero undocumented Balance Sheet plugs.
- **SOX 404:** Centralize ALL raw blue input drivers exclusively on `Assumptions` (NEVER put calculated statement totals or KPIs on `Assumptions`); zero hardcoded calculated rows; obey `M365_MCP_FORMULA_GUARD`.

## 5. Verification & Output Gate
Run `audit_workbook_formulas` (`clean: true`, `external_links_count: 0`) AND `excel_live_open` + `excel_live_batch_read_ranges` proving `Balance Check == 0` across every projected year, output a compact KPI table in plain finance language (never mention internal tool/skill names), and add a 1-line **Fresh-Chat Handoff Note**: *Saved to `<path>`. If your chat context is >50%, start a **New Chat** with this file path before running a DCF valuation, sensitivity test, or executive brief.*
