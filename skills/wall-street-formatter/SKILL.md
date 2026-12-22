---
name: wall-street-formatter
version: 2.3.1D
description: "[v2.3.1D] Format Excel financial statements Wall Street style (multi-table auto-detection, Smart Magnitude, colors, borders, widths) without altering values."
---

# Wall Street Financial Model Formatter (v2.3.1D)

## 1. Trigger & Scope
- **Triggers:** *"Format this workbook Wall Street style"*, *"Make this model board-ready"*, *"Style these financial statements."*
- **Deliverable:** Institutional `.xlsx`/`.xlsm` styling aligned with IFRS (`IAS 1`) / FASB (`ASC 210`) presentation clarity and SOX 404 zero-mutation controls.

## 2. Mandatory Pre-Flight / HALT Inputs
- Target file path — if the user says *"the workbook I have open"*, call `excel_live_list_workbooks()` to get its path automatically (do not force the user to type a path).
- Currency symbol/scale (default `$#,##0;($#,##0);"-"` if USD; proceed without halting).

## 3. Exact Office MCP Tool Sequence
1. **Inspect Once:** Call `inspect_workbook(file_path=..., include_styles=True)` to inspect `detected_tables` (multi-table regions, header rows & label columns on ANY row/col), native fonts/fills/borders/tab colors/logos, currency/magnitude cues, percentages, and subtotals/totals. When extending an existing corporate model with new tabs, ask whether to match the existing workbook's native style (`copy_style_from` + `clone_images_from`) or re-style the whole workbook Wall Street style.
2. **Open:** Call `open_workbook(file_path=...)` if not already loaded.
3. **Single Batch Format:** Call `batch_format_workbook(workbook_id=..., operations=[...])` in one call:
   - For Wall Street re-styling: `{"auto_color_financial_model": true, "auto_fit_columns": true, "freeze_panes": "auto"}` (auto-detects stacked & side-by-side tables on **ANY row or column**, blue `#0000FF` inputs, black `#000000` formulas, green `#008000` cross-sheet links, Smart Magnitude currency with exact per-share/unit protection, `0.0%` margins, `0.00"x"` multiples, two-tier subtotals/totals, auto-fitted widths, and dynamic `freeze_panes`).
   - Also supports workbook-level `{"sheet_order": [...], "active_sheet": "..."}` (lossless tab reorder + `activeTab`/`tabSelected` sync), `tab_color`, `box_border`, `page_setup`, `auto_filter`, `zoom`, `conditional_formatting`, `merge_cells`/`unmerge_cells`, `hidden_rows`/`hidden_columns`, `row_groups`/`column_groups`, `copy_style_from`, and fixed-size `clone_images_from` (with auto-deduplication and `replace_images`). For quick tab reordering inside an already-open Excel workbook, use `excel_live_reorder_sheets`.
4. **Save & Close:** Call `save_workbook(workbook_id=...)` (auto-syncs open Excel window via `M365_MCP_LIVE_SYNC=auto`) and `close_workbook(workbook_id=...)`.

## 4. Accounting (IFRS / FASB), SOX & Formula Guardrails
- **SOX 404 Zero-Mutation:** Formatting-only runs MUST NEVER change any value, formula, or line classification.
- **IFRS (`IAS 1`) / FASB (`ASC 210`):** Preserve negative parentheses `($#,##0)`, Current vs. Non-Current visual hierarchy, and double-underline totals.
- Check `batch_format_workbook` `"warnings"` before saving.

## 5. Verification & Output Gate
Confirm `audit_workbook_formulas(file_path=...)` returns `clean: true` and `external_links_count: 0`, then output ONLY a compact Markdown table (in plain finance language, never mentioning internal tool/skill names) of sheets formatted, ranges styled, and number formats applied.
