# Microsoft 365 for Mac MCP

*Dual-mode (file-level + live AppleScript) MCP server for Microsoft Excel, Word, and PowerPoint — verified on **macOS 27.x** & **Microsoft Office 16.x** (`m365-mac-mcp`).*

![Release](https://img.shields.io/badge/Release-v3.6.5-blue)
![macOS](https://img.shields.io/badge/macOS-27.x%20(Apple%20Silicon)-000000?logo=apple)
![Microsoft Office](https://img.shields.io/badge/Microsoft%20Office%20for%20Mac-16.x-D83B01?logo=microsoftoffice)
![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![MCP](https://img.shields.io/badge/MCP-SDK%20v1%20%7C%20v2-4B32C3)
![License](https://img.shields.io/badge/License-Non--Commercial%20%2F%20Source--Available-orange)

A Model Context Protocol (MCP) server (`m365-mac-mcp`) that enables AI assistants to create, inspect, format, audit, and automate Microsoft Office documents (**Excel**, **Word**, and **PowerPoint**) on macOS.

This server combines **fast file-level manipulation** (`openpyxl`, `python-docx`, `python-pptx`) with **hardened live macOS Office automation** via AppleScript (`osascript`) for real-time Excel formula recalculation, live Word editing, and view-preserving sync with open workbooks.

> **Author:** Sterling Jimenez, Ph.D. (development@sterlingjimenez.com)  
> **Licensing:** [Custom Non-Commercial / Source-Available License](LICENSE): **free for personal & academic use**; **commercial license required** for business/commercial use (`development@sterlingjimenez.com`). Not an official Microsoft MCP Server.

---

## Highlights & Architecture

- **Dual-Mode Engine (File-Level + Live App):**
  - **File-level tools** (`openpyxl`, `python-docx`, `python-pptx`) handle bulk reads/writes, layout-agnostic multi-table Wall Street formatting, 4-line institutional headers with Smart Magnitude scaling (`$` / `$1,000's` / `$ Millions` / `$ Billions`), charts, Excel tables, data validation, named styles, formula auditing, atomic `os.replace()` saves, and rich `.docx`/`.pptx` generation without blocking the UI.
  - **Live-app tools** (`excel_live_*`, `word_live_*`) drive Microsoft Excel and Microsoft Word directly via serialized, timeout-guarded AppleScript (`osascript -` + `argv`) for real Excel formula evaluation, formatted `display_values` readback (with automatic `"###"` clipped-cell detection), live edits, custom views, invalid-data circles, and PDF/RTF/TXT export.
- **Token-Efficient & High-Throughput by Design (Zero Loss of Exactitude):**
  - **Compact JSON wire responses** (`separators=(",", ":")`, `structured_output=False`) cut 2D spreadsheet response payloads by **46%–74%** with zero data loss.
  - **Sparse A1 formula maps** (`{"D2": "=(C2/B2)-1", ...}`) in `inspect_workbook`, `excel_live_read_range`, and `excel_live_batch_read_ranges` eliminate duplicated 2D matrices while making formula coordinates explicit.
  - **Sparse `ws._cells` scanning & deferred working-copy saves:** Layout analysis, formula auditing, and save linting iterate only populated cells (processing 1,048,576-row corporate "ghost" sheets in ~50 ms and <1 MB RAM), while Excel, Word, and PowerPoint defer disk ZIP serialization until explicit save/export.
  - **Deduplicated Word reads (`read_document`) & 1-call PowerPoint decks (`batch_add_slides`):** Word reads cut tokens by **~40%–50%**, and `batch_add_slides` builds a 6-slide boardroom deck in **3 MCP calls instead of 26 (-88.5% round-trips)**.
  - **Compacted MCP tool schemas & local-LLM argument coercion:** Strips Pydantic `"title"`, redundant `"default": null`, and verbose nullable `anyOf` wrappers (`0` `$defs`/`$ref`/`anyOf`/`oneOf` across all 113 tools, **-35%** per-turn schema overhead), exposes explicit JSON sub-schemas on `batch_format_workbook`, `word_chart_create`/`update`, `ppt_chart_create`/`update`, and `add_table`/`format_table` (plus shorthand `fonts`/`fills`/`borders`/`alignment`, nested `cell_is`, and comment `action` normalization), fails fast on unknown `read_range` parameters (such as `start_cell`/`end_cell`), and automatically coerces common local-model tool-call quirks (Qwen, Gemma, LM Studio, Bionic, and CLI harnesses passing JSON-encoded strings for arrays/objects, single dicts for list-of-dict args, single strings for string arrays, or `"true"`/`"false"`/`"50"` for booleans/integers) before validation.
- **Live Excel Auto-Sync (`M365_MCP_LIVE_SYNC=auto`) & Dirty-Save Protection:** When `save_workbook` writes to a file already open in Excel with no unsaved edits, it captures window bounds, active sheet, zoom, scroll position, and selection, reloads the saved file, and restores your exact view. If you have unsaved manual edits in Excel, it refuses to overwrite. Likewise, `excel_live_save` and `word_live_save` refuse to clobber unsaved in-memory edits (`UnsavedInMemoryEditsError`).
- **Composable Tool Profiles (`M365_MCP_PROFILE`) & Isolated Frontier Mode (`M365_MCP_MODE=frontier`):** Trim the exposed toolset (for example, `excel,compact`, `excel`, `word`, `word,powerpoint`, or opt-in `word,powerpoint,charts` / `word,charts` / `powerpoint,charts`) to cut schema token overhead by up to 65%+ on local LLMs, or enable `M365_MCP_MODE=frontier` on cloud/Antigravity agents to add 6 high-throughput 15-to-45-tab graph, incremental diff, search, multi-hop trace, sparse-read, and full-workbook audit tools plus 1-call `excel_live_recalc_and_save` (`113` total endpoints in `full`, `34` in `excel,compact`, `51` in `word,powerpoint,charts`).
- **Turnkey Google Antigravity Suite (`antigravity/`):** Ships a 1-command zero-dependency installer (`python3 antigravity/install.py`) packaging **`Sjr Excel 365 Mac MCP (v3.6.5)`**, **`Sjr Word and PPT 365 MCP (v3.6.5)`**, dedicated left-panel Settings MCP Apps (`Excel MCP Settings` and `Word and PPT MCP Settings`), the **`/sjr-agwsofficeinit`** Work Agent Workspace Initializer skill, and a 9-Phase / 92-Endpoint Workspace-scoped stress-test suite.
- **Hardened & Modular for Modern macOS & Office for Mac:**
  - Verified on macOS (Apple Silicon) with **Microsoft Excel 16.115** and **Microsoft Word 16.115.1**, built on clean modular domain mixins (`src/controllers/excel/*` and `src/integrations/applescript/*`) behind stable facades.
  - Per-event-loop `asyncio.Lock` AppleEvent serialization, per-workbook mutation locks, session-scoped `working_dir` isolation (`ContextVar`), strict write-fence controls (`M365_MCP_BLOCKED_DIRS`, `M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR`), and unified Away-From-Keyboard (`awaiting_user_action: true`) hard-stop guards.
  - Automatic quoting of spaced sheet names (`=Cash Flow!F15` → `='Cash Flow'!F15`), universal formula quote sanitization (`'Go'` → `"Go"`), and pre-write validation prevent Excel `-50` errors, modal dialogs, and stray `xl/externalLinks`.
  - Compatible with both **MCP SDK v2** and **MCP SDK v1**, with strict `stderr`-only logging so `stdio` JSON-RPC streams are never polluted.

---

## Features

### Excel (File-Level & Live App)
- **Workbook & Sheet Management:** Create (including `sheet_names=[...]` and optional 4-line institutional `header_metadata`), open (with optional `auto_close_live=True` to close a clean live Excel window before file-level editing, refusing if Excel has unsaved edits), close, atomic save (`.xlsx`, `.xlsm`, `.csv`, `.pdf`, with `close_after_save=True` and session-scoped `warnings_scope="modified"` to silence untouched-tab sanity warnings on existing models), add/rename/delete/activate worksheets, optional `workbook_id` auto-resolution, and one-call `inspect_workbook` (including `detected_tables` and selective `sections=["sheet_meta","styles","images","merges","tables","values","formulas","comments","scenarios"]` for ~1-2 KB targeted audits).
- **Bulk & Batch Operations:** Read/write cells and ranges (with `include_formulas` / `evaluate_formulas` aliases), `inspect_workbook` (with optional `include_styles=True` or `sections=[...]` native style profiling for fonts, hex/theme fills, borders, alignments, column widths, row heights, tab colors, images, and merged ranges), `batch_write_ranges` (including Excel-style `fill_formula` 1D/2D drag-fill translation, dict-shaped `fill_formula`, shape-aware orientation, universal formula quote sanitization, and optional `verbose=False` compact summary), `batch_format_workbook` (complete Excel styling: workbook-level lossless `sheet_order` & `active_sheet` tab reordering with `activeTab`/`tabSelected` sync, multi-range `"ranges": [...]` rules, slice keys in `column_widths` (`{"L:AY": 17}`) and `row_heights` (`{"12:19": 19}`), list `clone_images_from`, fonts, fills, per-side + outer `box_border`, alignment/wrap/`shrink_to_fit`/`indent`/`text_rotation`, `clear_formatting`, `number_formats`, `tab_color`, `auto_filter`, `zoom`, `page_setup` with `print_title_rows`, `conditional_formatting` rules/color-scales/data-bars, overlap-safe `merge_cells`/`unmerge_cells`, `hidden_rows`/`hidden_columns`, `row_groups`/`column_groups` outline collapse buttons with non-overlapping single-column `<col>` XML preserving exact widths plus `replace_groups`/`replace_row_groups`/`replace_column_groups` idempotent resets, `replace_colors` one-call workbook- or sheet-level hex fill/font/border/CF palette swap with zero tinting of unstyled cells, `copy_style_from` native range cloning (supporting `target_range` multi-row/column tiling, same-sheet defaults, and self-copy/unknown-key warnings), quoted-key safe `row_heights`/`column_widths`, lossless Excel 365 Threaded Comment (`person.xml` + `threadedComment*.xml`) and Legacy Note preservation across tab additions/renames/reorders/saves plus `"comments"` / `"notes"` CRUD (add, update, reply, resolve, delete; defaulting new annotations to classic Excel Notes) and clean comment reading (`comment_count` in `excel_frontier_map` / `inspect_workbook`, `sections=["comments"]`, and `include_comments=True` on `inspect_workbook`, `read_range`, and `excel_frontier_read_sheets`), lossless Excel Scenario Manager (`<scenarios>`) preservation with `formatCode -> numFmtId` remapping and blank-cell load safety plus zero-new-tool Scenario Manager discovery (`scenario_count`, `sections=["scenarios"]`, `include_scenarios=True`), CRUD (`scenarios`), cross-file backup restore (`copy_scenarios_from`), and native-semantics switching (`apply_scenario`), `clone_images_from` fixed-size floating `AbsoluteAnchor` logo cloning with SHA-256 deduplication and `replace_images`, alignment string shorthand + unrecognized-key warnings, exact-first/trimmed/case-insensitive trailing-space tab-name safety, and `verbose=False` / auto-compact summaries on >10-sheet runs), `excel_live_recalc_and_save` (Frontier & full Excel modes: open if needed, recalculate, save cached values, inspect `check_ranges` for errors and `"###"` clipping, and optionally close in one call), `excel_live_reorder_sheets` (one-call live AppleScript tab reordering with partial-list support, `prevFront` focus preservation, and optional `active_sheet` focus), `excel_live_batch_read_ranges` (with live `calculate` that preserves `saved=true` on clean volatile-formula workbooks, whitespace-collapsed accounting `display_values` + `"###"` clipped-cell detection, `#VALUE!`/`#DIV/0!` error surfacing, and unsaved in-memory edit warnings), frontmost-different-document focus-collision protection across live Excel and Word open/create tools (`M365_MCP_BACKGROUND_MODE=no_focus|strict`), and `excel_live_batch_write_cells` and `excel_live_write_range` (native 2D range matrix AppleScript writes with worksheet-reference caching, multi-cell `"range"` relative formula auto-fill, optional live `bold`/`italic`/`font_size`/`font_name`/`font_color`/`bg_color`/`horizontal`/`wrap_text` styling, automatic high-IPC batch chunking with atomic Formula Guard pre-checks, non-black-screen live updates with automatic screen-updating self-heal, and post-timeout Excel UI/calculation state recovery across live I/O and workbook operations).
- **Layout-Agnostic Financial-Model Styling & Formatting:**
  - Built-in 2D semantic multi-table analyzer (`src/utils/sheet_layout.py`) automatically detects multiple tables, ERP code/label columns, 2D sensitivity matrices, subheaders, and 2-tier subtotals/totals anywhere on a sheet (never assuming Row 1 / Col A).
  - `batch_format_workbook`, `format_range`, `format_worksheet`, and `set_column_widths` support workbook-wide `auto_color_financial_model=True` (blue inputs, black same-sheet formulas, green cross-sheet links, Smart Magnitude `$#,##0,` / `$#,##0,,` display scaling synced with Row 4 while keeping exact base currency on `Assumptions` and per-share/per-unit rows), `freeze_panes="auto"`, auto-fit column widths, comma-separated multi-ranges (`"B2:F3, B6:F7"`), and 16 built-in named cell style presets via `list_cell_styles` / `apply_cell_style`.
- **Tables, Charts & Data Validation:**
  - Native Excel Tables (`add_excel_table`, `update_excel_table_style`, `excel_live_update_table_style`) with `TableStyleLight*` / `Medium*` / `Dark*`, banded row/column toggles, and automatic empty-header repair.
  - Charts (`create_chart`, `excel_chart_list`, `excel_chart_inspect`, `excel_chart_update`, `excel_chart_delete`: column/bar clustered/stacked/100%, line/markers/smooth with optional `smooth=True/False`, area/stacked, scatter/scatter_lines, pie, doughnut, plus combo secondary-axis overlays via `secondary_data_range`) with optional executive `theme` (default 12-color `executive_petrol`), custom brand hex palettes (`colors=["#004E89", "#D9EAF7"]`), inch sizing (`width`, `height`), axis titles/bounds/number formats, legend and data-label controls, cross-sheet `data_range` and explicit `categories_range` support (including non-adjacent series/category ranges and formula-linked category auto-detection), and solid negative bars (`invertIfNegative=False`). Top-level `colors` is also supported across Word and PowerPoint classic, `chartEx`, and static fallback charts.
  - Data validation rules (`add_data_validation`, `list_data_validations`, `clear_data_validations`) with native Excel 365 cross-sheet `x14:dataValidations` + multi-range support, lossless preservation of worksheet `<extLst>` extensions (`x14:dataValidations`, `x14:conditionalFormattings`, `x14:sparklineGroups`, and other relationship-free extensions across open/save/rename), plus live invalid-data circles (`excel_live_circle_invalid`).
- **Formula Auditing & Live Recalculation:**
  - One-call `audit_workbook_formulas` checks per-table block R1C1 consistency, `#REF!`, `#NAME?`, `#VALUE!`, `#DIV/0!`, `#N/A`, `#CIRCULAR!`, `#SYNTAX!` (1-arg `NPV()` / invalid single-quoted strings), external links, broken sheet references, and hardcoded totals; `save_workbook` also runs fast linters for cash-flow sign inversions and 1,000× magnitude jumps.
  - Live Excel reads use bulk single-AppleEvent matrix extraction (10–50× faster and reliable on vertical `N×1` ranges) with live recalculation (`recalculate=True`), auto-included `display_values` on compact tables, and `"###"` column-clipping warnings.
  - Live Custom Views (`excel_live_custom_views`) and capability inspection (`excel_view_capabilities`).

### Word (File-Level & Live App)
- **Document Operations & Lossless OOXML Preservation:** Create, open (including legacy `.doc` conversion), close, read paragraphs/tables (or compact `outline_only=True` structural outlines), set document properties, search & replace, execute atomic multi-op batches (`word_batch_edit` with compact receipts and automatic rollback), run deterministic hybrid pagination/blank-page/orphan-table/chart-axis checks (`word_audit_layout`), and atomic save/export to `.docx`, `.pdf`, `.rtf`, or `.txt` (with `refresh_fields=True` and `close_after=True`) while preserving hand-authored OOXML parts, Content-Types overrides, and relationships (modern comments, people, SmartArt, `customXml`).
- **Boardroom Report Layout, Images & References:**
  - `add_image_to_document`: Insert PNG/JPG/GIF/BMP/TIFF logos and chart figures on cover pages, in running headers/footers, or inline with aspect-preserving width/height, alignment, and auto-bookmarked sequenced `Figure` captions (`keep_with_next` locked).
  - `configure_document_layout`: Configure margins, Portrait/Landscape section breaks (with automatic header/footer tab-stop, table, divider-rule, and full-bleed accent shape width adaptation), explicit page breaks, cover-page header/footer suppression (`different_first_page_header_footer`), running headers/footers with logos and `Page X of Y` fields, and global `defaults` (`body_alignment`, `footnote_alignment`, `font_name`, `font_size`, `table_preset`).
  - `add_document_reference`: Insert native Word `<w:sdt>` Automatic Table of Contents (`toc`, `automatic_1`/`automatic_2`/`custom`, `min_level`..`max_level`, mid-document `paragraph_index`), Tables of Figures/Illustrations/Tables/Equations (`table_of_figures`, `table_of_illustrations`, `table_of_tables`, `table_of_equations`, custom/localized labels), auto-bookmarked sequenced `caption`s, inline hyperlinked `cross_reference` fields (`REF`/`PAGEREF` targeting `target_bookmark` or `target_text`), inline `citation` fields, and native OOXML `<w:sdt>` `bibliography` lists (`customXml` `b:Sources`, `APA`/`MLA`/`Chicago`/`IEEE`/`Harvard`) with `updateFields=true`.
  - `add_footnote`: Insert native OOXML Word footnotes (`word/footnotes.xml` + superscript `<w:footnoteReference>`, inheriting global `footnote_alignment`) anchored to any body paragraph or table cell (optionally right after `match_text`).
  - Document proofing language: Pass any BCP-47 `language` tag (e.g. `es-DO`, `en-US`, `fr-FR`) to `create_document`, `set_document_properties`, `create_presentation`, or `create_workbook` to set OOXML proofing and chart language.
- **Rich `.docx` Styling & Accounting Tables:**
  - Inline mixed formatting (`**bold**`/`*italic*` plus explicit `runs=[...]`) on `add_paragraph`, `insert_paragraph`, and `add_list` (with quiet/compact write receipts returning `char_count` instead of echoing full paragraph text); shaded single-cell KPI callout boxes (`callout={...}`); default `keep_with_next=True` and auto-bookmarks on `add_heading`.
  - Full table styling on `add_table` (with optional auto-bookmarked `caption` and inherited `table_preset` defaults), `format_table`, and `update_table_cell`: column widths with automatic pt/twip unit guards, header/body styles, alternating row shading, XML borders, cell padding in points (`pt`), `repeat_header`, default non-splitting rows (`cant_split_rows=True`), and 1-call accounting `subtotal_rows`/`total_rows` styling.
- **Live Word Automation:** List open documents (hardened for Word 16.115.1), open, read, write/append, search & replace, two-pass live field/table refresh (`word_live_update_fields` with optional `targets` filter covering body fields, captions, citations, bibliographies, footnotes/endnotes, headers/footers, TOCs/TOFs, and post-pagination `REF`/`PAGEREF` re-pass, or `save_document(..., refresh_fields=True, close_after=True)`), save/export (with `UnsavedInMemoryEditsError` dirty-edit protection), and close directly in Microsoft Word.

### PowerPoint & Native Word/PowerPoint Charts (Opt-In `CHARTS` Role)
- Create **16:9 widescreen** presentations (or load corporate `.pptx`/`.potx` templates with lossless OOXML extension preservation) with optional `presentation_id` / `slide_id` auto-resolution.
- **`batch_add_slides`:** Build and populate multi-slide executive decks (layouts, titles, subtitles, auto-cleaned single bullets, speaker notes) in **1 atomic call**.
- **Independent Native Chart Suites (`word_chart_*` & `ppt_chart_*`, enabled via `CHARTS` profile token or `FULL`, excluded from `COMPACT`):** Studio-styled native editable classic OOXML charts (Column, Bar, Variance, Tornado, Lollipop, Bullet, Line, Slope, Step, Area, Pie, Doughnut, Pie-of-Pie, Scatter, Bubble, Strip, Combo, Stock/OHLC/Candlestick), Office 2016+ `chartEx` charts (Waterfall + finance bridge presets, Funnel, Treemap, Sunburst, Histogram, Box & Whisker, Pareto), editable native Office KPI Cards / Delta Badges / Bullet Gauges / Sparkline Cards / Heatmaps, and optional 300-DPI `matplotlib` fallbacks (Sankey, Violin, Network, Marimekko). Includes Excel-first Dual-Layer linking (`linked_excel` + `refresh_links`), in-place `change_type`, `switch_row_column`, primary/secondary axis controls, Chart Elements (`+`), studio corporate themes (`executive_petrol` default, `executive_navy`, `mckinsey_blue`, `bcg_teal`, `bain_crimson`, `modern_editorial`, `ibcs_monochrome`, optional `colorblind_safe`), non-destructive Chart Filters, Word/PPT layout controls, and visual PNG/PDF export.
- **`save_presentation`:** Save atomic `.pptx` files or export individual slides, chart shapes (`chart_only=True`), or full decks to high-resolution PNG, JPG, or PDF via focus-safe PowerPoint AppleScript for direct embedding in Word reports.

### Finance Skills *(Work in Progress — EN / FR / ES Natural Language)*
9 ready-to-use, pure-Markdown (**2.5–4.0 KB** each) **IFRS / FASB / SOX-compliant Finance Skills** live in [`skills/`](skills/) so non-technical finance professionals can run complex workflows in plain English, French, or Spanish:
- **Financial Statement Extractor** (`financial-statement-extractor`) · **Historical 3-Statement Rebuilder** (`historical-3stmt-rebuilder`) · **Wall Street Formatter** (`wall-street-formatter`)
- **Model Auditor** (`model-auditor`) · **Live What-If Runner** (`live-what-if-runner`) · **3-Statement Projector** (`three-statement-projector`)
- **CapEx Project Analyzer** (`capex-project-analyzer`) · **DCF & Valuation Template Builder** (`dcf-investment-template-builder`) · **Boardroom Brief Generator** (`boardroom-brief-generator`)

> **Full Installation & Consecutive Pipeline Guide (WIP):** See [**`skills/README.md`**](skills/README.md).

---

## Prerequisites

### System Requirements
- **macOS** 10.15 or later (recommended: Apple Silicon macOS 27.x)
- **Python 3.10+** (recommended: Python 3.12 in a local `.venv`)
- **Microsoft 365 / Office for Mac** (Excel, Word, and/or PowerPoint)

### Recommended & Tested Reference Setup

This server was developed, benchmarked, and end-to-end verified on the following 100% local Apple Silicon setup:

| Component | Verified Configuration |
| --- | --- |
| **Hardware** | **Mac mini (Apple M4 Pro, `Mac16,11`)** — 14-core CPU (10P + 4E), **64 GB** Unified Memory |
| **Operating System** | **macOS 27.2.1** (Build `26B131`, Apple Silicon) |
| **Microsoft 365 for Mac** | Excel `16.115`, Word `16.115.1`, PowerPoint `16.115.1` |
| **MCP Client & Runtime** | **Bionic `1.2.2+3`** + **LM Studio** (`Metal llama.cpp 2.80.1` for GGUF) |
| **Local Inference Model** | **`Qwen3.6 35B A3B — GGUF Q6_K` / `Q8_0`** (Context `65536`, GPU Offload `40`, CPU Threads `6`, Eval Batch `2048`, Phys Batch `512`, Flash Attention `ON`, Temp `0.3`, Reasoning Budget `2048`, Preserve Thinking `OFF`, Unified + GPU KV Cache `ON`, Top-K `20`, Top-P `0.95`, Min-P `0.05`, Repeat Penalty `1.0` (`Off`), Presence Penalty `0.2`, Experts `8`) — see [`Sample Model Config/`](Sample%20Model%20Config/) |
| **Python Environment** | Python `3.12.16` (`.venv`), `mcp` `2.3.0`, `openpyxl` `3.1.5`, `python-docx` `1.2.0` |
| **Recommended MCP Env** | `M365_MCP_PROFILE=EXCEL,COMPACT` (or `EXCEL`), `M365_MCP_LIVE_SYNC=AUTO`, `M365_MCP_FORMULA_GUARD=LITERALS_ONLY`, `M365_MCP_APPLESCRIPT_TIMEOUT=30` |

### Hardware Tier & MCP Profile Quick Summary

| Apple Silicon Tier | Best Local Model (LM Studio / GGUF) | Recommended Profile | Safe Context | Expected Speed & Risk |
| --- | --- | --- | --- | --- |
| **16 GB M4** | `Qwen3.5-9B` *(GGUF `Q4_K_M` / MLX 4–6bit)* or `Qwen3-14B` *(4-bit, tight ctx)* | `EXCEL,COMPACT` *(26 tools, ~2.8K tok)* | `12K–16K` *(Q8 KV)* | ~20–32 tok/s; use 2-phase chunking on big builds |
| **32 GB M4 / M4 Pro** | `Qwen3.6 35B A3B` *(GGUF `Q4_K_M`)* or `gpt-oss-20b` | `EXCEL,COMPACT` or `EXCEL` | `32K` *(Q8 KV)* | ~20–30+ tok/s; all 9 skills in 1 shot, low risk |
| **64 GB M4 Pro / Max** | `Qwen3.6 35B A3B — GGUF Q6_K / Q8_0` *(verified reference)* | `EXCEL,COMPACT` or `FULL` *(107 standard / 113 Frontier tools)* | `65K–128K` | ~22–32 tok/s (`Q6_K`) / ~18–26 (`Q8_0`); very low risk |

> **Full Hardware, Local Model & `M365_MCP_PROFILE` Decision Guide:** See [**`docs/HARDWARE_AND_PROFILE_GUIDE.md`**](docs/HARDWARE_AND_PROFILE_GUIDE.md).

### Tested Local Model Compatibility Notes

| Model | Format / Runtime | Status | Notes / Reason |
| :--- | :--- | :---: | :--- |
| **`Gemma 4 26B A4B`** | `MLX 8bit MoE` (`oMLX 0.5.0`) | **Not Compatible** | `oMLX 0.5.0` tool-parser instability: intermittent bare-`thought` premature stops (requiring manual `"continue"`) and leaked raw `call:call_mcp_tool` control tokens. |
| **`Nemotron 3 Nano Omni`** | `GGUF Q8_0` (`llama.cpp`) | **Not Compatible** | Weak multi-step MCP discipline: 15× `exists` folder loop, cell-by-cell `write_cell` writes, hallucinated paths instead of `create_workbook`, and `.internal/skills` guardrail violation. |
| **`Qwen3.8 27B`** | `MLX 8bit` (`oMLX`, dense) | **Compatible *(Slow)*** | Passed Phase 0A-1 with 10/10 accuracy (11 calls, 0 errors, exact `$1,195` live), but dense 27B 8-bit on `oMLX` (no `Reasoning Budget` cap) took **16m 50s** for a 2-tab smoke test — works accurately, just slow for interactive use. |

### Installation

1. **Clone the repository**
   ```bash
   git clone https://github.com/stejimenez/m365-mac-mcp.git
   cd m365-mac-mcp
   ```

2. **Create a virtual environment and install dependencies**
   ```bash
   python3 -m venv .venv
   .venv/bin/pip install -r requirements.txt
   ```

   `requirements.txt` installs:
   - `mcp>=1.2.0`
   - `python-docx>=1.1.0`
   - `openpyxl>=3.1.2`
   - `python-pptx>=1.0.0`
   - `lxml>=5.0.0`
   - `pytest>=8.0.0`, `pytest-asyncio>=0.23.0`

   **Optional Add-Ons:**
   - **Frontier fast reader** (`M365_MCP_MODE=frontier`, 5x to 10x faster disk value loading on 15 to 45 sheet models): `.venv/bin/pip install -r requirements-frontier.txt` (`python-calamine>=0.3.0`; falls back automatically to `openpyxl` when omitted).
   - **Static fallback charts** (300-DPI Sankey, Violin, Network, and Marimekko renders in Word/PowerPoint `CHARTS` suites): `.venv/bin/pip install matplotlib`.
   - **Streamable HTTP / SSE transport** (`--transport streamable-http` or `sse`): requires `uvicorn` (included with standard `mcp` installs, or install via `.venv/bin/pip install uvicorn`).

3. **Grant macOS Automation permissions**

   Live Office tools use AppleScript to control Office apps:
   1. Open **System Settings** → **Privacy & Security** → **Automation**
   2. Locate your host application (Terminal, iTerm2, VS Code, Bionic, Claude Desktop, etc.)
   3. Enable:
      - **Microsoft Excel**
      - **Microsoft Word**
      - **Microsoft PowerPoint**
   4. Click **OK** if macOS prompts on first run.

---

## Configuration

### Environment Variables

> All environment variables are **optional** — if omitted or left blank in Bionic, Claude Desktop, or Cline, the server automatically applies the documented defaults below.

| Variable | Default | Description |
| --- | --- | --- |
| `M365_MCP_PROFILE` | `full` | Comma-separated, case-insensitive tool profile filter (see table below). *(Legacy `OFFICE_MCP_PROFILE` also accepted.)* |
| `M365_MCP_MODE` | `standard` | `standard` (default, zero change to local LLM / Bionic tools) or `frontier` (loads isolated `src/frontier/` overlay with 6 high-throughput Excel analysis tools for 15 to 45 worksheet, 150x55 models with up to 40,000 formulas/sheet on Gemini, Claude, GPT, and high-RAM local setups). |
| `M365_MCP_LIVE_SYNC` | `auto` | `auto` (reloads open saved Excel workbooks with view restore on `save_workbook`) or `off`. *(Legacy `OFFICE_MCP_LIVE_SYNC` also accepted.)* |
| `M365_MCP_FORMULA_GUARD` | `literals_only` | Protects existing Excel formulas from accidental overwrites: `literals_only` (default), `strict`, or `off`. *(Legacy `OFFICE_MCP_FORMULA_GUARD` also accepted.)* |
| `M365_MCP_BACKGROUND_MODE` | `no_focus` | Focus-safe background multitasking: `no_focus` (default — never steals OS focus via `open -g -j`, ignores LLM `activate=True`, minimizes newly opened MCP Office windows, and restores your active Excel workbook/Word doc), `strict` (hides newly opened MCP windows), or `off` (legacy foreground behavior). |
| `M365_MCP_LOG_LEVEL` | `INFO` | Logging verbosity (`DEBUG`, `INFO`, `WARNING`, `ERROR`, `CRITICAL`). All logs go to `stderr`. *(Legacy `OFFICE365_MCP_LOG_LEVEL` also accepted.)* |
| `M365_MCP_APPLESCRIPT_TIMEOUT` | `30.0` | Timeout in seconds for each `osascript` call. *(Legacy `OFFICE365_MCP_APPLESCRIPT_TIMEOUT` also accepted.)* |
| `M365_MCP_ENABLE_APPLESCRIPT` | `true` | Enable or disable AppleScript bridge (`true`/`false`). *(Legacy `OFFICE365_MCP_ENABLE_APPLESCRIPT` also accepted.)* |
| `M365_MCP_TEMP_DIR` | `/tmp/m365-mac-mcp` | Temporary directory for intermediate/unnamed files. *(Legacy `OFFICE365_MCP_TEMP_DIR` also accepted.)* |
| `M365_MCP_MAX_WORKBOOKS` | `20` | Maximum number of in-memory Excel workbooks kept open concurrently (`1` to `200`). *(Legacy `OFFICE365_MCP_MAX_WORKBOOKS` also accepted.)* |
| `M365_MCP_MAX_DOCUMENTS` | `20` | Maximum number of in-memory Word documents kept open concurrently (`1` to `200`). *(Legacy `OFFICE365_MCP_MAX_DOCUMENTS` also accepted.)* |
| `M365_MCP_MAX_PRESENTATIONS` | `20` | Maximum number of in-memory PowerPoint decks kept open concurrently (`1` to `200`). *(Legacy `OFFICE365_MCP_MAX_PRESENTATIONS` also accepted.)* |
| `M365_MCP_TEMPLATES_DIR` | *(unset / none)* | Optional default folder containing corporate Word, PowerPoint, and Excel templates (`.dotx`, `.docx`, `.potx`, `.pptx`, `.xltx`, `.xlsx`, `.xlsm`). |
| `M365_MCP_EXCEL_TEMPLATE` | *(unset / blank)* | Optional default Excel template filename (inside `M365_MCP_TEMPLATES_DIR`) or full path (`.xltx`, `.xlsx`, `.xlsm`). |
| `M365_MCP_PPT_TEMPLATE` | *(unset / blank 16:9)* | Optional default PowerPoint template filename (inside `M365_MCP_TEMPLATES_DIR`) or full path. |
| `M365_MCP_WORD_TEMPLATE` | *(unset / blank)* | Optional default Word template filename (inside `M365_MCP_TEMPLATES_DIR`) or full path. |
| `M365_MCP_TEMPLATE_PROFILES_FILE` | `~/.gemini/config/m365_template_profiles.json` | Optional path to local multi-workspace template profiles JSON file (opt-in; enforces strict per-workspace template isolation with zero global fallback when matched). |
| `M365_MCP_OUTPUT_DIR` | *(unset / none)* | Optional Priority #3 fallback folder for bare relative filenames when no explicit path (#1) and no active Project Working Folder (#2) is configured. Writes inside the MCP server's own project folder are always blocked. |
| `M365_MCP_BLOCKED_DIRS` | *(unset / none)* | Optional colon- or semicolon-separated list of directories blocked for all file-writing tools (e.g., `~/Desktop/Private:~/Documents/Archive`). Triggers an immediate `PermissionError` + `HARD STOP`. |
| `M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR` | `false` | When `true`, restricts all Office file writes strictly to the active session's Project Working Folder (or `M365_MCP_OUTPUT_DIR`), blocking writes anywhere else. |
| `M365_MCP_MAX_UNCOMPRESSED_MB` | `750` | Uncompressed ZIP XML safety limit in megabytes for `.xlsx`, `.xlsm`, `.docx`, and `.pptx` files (blocks zip-bomb archives before parsing while accommodating 15 to 45 worksheet workbooks; `.potx`/`.dotx` templates use a 100 MB ceiling). |
| `M365_MCP_GRANT_ACCESS_TIMEOUT` | `45.0` | Extended AppleScript timeout (clamped `15–55s`, safely under MCP client caps) when opening files *outside* the active Project Working Folder so macOS `Grant Access` prompts have room without hanging unattended runs. |
| `M365_MCP_DEBUG_LOG` | *(unset / off)* | Optional local `0600` hash-chained JSONL audit/debug log recording every MCP tool call, caller identity (`actor`, `auth_method`, `token_id`, `os_user`, `ppid`, `client_name`, `session_id`), `tool_surface_sha256`, redacted arguments, latency (ms), warnings, and errors. |
| `M365_MCP_TOOL_MANIFEST` | *(unset / runtime lock)* | Optional path to a pinned approved SHA-256 tool manifest JSON (`--export-tool-manifest <path>`). Refuses startup if any tool description, schema, annotation, or instruction drifted since approval. |
| `M365_MCP_ALLOWED_CLIENTS` | *(unset / any local client)* | Optional comma-separated allowlist of approved MCP client names (`clientInfo.name`, e.g., `antigravity,bionic`) to block unauthorized or shadow MCP hosts. |
| `M365_MCP_TRANSPORT` | `stdio` | Transport protocol: `stdio` (default for Antigravity, Bionic, LM Studio, Claude Desktop, and CLIs), `streamable-http` (opt-in HTTP MCP endpoint), or `sse`. Also configurable via `--transport`. |
| `M365_MCP_HOST` | `127.0.0.1` | Bind host for HTTP transports (also `--host`). Non-loopback hosts require authentication (`M365_MCP_JWT_SECRET`, `M365_MCP_AUTH_TOKENS_FILE`, or `M365_MCP_AUTH_TOKEN`). |
| `M365_MCP_PORT` | `8000` | Bind port for HTTP transports (also `--port`). |
| `M365_MCP_HTTP_PATH` | `/mcp` | Endpoint path for `streamable-http` (`/sse` for `sse`; also `--path`). |
| `M365_MCP_HTTP_STATELESS` | `false` | Set `true` (or `--stateless`) for stateless Streamable HTTP; keep `false` (default) to preserve in-memory workbook/document handles across calls. |
| `M365_MCP_JWT_SECRET` | *(unset / none)* | Recommended HTTP auth: signing secret for short-lived per-human HS256 JWTs (`sub`, `exp` <= 24h, `jti`, `scope=read\|write`). Accepts `keychain:<service>`, `file:/path/to/0600-secret`, or env value. Mint tokens via `--mint-token --sub <user> --ttl 3600 --scope write`. |
| `M365_MCP_AUTH_TOKENS_FILE` | *(unset / none)* | Optional `0600` JSON registry of per-human SHA-256 hashed, expiring, hot-revocable Bearer tokens (`{token_id: {sub, sha256, expires_at, scope, revoked}}`). |
| `M365_MCP_REQUIRE_USER_IDENTITY` | `false` | When `true` on HTTP transports, rejects anonymous/shared static `M365_MCP_AUTH_TOKEN` and requires per-human JWT or token-registry attribution. |
| `M365_MCP_AUTH_TOKEN` | *(unset / none)* | Legacy static Bearer token for HTTP transports (supports `keychain:<service>` or `file:/path/to/0600-secret` to avoid plaintext keys in config files; prefer `M365_MCP_JWT_SECRET` or `M365_MCP_AUTH_TOKENS_FILE`). |
| `M365_MCP_ALLOWED_HOSTS` | *(unset / localhost)* | Optional comma-separated extra `Host` headers allowed by DNS-rebinding protection (for example, a Cloudflare Tunnel or Tailscale Funnel hostname). Matching `http://` and `https://` `Origin` headers are auto-allowed. |
| `M365_MCP_ALLOWED_ORIGINS` | *(auto-derived)* | Optional comma-separated extra `Origin` headers allowed on HTTP/SSE transports when a web connector runs on a separate UI origin. |

### Tool Profiles (`M365_MCP_PROFILE`)

To keep context usage low and tool selection fast on local models (such as LM Studio / Bionic), set `M365_MCP_PROFILE` to expose only the apps you need:

| `M365_MCP_PROFILE` | Standard Tools | Frontier Tools | Est. Schema Tokens | Best For |
| --- | :---: | :---: | :---: | --- |
| `excel,compact` | 26 | 34 | ~2.8K / ~3.4K | **Recommended** for daily Excel modeling, live recalc & all 8 Excel Finance Skills on local models |
| `excel` | 57 | 63 | ~5.8K / ~6.2K | Full Excel toolset (all single-op + batch tools, Excel chart CRUD, `excel_live_recalc_and_save`, `excel_live_test_scenarios`, views, cell styles) |
| `report_builder` | 19 | 19 | ~2.1K | Curated lean cross-app profile (6 Excel Frontier read/audit tools + 13 Word batch/chart/reference/audit/refresh tools) |
| `word` | 33 | 33 | ~3.0K | Word-only document creation, batch editing, layout audit, references, footnotes, styling, and live automation |
| `word,charts` | 39 | 39 | ~3.7K | Full Word + independent 6-tool `word_chart_*` native classic/`chartEx` chart suite |
| `powerpoint` | 9 | 9 | ~0.7K | PowerPoint slide decks (`batch_add_slides`) and PNG/PDF export |
| `powerpoint,charts` | 15 | 15 | ~1.4K | Full PowerPoint + independent 6-tool `ppt_chart_*` native classic/`chartEx` chart suite |
| `word,powerpoint` | 41 | 41 | ~3.5K | Secondary MCP entry for Word + PowerPoint (lean, without chart suites) |
| `word,powerpoint,charts` | 53 | 53 | ~4.8K | Secondary MCP entry for Word + PowerPoint + both native chart suites |
| `compact` | 49 | 57 | ~4.9K / ~5.3K | Core Excel, Word, and PowerPoint combined (`CHARTS` excluded to keep compact lean) |
| `excel,word` | 89 | 95 | ~8.5K / ~8.9K | Full Excel + Word without PowerPoint |
| `full` *(default)* | 109 | 115 | ~10.5K / ~11.1K | All Excel, Word, PowerPoint, and native chart tools |

- Values are **case-insensitive** (`EXCEL,COMPACT`, `Excel,Compact`, `excel,compact`, or `XLS,Compact` are equivalent) and accept any comma-separated combination of `excel` (`xls`/`xlsx`), `word` (`doc`/`docx`), `powerpoint` (`ppt`/`pptx`), `charts` (`chart`/`graphs`), and `compact`. `compact` profiles strictly exclude `charts` to stay lean.
- Unknown values log a warning to `stderr` and fall back safely to `full`.
- Call `check_office_status` (or read `m365-mac-mcp://status`) at any time to inspect the active profile, registered tool count, `live_sync_mode`, `formula_guard_mode`, and `background_mode`.

### Frontier Mode (`M365_MCP_MODE=frontier`)

Set `M365_MCP_MODE=frontier` when connecting cloud frontier models (Google Gemini, Anthropic Claude, OpenAI GPT) to analyze or audit large workbooks (**15 to 45 worksheets**, up to **150 rows x 55 columns** per sheet, including tabs with up to **40,000 formulas**). When unset or `standard`, `src/frontier/` is never imported and local/Bionic tool schemas remain untouched.

- **Optional Fast Reader:** Install `pip install -r requirements-frontier.txt` (`python-calamine>=0.3.0`) for 5x to 10x faster disk value loading with automatic `openpyxl` fallback.
- **Profile Interaction:** Registers the 6 read-only Frontier Excel tools whenever Excel is enabled in `M365_MCP_PROFILE` (`full`, `excel`, `excel,compact`) and skips them on non-Excel profiles (`word,powerpoint`).
- **6 Dedicated Tools:**
  1. `excel_frontier_map`: 1-call TOC (dimensions, hidden state, formula/uncached counts, per-sheet `structure_hash` / `value_hash` fingerprints, header previews, cross-sheet dependency graph; auto-compacts above 25 tabs by trimming header previews to 6 columns and keeping edges in the top-level graph).
  2. `excel_frontier_read_sheets`: Reads 1 to 5 wide sheets (up to `160 x 60`) as coordinate-keyed sparse rows (`{"14": {"A": "EBITDA", "AU": 4500}}`) + sparse formula maps (omitting only blank/empty cells while preserving all numeric zeros and columns in the window), with opt-in read-only `live_fallback=true` for uncached formulas.
  3. `excel_frontier_search`: Sub-50ms cross-sheet value/formula/regex search with row label and column header context.
  4. `excel_frontier_trace`: Multi-hop cross-sheet precedent and dependent tracer with row-bucketed range indexing and range-node summarization.
  5. `excel_frontier_audit`: Full or targeted (`sheet_names`) 45-tab audit for Excel errors, broken cross-sheet links, circular refs, R1C1 row-formula breaks, hardcoded literals, external links, and uncached formulas.
  6. `excel_frontier_diff`: Fast 1-call workbook diff comparing a baseline checkpoint against the current workbook, separating direct user input/formula edits from cascading recalculation counts, flagging new Excel errors on downstream tabs, skipping unchanged sheets, and listing `recommended_sheets_to_audit`.
- **Companion Prompt:** See [`Sample Model Config/SYSTEM_PROMPT_FRONTIER.md`](Sample%20Model%20Config/SYSTEM_PROMPT_FRONTIER.md).

### Live Excel Auto-Sync (`M365_MCP_LIVE_SYNC`)

Controls how `save_workbook` behaves when the target `.xlsx`/`.xlsm` file is already open in Microsoft Excel (case-insensitive: `auto` or `off`):

- **`auto` *(default)*:** If the file is open in Excel with **no unsaved changes**, captures the window position/size, active sheet, zoom, scroll offset, and selection → closes Excel → writes via `openpyxl` → reopens in Excel and restores the exact view. If the file has **unsaved manual edits** in Excel, refuses to overwrite and returns a clear warning so your edits are never lost.
- **`off`:** Never checks or touches live Excel during `save_workbook`.

> **Note on `excel_live_close`:** `M365_MCP_LIVE_SYNC=auto` applies to file-level `save_workbook`. If you explicitly call `excel_live_close`, Excel will close the workbook and leave it closed—simply omit `excel_live_close` if you want the workbook to stay open in Excel.

### Formula Overwrite Guard (`M365_MCP_FORMULA_GUARD`)

Prevents AI models from silently destroying live Excel formulas across all 6 write tools (`write_cell`, `write_range`, `batch_write_ranges`, `excel_live_write_cell`, `excel_live_write_range`, `excel_live_batch_write_cells`). Values are case-insensitive:

- **`literals_only` *(default)*:** Atomically blocks **Formula → Hardcoded Literal / Blank (`None` / `""`)** overwrites before modifying any cell and returns `status: "confirmation_required"` with the blocked cells so the model stops and asks for your approval (retrying with `allow_formula_overwrite=true` only if approved). Legitimate **Formula → New Formula** updates are allowed and reported via `"formulas_updated": N`.
- **`strict`:** Blocks **any** overwrite of an existing formula cell (including Formula → Formula) unless `allow_formula_overwrite=true` — ideal for finalized valuation/board models where only input cells should be edited.
- **`off`:** Disables the pre-write formula guard.

### Focus-Safe Background Multitasking (`M365_MCP_BACKGROUND_MODE`)

Prevents live Office automation (`excel_live_open`, `excel_live_create`, `word_live_open`, `word_live_create`, PowerPoint opens, and PDF exports) from stealing keyboard focus while you work in other apps — or even while typing inside *another* Microsoft Excel workbook or Word document:

- **`no_focus` *(default)*:** Launches trusted files in the background (`open -g -j`), overrides model-passed `activate=True`, immediately minimizes newly opened MCP Office windows (`collapsed = true`), and restores your previously active Excel workbook or Word document so stray keystrokes never land in an MCP-managed file (while still auto-restoring cleanly if you double-click the file in Finder).
- **`strict`:** Applies the same focus suppression and hides newly opened MCP Excel windows (`visible = false`, with safe minimize fallback on Word) for maximum same-app isolation.
- **`off`:** Restores legacy behavior (honors caller's `activate` parameter without window isolation).

---

### MCP Client Configuration

#### For Google Antigravity (Frontier Plugins, Settings Apps & `/sjr-agwsofficeinit`)

Run the 1-command installer from the repository root to install **`Sjr Excel 365 Mac MCP`** (34 Frontier + Compact tools + **Excel MCP Settings** left-panel UI), **`Sjr Word and PPT 365 MCP`** (38 tools, or 50 with `CHARTS` + **Word and PPT MCP Settings** left-panel UI), and the global **`/sjr-agwsofficeinit`** Work Agent Workspace Initializer skill. Both Settings panels expose all 23 stdio `M365_MCP_*` environment variables, full `CHARTS` + validated custom profile selection (keeping `COMPACT` strictly free of charts), Multi-Workspace Template Profiles, and dynamic cross-suite Advanced controls:

```bash
python3 antigravity/install.py
```

See [**`antigravity/README.md`**](antigravity/README.md) for full setup documentation and [**`antigravity/ANTIGRAVITY_STRESS_TEST_SUITE.md`**](antigravity/ANTIGRAVITY_STRESS_TEST_SUITE.md) for the 9-Phase Workspace-scoped stress-test suite.

#### For Bionic / LM Studio (Recommended Local-Model Setup)

Register two entries pointing to the same server `.venv`:
1. **`m365-mac-mcp` (Excel)** — always enabled:
   - **Command:** `/path/to/m365-mac-mcp/.venv/bin/python`
   - **Args:** `["/path/to/m365-mac-mcp/src/m365_mac_mcp_server.py"]`
   - **Env:** `M365_MCP_PROFILE=excel,compact` (or `excel`), `M365_MCP_LIVE_SYNC=auto`, `M365_MCP_FORMULA_GUARD=literals_only`
   - **Description:** `m365-mac-mcp (Excel) for reading, editing, formatting, auditing, and live recalculating .xlsx/.xlsm workbooks.`
2. **`Word and PPT 365 MCP`** *(avoid `&` in MCP server names so clients never HTML-escape it to `&amp;`)* — set to **Hide from agent unless mentioned** so it uses zero context until you `@`-mention it:
   - **Env:** `M365_MCP_PROFILE=word,powerpoint`

**Recommended LM Studio / Bionic settings for `Qwen3.6 35B A3B — GGUF Q6_K` (fastest daily driver, ~29 GB) or `Q8_0` (~38 GB) (full screenshots & system prompt in [`Sample Model Config/`](Sample%20Model%20Config/)):**
- **Context & Performance:** `Context Length = 65536`, `GPU Offload = 40`, `CPU Thread Pool Size = 6`, `Evaluation Batch Size = 2048`, `Physical Batch Size = 512`, `Max Concurrent Predictions = 1`, `Flash Attention = ON`
- **Generation & Reasoning:** `Temperature = 0.3`, `Context Overflow = Stop at Limit`, `Reasoning Budget = 2048` (`"I have to answer now."`), `Preserve Thinking = OFF` *(keeps context lean & 2–3× faster; MCP `cell_map`, live `check_office_status(skill_name=..., working_dir=...)`, and save linter carry ground-truth state across turns)*
- **Memory:** `Offload KV Cache to GPU = ON`, `Unified KV Cache = ON`, `Context Checkpoints = 32`, `Keep Model in Memory = ON`, `Try mmap() = ON`, `Speculative Decoding = Off` *(after editing Model Defaults, eject & reload the model or restart Bionic to flush cached KV checkpoints)*
- **Sampling:** `Top K = 20`, `Top P = 0.95`, `Min P = 0.05`, `Repeat Penalty = 1.0` (`Off` — prevents JSON quote corruption on large 2D arrays), `Presence Penalty = 0.2` (`On` — gently prevents repetitive tool loops without corrupting JSON), `Number of Experts = 8`
- **Shell Commands (Strongly Recommended in Bionic):** Click the command-approval icon next to `+` in the Bionic chat composer and set **Command approvals → `Off` (*Don't allow shell commands*)**. This enforces zero Python/bash bypasses at the client level, protects your Office files, and keeps local models routed 100% through `m365-mac-mcp`.
- **System Prompt:** Copy [`Sample Model Config/SYSTEM_PROMPT.md`](Sample%20Model%20Config/SYSTEM_PROMPT.md) (`UNIVERSAL STERLING ENGINE v3.6.5`, Finance & M365 Specialist) into your client's System Prompt so the agent stays concise, anchors MCP routing (`check_office_status`) cleanly across both wrapper clients (Bionic) and native MCP CLIs, uses Smart Hybrid Live-First editing on open workbooks, inspects native styles via `inspect_workbook(sections=...)` on existing corporate models before styling new tabs, avoids built-in folder/shell bypasses, respects `M365_MCP_FORMULA_GUARD`, and uses your custom Finance `skills/` cleanly.
  > **Disclosure:** Applying `Sample Model Config/SYSTEM_PROMPT.md` **highly customizes the model for financial modeling, corporate valuation, Excel/VBA, and Microsoft 365 work only**. If you also use Bionic / LM Studio for general chat or non-finance coding, apply this prompt inside a dedicated Finance Project rather than as your global default.

#### For Claude Desktop
Edit `~/Library/Application Support/Claude/claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "m365-mac-mcp": {
      "command": "/path/to/m365-mac-mcp/.venv/bin/python",
      "args": ["/path/to/m365-mac-mcp/src/m365_mac_mcp_server.py"],
      "env": {
        "M365_MCP_PROFILE": "full",
        "M365_MCP_LIVE_SYNC": "auto"
      }
    }
  }
}
```

#### For Cline (VS Code)
Edit your Cline MCP settings:

```json
{
  "mcpServers": {
    "m365-mac-mcp": {
      "command": "/path/to/m365-mac-mcp/.venv/bin/python",
      "args": ["/path/to/m365-mac-mcp/src/m365_mac_mcp_server.py"],
      "env": {
        "M365_MCP_PROFILE": "excel,word",
        "M365_MCP_LIVE_SYNC": "auto"
      }
    }
  }
}
```

#### For Gemini Mac App & Gemini CLI

- **Local `stdio` (Gemini CLI `~/.gemini/settings.json` or `stdio`-capable desktop clients):**
```json
{
  "mcpServers": {
    "m365-mac-mcp": {
      "command": "/path/to/m365-mac-mcp/.venv/bin/python",
      "args": ["/path/to/m365-mac-mcp/src/m365_mac_mcp_server.py"],
      "env": {
        "M365_MCP_PROFILE": "full",
        "M365_MCP_LIVE_SYNC": "auto"
      }
    }
  }
}
```
- **Opt-in Streamable HTTP (for URL-based Gemini Mac App connectors):**
```bash
M365_MCP_PROFILE=full \
M365_MCP_LIVE_SYNC=auto \
M365_MCP_AUTH_TOKEN="<your-random-secret>" \
/path/to/m365-mac-mcp/.venv/bin/python /path/to/m365-mac-mcp/src/m365_mac_mcp_server.py \
  --transport streamable-http --host 127.0.0.1 --port 8000 --path /mcp
```
  Connect your client to `http://127.0.0.1:8000/mcp` (or your HTTPS tunnel URL, adding the tunnel hostname to `M365_MCP_ALLOWED_HOSTS`) with header `Authorization: Bearer <your-random-secret>`.
- **macOS Permissions Note:** When launched via `stdio` by Gemini.app, macOS grants Automation (Excel/Word AppleScript) and Files & Folders permissions to **Gemini.app** independently of Antigravity, Bionic, or Terminal. All tools declare MCP `ToolAnnotations` (`readOnlyHint`, `destructiveHint`, `openWorldHint=false`) and Gemini-safe schemas with zero `anyOf` nodes.

---

## Tool Reference (107 Standard Tools + 6 Frontier Analyzer Tools = 113 Total)

### Excel File-Level Tools (34)
| Category | Tools |
| --- | --- |
| **Lifecycle** | `create_workbook`, `open_workbook`, `close_workbook`, `save_workbook`, `list_active_workbooks` |
| **Inspection & Audit** | `inspect_workbook`, `audit_workbook_formulas` *(both accept `workbook_id` or `file_path` directly)* |
| **Worksheets** | `list_worksheets`, `add_worksheet`, `rename_worksheet`, `delete_worksheet`, `set_active_worksheet` |
| **Read & Write** | `read_cell`, `read_range`, `write_cell`, `write_range`, `add_formula`, `batch_write_ranges` |
| **Formatting & Styles** | `format_range`, `format_worksheet`, `batch_format_workbook`, `set_column_widths`, `list_cell_styles`, `apply_cell_style` |
| **Tables & Charts** | `add_excel_table`, `update_excel_table_style`, `create_chart`, `excel_chart_list`, `excel_chart_inspect`, `excel_chart_update`, `excel_chart_delete` |
| **Data Validation** | `add_data_validation`, `list_data_validations`, `clear_data_validations` |

### Excel Live-App Tools (21)
| Category | Tools |
| --- | --- |
| **Lifecycle** | `excel_live_list_workbooks`, `excel_live_create`, `excel_live_open`, `excel_live_save`, `excel_live_recalc_and_save`, `excel_live_close` |
| **Worksheets** | `excel_live_list_worksheets`, `excel_live_add_worksheet`, `excel_live_rename_worksheet`, `excel_live_activate_worksheet`, `excel_live_reorder_sheets` |
| **Read & Write** | `excel_live_read_range`, `excel_live_write_cell`, `excel_live_write_range`, `excel_live_batch_read_ranges`, `excel_live_batch_write_cells`, `excel_live_test_scenarios` |
| **Views & Inspection** | `excel_live_circle_invalid`, `excel_live_custom_views`, `excel_live_update_table_style`, `excel_view_capabilities` |

#### Verified Excel for Mac `16.115` Scripting Capabilities
| Feature | Support | Tool / Notes |
| --- | --- | --- |
| Live recalculation & bulk range reads | Supported | `excel_live_read_range`, `excel_live_batch_read_ranges`, `excel_live_write_cell`, `excel_live_batch_write_cells` |
| Circle / Clear Invalid Data | Supported | `excel_live_circle_invalid` (`circle invalid` / `clear circles`) |
| Custom Views (list & show) | Supported | `excel_live_custom_views` (`list` / `show`) |
| Native Table Styles | Supported | `excel_live_update_table_style` & `update_excel_table_style` |
| Focus Cell / Focus Cell Color / Auto-Highlight | Manual UI only | Not exposed in `Excel.sdef`; reported by `excel_view_capabilities` |

### Word File-Level Tools (23)
| Category | Tools |
| --- | --- |
| **Lifecycle & Metadata** | `create_document`, `open_document`, `close_document`, `save_document` *(optional `refresh_fields` + `close_after`)*, `list_active_documents`, `set_document_properties` |
| **Reading & Audit** | `read_document` *(deduplicated paragraphs; `outline_only=True` structural outline; opt-in `include_full_text=True`)*, `read_tables`, `word_audit_layout` *(hybrid live pagination + static OOXML chart/break audit)* |
| **Content & Batch Editing** | `word_batch_edit` *(atomic ordered multi-op batch + rollback)*, `add_heading` *(auto-bookmarked)*, `add_paragraph` *(inline runs + callout boxes)*, `insert_paragraph`, `delete_paragraph`, `replace_document_text`, `add_list` |
| **Images, Layout & References** | `add_image_to_document`, `configure_document_layout` *(page setup + global `defaults` + landscape header auto-fit)*, `add_document_reference` *(TOC `<w:sdt>`, TOF/TOT/TOE, captions, cross-references, citations, Bibliography)*, `add_footnote` |
| **Styling & Tables** | `format_paragraph`, `add_table` *(captions + `table_preset` + accounting rows + cantSplit)*, `format_table`, `update_table_cell` |

### Word Live-App Tools (9)
`word_live_list_documents`, `word_live_create`, `word_live_open`, `word_live_read`, `word_live_write`, `word_live_replace_text`, `word_live_update_fields`, `word_live_save`, `word_live_close`

### Word Native Chart Tools (6, Opt-In `CHARTS` Role / `FULL`)
`word_chart_create`, `word_chart_update`, `word_chart_data`, `word_chart_list`, `word_chart_export_image`, `word_chart_delete`

### PowerPoint Tools (8 Core + 6 Opt-In `CHARTS` Role / `FULL`)
`create_presentation`, `add_slide`, `batch_add_slides`, `add_text_to_slide`, `add_image_to_slide`, `add_speaker_notes`, `save_presentation` *(.pptx, .png, .jpg, .pdf)*, `list_active_presentations`
- **PowerPoint Charts (`CHARTS` / `FULL`):** `ppt_chart_create`, `ppt_chart_update`, `ppt_chart_data`, `ppt_chart_list`, `ppt_chart_export_image`, `ppt_chart_delete`

### Utility & MCP Resources (1 Tool + 1 Resource)
- `check_office_status` — Reports installed Office apps, active profile, registered tool count, and `live_sync_mode`.
- `m365-mac-mcp://status` — Read-only MCP resource returning the same server status payload.

---

## Example Workflows

### 1. Audit & Format an Excel Financial Model (File-Level)
```python
# 1. Inspect and audit a workbook directly by file path
summary = await inspect_workbook(file_path="~/Desktop/Model.xlsx")
audit = await audit_workbook_formulas(file_path="~/Desktop/Model.xlsx")

# 2. Open, batch-format across sheets, add validation & table, and save
wb = await open_workbook(file_path="~/Desktop/Model.xlsx")
await batch_format_workbook(
    workbook_id=wb["workbook_id"],
    operations=[
        {
            "sheet_name": "Income Statement",
            "freeze_panes": "B2",
            "auto_fit_columns": True,
            "auto_color_financial_model": True,
            "styles": [
                {"range": "A1:G1", "bold": True, "bg_color": "1F4E78", "font_color": "FFFFFF"},
                {"range": "B2:F15", "number_format": "#,##0"}
            ]
        }
    ]
)
await add_excel_table(
    workbook_id=wb["workbook_id"],
    sheet_name="Income Statement",
    table_range="A1:G16",
    table_name="IS_Table",
    table_style="TableStyleLight9"
)
await add_data_validation(
    workbook_id=wb["workbook_id"],
    sheet_name="Income Statement",
    cell_range="I1",
    validation_type="list",
    formula1=["Base", "Bull", "Bear"]
)
await save_workbook(workbook_id=wb["workbook_id"])
```

### 2. Live Excel Recalculation Check
```python
await excel_live_open(file_path="~/Desktop/Model.xlsx", activate=True)
baseline = await excel_live_batch_read_ranges(
    workbook_name="Model.xlsx",
    ranges=[
        {"sheet_name": "Income Statement", "cell_range": "F2:F15"},
        {"sheet_name": "Balance Sheet", "cell_range": "F12:F27"},
    ]
)
await excel_live_write_cell(
    workbook_name="Model.xlsx",
    sheet_name="Income Statement",
    cell="F2",
    value=450000,
    recalculate=True
)
updated = await excel_live_read_range(
    workbook_name="Model.xlsx",
    sheet_name="Income Statement",
    cell_range="F15"
)
await excel_live_save(workbook_name="Model.xlsx")
```

### 3. Create a Styled Word Report
```python
doc = await create_document(title="Executive Summary")
await add_heading(
    document_id=doc["document_id"],
    text="Q4 Financial Overview",
    level=1,
    formatting={"font_name": "Calibri", "font_color": "1F4E78"}
)
await add_table(
    document_id=doc["document_id"],
    rows=3,
    columns=3,
    data=[["Metric", "FY24", "FY25"], ["Revenue", "$391B", "$416B"], ["Net Income", "$94B", "$112B"]],
    column_widths=[2.5, 1.5, 1.5],
    header_formatting={"bold": True, "bg_color": "1F4E78", "font_color": "FFFFFF"},
    alternating_row_color="F2F6FA",
    repeat_header=True
)
await save_document(document_id=doc["document_id"], file_path="~/Desktop/Report.docx")
```

---

## Testing

Run the full unit and integration test suite with the project virtual environment:

```bash
.venv/bin/pytest tests/ -v
```

This runs **179 tests** across 10 test modules covering:
- Excel file-level read/write, `header_metadata` 4-line institutional headers & Smart Magnitude scaling, layout-agnostic multi-table semantic analysis (`src/utils/sheet_layout.py`), sparse `ws._cells` 500k+ ghost-sheet scanning, `batch_write_ranges` (`fill_formula` 1D/2D & dict translation, aliases, quote sanitization, single-active-workbook `workbook_id` auto-resolution), batch formatting, named styles, tables, cross-sheet charts, data validation, lossless `x14` extensions, Threaded Comments/Notes, Scenario Manager preservation/CRUD/apply, R1C1 formula auditing & save linters, atomic `os.replace()` saves, `M365_MCP_FORMULA_GUARD` (`literals_only`/`strict`/`off`), and `M365_MCP_LIVE_SYNC` view-restore / unsaved-edits protection.
- Frontier Mode (`M365_MCP_MODE=frontier`): 15-to-45-tab mapping (with auto-compaction above 25 tabs), 40,000-formula sheet slicing and row-bucketed tracing, sparse reads, cross-sheet search, multi-hop trace, full-workbook audit, incremental diff, and `excel_live_test_scenarios`.
- Word & PowerPoint capabilities and native charts: optional `document_id` / `presentation_id` auto-resolution, Word deferred working-copy saves, `word_live_save` dirty-edit guard (`UnsavedInMemoryEditsError`), rich `.docx` paragraph/table/layout/TOC styling, 16:9 widescreen decks, 1-call `batch_add_slides`, and independent native `word_chart_*` / `ppt_chart_*` classic + `chartEx` chart suites.
- Multi-Workspace Template Profiles, strict per-workspace template isolation, Antigravity plugins/installer/Settings Apps env-var & profile drift guards, `/sjr-agwsofficeinit` workspace guards, security & session isolation (`ContextVar`, MCP project-folder write protection, `M365_MCP_BLOCKED_DIRS`, `M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR`), AFK (`awaiting_user_action: true`) hard-stop guards, and automated validation of all 9 Finance `skills/*/SKILL.md` playbooks.

---

## Troubleshooting

### Permission Issues (`-1743` / "Not authorized to send Apple events")
1. Open **System Settings** → **Privacy & Security** → **Automation** and enable Excel, Word, and PowerPoint for your MCP host app.
2. Open each Office app manually at least once to finish initial licensing/first-run dialogs.
3. Restart your terminal or MCP client after granting permissions.

### Live Excel Calls Time Out or Hang
- Check if Excel has an open modal dialog (e.g., **Save As**, **Grant Access**, or an alert) or if a cell is actively in **Edit Mode** (cursor blinking inside the formula bar). Press `Esc` in Excel and retry.
- `create_workbook(..., open_in_excel=True)` and `create_document(..., open_in_word=True)` automatically skip opening unnamed `/tmp` UUID files to avoid macOS sandbox **Grant Access** prompts; save the file to a normal folder (like `~/Desktop` or your workspace) before opening in the live app.

### Formula Cells Show `null` After `save_workbook`
- File-level `openpyxl` writes formulas to disk without running Excel's calculation engine, so cached evaluated values are empty until Excel recalculates them. Use `excel_live_open` + `excel_live_read_range` (or `M365_MCP_LIVE_SYNC=auto` with the file open in Excel) to evaluate and read live calculated values.

### Import / Environment Errors
- Ensure your MCP client config points directly to `.venv/bin/python` rather than system `python3`.
- Verify dependencies with `.venv/bin/pip install -r requirements.txt`.

---

## Project Structure

```text
m365-mac-mcp/
├── src/
│   ├── m365_mac_mcp_server.py        # Main MCP server, tool registration, profiles & session hooks
│   ├── office365_mcp_server.py       # Backwards-compatible deprecation shim
│   ├── frontier/                     # Isolated Frontier Mode 15-45 tab engine (analyzer, dependency_graph, snapshot_cache, register)
│   ├── charts/                       # Independent native Word & PowerPoint classic + chartEx studio chart engine
│   ├── controllers/
│   │   ├── excel_controller.py       # ExcelController facade composing modular domain mixins
│   │   ├── excel/                    # Modular Excel mixins (io_lifecycle, reader, writer, charts_tables, formatter, constants)
│   │   ├── word_controller.py        # File-level Word (python-docx), rich styling & deferred save
│   │   └── powerpoint_controller.py  # File-level PowerPoint (python-pptx) & batch_add_slides
│   ├── integrations/
│   │   ├── applescript_bridge.py     # AppleScriptBridge facade composing modular bridge mixins
│   │   └── applescript/              # Modular AppleScript mixins (base, word_bridge, excel_core, excel_io, ppt_bridge)
│   └── utils/
│       ├── config.py                 # Env & JSON configuration
│       ├── handle_store.py           # Event-loop-safe per-handle locks & MCP 2026-07-28 session visibility
│       ├── logger.py                 # stderr-only structured logging
│       ├── sheet_layout.py           # 2D semantic multi-table layout, dropdown guards & Smart Magnitude analyzer
│       └── validators.py             # Session-scoped path resolution, write fences & atomic saves
├── antigravity/
│   ├── README.md                     # Google Antigravity from-scratch setup & usage guide
│   ├── install.py                    # Zero-dependency installer/updater for plugins, Settings Apps & skill
│   ├── ANTIGRAVITY_STRESS_TEST_SUITE.md  # 9-Phase / 13-Chat / 92-Endpoint Workspace-scoped stress test
│   ├── plugins/                      # Anonymized Excel & Word-PPT plugins + interactive Settings MCP Apps
│   └── skills/sjr-agwsofficeinit/    # Global `/sjr-agwsofficeinit` Work Agent Workspace Initializer skill
├── tests/
│   ├── test_antigravity_suite.py
│   ├── test_basic.py
│   ├── test_excel.py
│   ├── test_excel_extensions.py
│   ├── test_frontier_mode.py
│   ├── test_template_profiles.py
│   ├── test_v350_efficiency_fixes.py
│   ├── test_word_excel_rw.py
│   ├── test_word_ppt_capabilities.py
│   └── test_word_ppt_charts.py
├── docs/
│   ├── EXECUTIVE_COMPARISON_MATRIX.md          # Standalone 16GB/32GB/64GB M4 comparison matrix
│   └── HARDWARE_AND_PROFILE_GUIDE.md           # 16GB/32GB/64GB M4 model & M365_MCP_PROFILE guide
├── Model-MCP Stress Test/
│   └── STRESS_TEST_SUITE.md                    # 9-Phase / 13-Chat model-agnostic stress-test suite (all 106 standard tools)
├── Sample Model Config/
│   ├── SYSTEM_PROMPT.md                        # Recommended Qwen3.6 Finance & M365 system prompt
│   ├── SYSTEM_PROMPT_FRONTIER.md               # Frontier Mode system prompt for Gemini, Claude & GPT
│   ├── SYSTEM_PROMPT_GEMMA4_26B_A4B.md         # Dedicated Gemma 4 26B A4B system prompt
│   ├── SYSTEM_PROMPT_GEMMA4_31B.md             # Dedicated Gemma 4 31B system prompt
│   └── SYSTEM_PROMPT_NEMOTRON3_NANO_OMNI.md    # Dedicated Nemotron 3 Nano Omni system prompt
├── skills/                                     # 9 Ready-to-use Finance Skills (SKILL.md); see skills/README.md
│   ├── README.md
│   ├── financial-statement-extractor/SKILL.md
│   ├── historical-3stmt-rebuilder/SKILL.md
│   ├── wall-street-formatter/SKILL.md
│   ├── model-auditor/SKILL.md
│   ├── live-what-if-runner/SKILL.md
│   ├── three-statement-projector/SKILL.md
│   ├── capex-project-analyzer/SKILL.md
│   ├── dcf-investment-template-builder/SKILL.md
│   └── boardroom-brief-generator/SKILL.md
├── requirements.txt
├── requirements-frontier.txt
├── CHANGELOG.md
├── LICENSE
├── NOTICE
└── README.md
```

## Author & License

- **Author:** Sterling Jimenez, Ph.D. (development@sterlingjimenez.com)
- **Non-Commercial / Personal & Academic Use:** Free under the **Custom Non-Commercial / Source-Available License**; see [LICENSE](LICENSE).
- **Commercial Use:** Requires a separate commercial license; contact **Sterling Jimenez, Ph.D.** at `development@sterlingjimenez.com`.
- **Upstream Attribution:** Preserved MIT attribution for the original `macos-office365-mcp-server` foundation is in [NOTICE](NOTICE).

## Acknowledgments

- Built with the Model Context Protocol (MCP)
- Uses `openpyxl`, `python-docx`, and `python-pptx` for file-level Office manipulation
- Uses macOS AppleScript (`osascript`) for native Microsoft Excel and Word automation
- Based on the original `macos-office365-mcp-server` proof-of-concept by Adam Bluhm (https://www.linkedin.com/in/bluhmadam/)
