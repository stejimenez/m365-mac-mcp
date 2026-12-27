# Changelog

All notable changes to **Microsoft 365 for Mac MCP (`m365-mac-mcp`)** are documented in this file.

This project follows [Semantic Versioning (`MAJOR.MINOR.PATCH`)](https://semver.org/):
- **MAJOR (`X.0.0`)**: Breaking architectural or API changes
- **MINOR (`2.X.0`)**: Backward-compatible new features, tools, or skills
- **PATCH (`2.1.X`)**: Bug fixes, hardening, and documentation updates

---

## [v3.6.5] - 2026-12-27

### Added
- **MCP Security Primitives & Hardened Auth (`src/utils/mcp_security.py`, `src/m365_mac_mcp_server.py`, `tests/test_mcp_security.py`):**
  - Added tool-poisoning detection on registered descriptions, schemas, instructions, and dynamically loaded skills, plus canonical SHA-256 startup tool-surface pinning (`--export-tool-manifest`, `--verify-tool-manifest`, `M365_MCP_TOOL_MANIFEST`) and runtime anti-rug-pull drift checks.
  - Added opt-in per-human short-lived HS256 JWT (`M365_MCP_JWT_SECRET`, `--mint-token`) and hashed revocable token-registry (`M365_MCP_AUTH_TOKENS_FILE`) HTTP authentication, `file:` / `keychain:` secret-reference resolution, `M365_MCP_ALLOWED_CLIENTS` allowlist, tamper-evident hash-chained 0600 audit logs, and shadow-server / plaintext-secret config auditing (`--audit-security`).

### Fixed & Hardened
- **macOS Case-Insensitive Write-Fence Protection (`src/utils/validators.py`, `src/utils/mcp_security.py`):** Fixed APFS case-insensitive path comparisons in `_is_path_inside()` and `audit_mcp_config_dict()` so mixed-case or lowercase paths can never bypass MCP project-folder, `M365_MCP_BLOCKED_DIRS`, system-folder, or `M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR` write fences.
- **XXE & DTD Entity-Expansion Hardening (`src/utils/ooxml_preserve.py`, `src/utils/word_ooxml.py`, `src/controllers/word_controller.py`, `src/charts/ooxml_classic.py`):** Added `parse_xml_safe()` (rejecting `<!DOCTYPE`/`<!ENTITY` and disabling entity resolution, DTD loading, and network access) across all 9 `lxml` XML parse call sites.
- **Session-Isolated Handle Eviction (`src/utils/handle_store.py`):** Prevented `_evict_clean_handle()` from evicting another active MCP session's open workbook, document, or presentation under multi-session HTTP/SSE transport.
- **Word Chart `sips` Cleanup (`src/charts/word_charts.py`):** Routed `/usr/bin/sips` timeout and cancellation cleanup through `_terminate_and_reap()` to avoid `ProcessLookupError` and unbounded wait hangs.
- **Single-Pass Excel Post-Save ZIP Rewrite (`src/controllers/excel/io_lifecycle.py`, `comments_ooxml.py`, `scenarios_ooxml.py`, `extensions_ooxml.py`):** Merged VML/threaded comments, Scenario Manager, and `x14` worksheet extension patching into one atomic ZIP rewrite pass after `wb.save()`.
- **Antigravity Settings App Deduplication & Refactoring (`antigravity/shared/`, `antigravity/install.py`, `src/controllers/excel/formatter.py`, `src/integrations/applescript/excel_io.py`):** Extracted shared `settings_core_base.py` and `settings_server_base.py` bundled by `antigravity/install.py` (~1,100 duplicated lines removed), centralized `normalize_hex_color()` in `src/utils/validators.py`, and split oversized batch formatter and live Excel writer functions into focused job helpers.

---

## [v3.6.4] - 2026-12-24

### Added
- **Word Native References, Auto-Bookmarked Cross-References & OOXML Bibliography (`src/utils/word_ooxml.py`, `src/controllers/word_controller.py`, `src/m365_mac_mcp_server.py`):**
  - Extended `add_document_reference` (zero extra tools) with native Word `<w:sdt>` Automatic Table of Contents (`automatic_1`, `automatic_2`, `custom`, `min_level`..`max_level`, `show_page_numbers`, `include_hyperlinks`), Tables of Figures/Illustrations/Tables/Equations, mid-document `paragraph_index` insertion, auto-bookmarked `caption` (`_Ref...` + paired `_lbl` bookmark), inline hyperlinked `cross_reference` (`REF`/`PAGEREF` by `target_bookmark` or `target_text`, with `match_text`/`replace_match`), inline `citation` (`CITATION`), and native ISO/IEC 29500-1 `customXml` `b:Sources` + `<w:sdt>` `bibliography` (`APA`, `MLA`, `Chicago`, `IEEE`, `Harvard`).
  - Added automatic Word bookmarks to `add_heading`, `add_table` (with optional `caption`, `caption_label`, `caption_position`, `bookmark_name`), `add_image_to_document`, and `word_chart_create`.
- **Two-Pass On-Demand Live Word Refresh (`word_live_update_fields`, `src/integrations/applescript/word_bridge.py`):**
  - Reordered live refresh into deterministic passes (Pass 1: body fields, captions, citations, bibliographies, footnotes/endnotes, headers/footers; Pass 2: TOCs and Tables of Figures; Pass 3: `REF`/`PAGEREF` cross-reference re-pass after pagination shifts) with optional `targets` filtering and granular counts.
- **High-ROI Word Batch Authoring, Layout Audit, Defaults, Outline Mode & Curated `report_builder` Profile:**
  - Added `word_batch_edit` (ordered atomic multi-op Word batch with in-memory snapshot rollback on error or `CancelledError`) and `word_audit_layout` (hybrid live Word pagination for `page_count`, `blank_pages`, `orphan_tables` + static OOXML chart-axis and break/table/heading diagnostics, with `static_only=True` and internal temp-file guards).
  - Added global document `defaults` (`body_alignment`, `footnote_alignment` in `word/footnotes.xml`, `font_name`, `font_size`, `line_spacing`, `table_preset`) on `create_document` and `configure_document_layout`, compact `outline_only=True` on `read_document`, quiet write receipts (`char_count` instead of echoed paragraph text), and compound `close_after=True` on `save_document`.
  - Added the 19-tool cross-app `M365_MCP_PROFILE=report_builder` profile (6 Excel Frontier read/audit tools + 13 Word batch/chart/reference/audit/save/refresh tools), synced across both Antigravity Settings Apps.

### Fixed
- **Landscape Full-Bleed Header Auto-Fit (`src/controllers/word_controller.py`):** Rescales full-bleed page-width template header/footer accent banners (`8.50"` -> `11.00"`) when switching sections between portrait and landscape.
- **Single-Axis Combo Charts (`src/charts/ooxml_classic.py`):** Preserved single-axis rendering for `combo` charts with per-series `chart_type` variants (`line_markers`, `line_smooth`, etc.) and `axis="primary"` without emitting an orphan secondary `valAx`.
- **Unified `v3.6.4` Sync:** Synced code, Antigravity plugin manifests (`Sjr Excel 365 Mac MCP (v3.6.4)`, `Sjr Word and PPT 365 MCP (v3.6.4)`), Settings Apps, system prompt headers, and docs to `v3.6.4`.

---

## [v3.6.3] - 2026-12-23

### Fixed
- **Combo Chart Primary-Axis Line Series (`src/charts/ooxml_classic.py`):** Honored explicit `axis="primary"` on `combo` line series (shared across Word and PowerPoint) so primary-axis target/reference lines plot on primary `valAx` (`100002`) without creating an unwanted secondary Y-axis (`100003`), while keeping `axis="secondary"` and omitted-axis lines backwards-compatible.
- **`word_live_update_fields(save_after=True)` CloudStorage/Dropbox HFS Save Quirk (`src/integrations/applescript/word_bridge.py`, `src/integrations/applescript/base.py`):** Skipped the redundant HFS `full name` probe when `file_path` is already verified, added a `.docx` AppleScript `save as ... file format format document` fallback when bare `save targetDoc` fails on CloudStorage paths, and preserved leading macOS root segments (`/Users`, etc.) in `_normalize_office_full_name` when Word omits the volume prefix.
- **Unified `v3.6.3` Sync:** Synced code, Antigravity plugin manifests (`Sjr Excel 365 Mac MCP (v3.6.3)`, `Sjr Word and PPT 365 MCP (v3.6.3)`), Settings Apps, system prompt headers, and docs to `v3.6.3`.

---

## [v3.6.2] - 2026-12-23

### Added
- **Native Word Footnotes (`add_footnote`, `src/controllers/word_controller.py`, `src/m365_mac_mcp_server.py`):**
  - Added `@_tool(app="word")` (`compact=True`) `add_footnote(...)` writing ISO/IEC 29500-1 §17.11 compliant `word/footnotes.xml` (including Office 365 for Mac required `separator` and `continuationSeparator` nodes, `FootnoteReference` superscript & `FootnoteText` styles, and `word/settings.xml` `<w:footnotePr>`) and inserting `<w:footnoteReference>` superscripts into any body paragraph or table cell (optionally anchored immediately after `match_text`), with full round-trip preservation.
- **Generic BCP-47 Document Proofing Language Support (Word, PowerPoint, Excel & Charts):**
  - Added optional `language` parameter (validated/normalized via `normalize_bcp47_language()`) on `create_document`, `set_document_properties`, `create_presentation`, and `create_workbook`, propagating to `docProps/core.xml`, Word `styles.xml` (`docDefaults`/`Normal`/existing runs), PowerPoint `defaultTextStyle` and slide/notes runs, and classic/`chartEx` XML (`<c:lang>` and `lang="..."`).

### Fixed & Hardened
- **Chart Data-Label Controls & Gemini-Safe Schema Enrichment (`src/charts/`, `src/m365_mac_mcp_server.py`):**
  - Fixed global `elements={"data_labels": false}` (alongside `show_data_labels`) and added per-series `series[i].data_labels` overrides across classic OOXML and `chartEx` chart builders so dense line/target series can hide labels while primary bars keep them.
  - Enriched `word_chart_create`, `word_chart_update`, `ppt_chart_create`, `ppt_chart_update`, `add_table`, and `format_table` with compact, Gemini-safe (`0` `anyOf`/`oneOf`/`$ref`/`$defs`) sub-property schemas for `elements`, `axes`, `options`, `series`, and `cell_padding`.
- **Localized Caption Labels on `add_document_reference(kind="table_of_tables")`:** Respected explicit `label` values (such as `label="Tabla"` or `label="Tableau"`) instead of unconditionally overwriting to `"Table"`, while keeping `"Table"` as the default when omitted.
- **Portrait / Landscape Section Break Header/Footer Auto-Width (`configure_document_layout`):** Automatically clones, unlinks, and resizes inherited letterhead headers/footers (right/center tab stops, full-width tables, and horizontal divider rules while preserving logo relationships and skipping tall images) whenever printable width changes across section breaks without replacement headers/footers, and returns `printable_width_inches` and `printable_height_inches`.
- **Table `cell_padding` Units & `<w:tblCellMar>` Style Inheritance (`add_table`, `format_table`):** Explicitly documented `cell_padding` values in points (`pt`, `1 pt = 20 dxa`) and cleared per-cell `<w:tcMar>` overrides when `cell_padding={}` is passed so named table styles inherit cleanly.
- **Frontier Mode 45-Sheet Scaling & Performance (`src/frontier/`):** Added compact header previews and deduplicated `sheet_dependency_graph` on >25-tab workbooks, row-bucketed range-dependent indexing, `deque` BFS tracing, and `bisect` range counting, plus explicit `lxml>=5.0.0` in `requirements.txt`.
- **Unified `v3.6.2` Sync:** Synced all code, plugin manifests (`Sjr Excel 365 Mac MCP (v3.6.2)`, `Sjr Word and PPT 365 MCP (v3.6.2)`), `TOOL_COUNT_MAP` (`107` standard / `113` Frontier), Antigravity Settings Apps, `init_workspace.py`, system prompt headers, and docs to `v3.6.2`.

---

## [v3.6.1] - 2026-12-23

### Added
- **Opt-In Multi-Workspace Template Profiles (`src/utils/config.py`, `src/controllers/`, `src/m365_mac_mcp_server.py`):**
  - Added `M365_MCP_TEMPLATE_PROFILES_FILE` (default `~/.gemini/config/m365_template_profiles.json`, never auto-created) and `ServerConfig.excel_template` (`M365_MCP_EXCEL_TEMPLATE`) for per-workspace corporate template isolation across Word (`.dotx`/`.docx`), PowerPoint (`.potx`/`.pptx`), and Excel (`.xltx`/`.xlsx`/`.xlsm`).
  - Added optional `template_profile` and `working_dir` parameters to `create_document`, `create_presentation`, and `create_workbook`, plus `active_template_profile` (and safe `template_profiles_error` reporting) in `check_office_status`.
  - Enforces strict isolation: when a workspace matches a profile, blank template fields stay blank instead of falling back to global `M365_MCP_*_TEMPLATE` settings, and relative template paths cannot escape the matched profile's `templates_dir`.
- **Shared Template Profiles Editor in Antigravity Settings MCP Apps (`antigravity/plugins/*/app/`):**
  - Added `discover_template_files` (read-only) and `save_template_profiles` (atomic `0600` JSON writes with `.bak` rotation and symlink/system-path guards) to both `Sjr Excel 365 Mac MCP` and `Sjr Word and PPT 365 MCP` left-panel Settings Apps.
  - Added [tests/test_template_profiles.py](tests/test_template_profiles.py) covering longest-prefix and glob matching, strict isolation, controller/status integration, plugin parity, and audit regressions.

### Fixed & Hardened
- **Wildcard Specificity & Globstar Matching (`src/utils/config.py`):** Ranked workspace patterns by literal specificity first so broad wildcards (`/work/*/*`) cannot hijack exact entity profiles (`/work/acme`), and added zero-directory matching for `**` globs.
- **Fail-Closed Profiles Loading (`src/utils/config.py`, `src/m365_mac_mcp_server.py`):** Raised explicit `ValueError` when an existing `m365_template_profiles.json` contains invalid JSON, malformed schema, or points to a directory instead of silently falling back to global templates, while keeping `check_office_status` healthy.
- **Settings UI & Validator Safety (`antigravity/plugins/*/app/`):** Blocked relative `..` segments and unset `templates_dir` on relative profile templates, guarded directory targets before writing `mcp_config.json` with atomic temp cleanup, filtered `~$` lockfiles in Word/PPT global template discovery, prevented stale profile-list overwrites when switching `Shared Profiles File`, and preserved `templateProfiles.error` banners after Save/Reload.
- **Excel Chart Lifecycle Parity, Custom Brand Hex Palettes, Sizing & Combo Secondary-Axis Support (`src/controllers/excel/charts_tables.py`, `src/charts/`, `src/m365_mac_mcp_server.py`):**
  - Added 4 explicit Excel chart management tools (`excel_chart_list`, `excel_chart_inspect`, `excel_chart_update`, `excel_chart_delete`) on non-compact `EXCEL` profiles (keeping `EXCEL,COMPACT` lean) and enhanced `create_chart` with custom hex `colors`, inch sizing (`width`, `height`), axis titles/bounds/number formats, legend/data-label controls, and Mac-safe combo secondary-axis overlays (`secondary_data_range`).
  - Added top-level `colors` custom brand palette support across Word and PowerPoint (`word_chart_create`/`update`, `ppt_chart_create`/`update`) wired through classic OOXML, `chartEx` (`colors*.xml`), and static fallback renderers.
  - Added `audit_chart_xml_layout` and `audit_ooxml_package_charts` in `src/charts/design_system.py` to enforce zero title/axis/legend overlay collisions and valid combo axis placement across `.xlsx`, `.docx`, and `.pptx` outputs, verified with **173 passing tests**.
  - Added optional `categories_range` (non-adjacent same/cross-sheet 1D ranges for create, in-place update, and rebuild) and `smooth` (`line_markers` defaults to smooth with optional `smooth=False` override) on `create_chart` and `excel_chart_update`, plus automatic formula-linked string category detection (cached `data_only` values and read-only direct `=CellRef` resolution).
- **Unified `v3.6.1` Sync:** Synced all code, plugin manifests (`Sjr Excel 365 Mac MCP (v3.6.1)`, `Sjr Word and PPT 365 MCP (v3.6.1)`), Antigravity Settings Apps, `init_workspace.py`, system prompt headers, and docs to `v3.6.1`.

---

## [v3.6.0] - 2026-12-23

### Added
- **Independent Native Editable Word & PowerPoint Chart Suites (`src/charts/`, opt-in `CHARTS` profile role):**
  - Added 12 independent lifecycle tools (`word_chart_create`, `word_chart_update`, `word_chart_data`, `word_chart_links`, `word_chart_manage`, `word_chart_export` and matching `ppt_chart_*` tools), enabled via `M365_MCP_PROFILE=WORD,POWERPOINT,CHARTS`, `WORD,CHARTS`, `POWERPOINT,CHARTS`, or `FULL` while keeping `COMPACT` lean.
  - Supports classic OOXML `<c:chartSpace>` charts (Clustered/Stacked/100% Column & Bar, Variance, Tornado, Lollipop, Bullet, Line/Markers/Smooth/Stacked, Slope, Step, Area, Pie/Doughnut/Pie-of-Pie, Scatter, Bubble, Strip, Combo with dual axes, Stock/OHLC/Candlestick), Office 2016+ `chartEx` `<cx:chartSpace>` charts (Waterfall + Revenue/EBITDA/Cash Flow/CapEx bridge presets, Funnel, Treemap, Sunburst, Histogram, Box & Whisker, Pareto) with full schema-valid `style*.xml` and `colors*.xml` parts, native editable Office KPI Cards / Delta Badges / Bullet Gauges / Sparkline Cards / Heatmaps, and optional 300-DPI `matplotlib` static fallbacks (Sankey, Violin, Network, Marimekko).
  - Enforces **Excel-First Calculation Integrity** with dual `embedded` and `linked_excel` (`<c:externalData>` / `<cx:externalData>` + live refresh/relink/break) modes, rejecting formula strings inside Word/PPT chart sheets.
  - Covers in-place `change_type`, `switch_row_column`, primary/secondary axis configuration, Chart Elements (`+`), non-destructive Chart Filters (including hierarchical `hierarchy_levels` slicing), Word inline/floating layout & captions, PowerPoint slide alignment/z-order, and high-DPI PNG/PDF chart export.
- **Executive Studio Design System & 12-Color `executive_petrol` Default Theme (`src/charts/design_system.py`, `src/controllers/excel/charts_tables.py`):**
  - Ships curated studio themes (`executive_petrol` default with 12 WCAG-readable Deep Ocean Teal, Champagne Bronze & architectural mineral colors, plus `executive_navy`, `mckinsey_blue`, `bcg_teal`, `bain_crimson`, `modern_editorial`, `ibcs_monochrome`, and optional `colorblind_safe`).
  - Added executive styling and optional `theme` parameter to Excel's `create_chart` (supporting stacked/100% column & bar, horizontal bars, doughnut with `holeSize=62` and slice fills, area, scatter with circle markers, line markers/smooth, clean white cards with hairline borders, and automatic single-series legend suppression).
- **Boardroom Word & PowerPoint Capabilities & Lossless OOXML Preservation (`src/utils/ooxml_preserve.py`, `word_controller.py`, `powerpoint_controller.py`, `word_bridge.py`, `ppt_bridge.py`):**
  - Added lossless OOXML part/relationship/content-type preservation for `.docx` and `.pptx` round-trips, `add_image_to_document`, `configure_document_layout` (Portrait/Landscape sections, headers/footers, dynamic `PAGE`/`NUMPAGES` fields, cover-page suppression), `add_document_reference` (TOC, TOF, `SEQ` captions), inline mixed bold/italic formatting, KPI callout boxes, accounting subtotal/total table styling, `word_live_update_fields`, and PowerPoint slide/chart PNG/JPG/PDF export.

### Fixed & Hardened
- **Office 365 for Mac `chartEx` & Word Strict OOXML Compatibility (`ooxml_chartex.py`, `ooxml_classic.py`, `word_charts.py`, `ppt_charts.py`):**
  - Upgraded Word `compatibilityMode` unconditionally to `"15"`, enforced strict ECMA-376 child ordering on `w:p`, `w:pPr`, `w:tcPr`, `w:tcBorders`, and `w:tcMar`, attached mandatory companion `style*.xml`/`colors*.xml` parts with explicit theme `<a:latin>` font stamping, aligned `<cx:binCount val="..."/>`, `<cx:binSize val="..."/>`, `<cx:axisId val="..."/>`, `<cx:numDim type="size">`, and Pareto `ownerIdx="0"`/`<cx:units unit="percentage"/>` with live Office 365 for Mac builds, and stored `chartEx` metadata on `wp:docPr/@descr` / `p:cNvPr/@descr`.
  - Eliminated title/legend collisions on `chartEx` charts (bottom default legend + auto-centered title when `legend_position="top"`), placed Combo primary bar labels cleanly at `inEnd` with auto-contrast text, switched Treemap defaults to overlapping parent labels with crisp white inner text (preserving dark ink on `banner` layout), and guarded Combo secondary line color selection against `highlight_series` and 2-bar theme collisions.
- **Unified `v3.6.0` Release, Settings Apps & Skill Sync:**
  - Synced all code, plugin manifests (`Sjr Excel 365 Mac MCP (v3.6.0)`, `Sjr Word and PPT 365 MCP (v3.6.0)`), Antigravity Settings Apps (`CHARTS` profile selectors + updated `TOOL_COUNT_MAP`), `init_workspace.py`, `SYSTEM_PROMPT.md` (`theme="executive_petrol"`), `boardroom-brief-generator` (`3.6.0A`), and documentation to `v3.6.0`, verified with **165 passing tests** and `0` MCP static audit P0/P1 findings.

---

## [v3.5.0] - 2026-12-22

### Added
- **Lossless Excel 365 Worksheet OOXML Extensions (`extensions_ooxml.py`, `io_lifecycle.py`, `scenarios_ooxml.py`, `charts_tables.py`, `reader.py`, `sheet_layout.py`):**
  - Preserves worksheet `<extLst>` extensions across `open_workbook`, `create_workbook(template_path=...)`, `rename_worksheet`, `delete_worksheet`, and `save_workbook`, including Excel 365 cross-sheet `x14:dataValidations`, `x14:conditionalFormattings`, `x14:sparklineGroups`, and other relationship-free extensions while safely excluding relationship-bound `r:id` blocks to prevent Excel repair prompts.
  - Integrates `x14:dataValidations` natively into `add_data_validation` (auto-routing cross-sheet rules to native Excel 365 `x14` XML + multi-range `cell_range` support), `list_data_validations`, `clear_data_validations`, `inspect_workbook` (`data_validation_count`), `rename_worksheet` (rewriting cross-sheet `<xm:f>` formulas), and `collect_data_validation_cells` with zero MCP schema delta.
- **Single-Call Live Scenario Stress-Testing (`excel_live_test_scenarios`):**
  - Evaluates multiple override scenarios (`scenarios=[{name, overrides}]`) against `watch_ranges` (and optional `assert_checks`) in a single AppleScript batch, snapshotting original inputs beforehand and automatically restoring Base inputs (`restore_original=True`) with Formula Guard protection and rollback on error. Available in `frontier` mode (`34` tools in `EXCEL,COMPACT`) and full `EXCEL`/`FULL` profiles while keeping standard `EXCEL,COMPACT` strictly at `26` tools.
- **Chained Live Recalculation on `save_workbook` (`recalc_after_save=True`):**
  - Adds optional `recalc_after_save`, `keep_open`, `check_ranges`, and `assert_checks` parameters to `save_workbook` so file-level edits, live Excel recalculation, formula cache persistence, and verification finish in one call (preserving AFK `awaiting_user_action` guards on timeout or focus collision).
- **Declarative Tie-Out Assertions (`assert_checks` in `excel_assertions.py`):**
  - Supports range/cell scalar assertions (`{"range": "Cashflow!L57:AY57", "equals": 0, "tolerance": 0.01}`, `gt`, `gte`, `lt`, `lte`, `not_equals`) and safe cross-sheet arithmetic expressions (`{"lhs": "Capital Structure!B8+B9", "rhs": "B11+B12"}`) on `excel_live_recalc_and_save`, `save_workbook(recalc_after_save=True)`, and `excel_live_test_scenarios`, returning a compact `PASS`/`FAIL` ledger with max deviation instead of dumping wide cell rows.

### Improved & Hardened
- **Compact Default `excel_frontier_audit` (`register.py`, `analyzer.py`):**
  - Defaults to returning `summary`, `error_cells`, `broken_sheet_refs`, `self_circular_refs`, `external_links`, and `uncached_by_sheet` only; gates `r1c1_inconsistencies` and `suspicious_literals` behind `include_heuristics=True` and accepts `sheets=[...]` as an alias for `sheet_names=[...]`.
- **Explicit `batch_format_workbook` Sub-Schema & Shorthand Normalization (`m365_mac_mcp_server.py`, `formatter.py`, `comments_ooxml.py`):**
  - Publishes explicit Gemini-compliant JSON sub-schema properties on `operations.items` and normalizes top-level `fonts`, `fills`, `borders`, `alignment`/`alignments`, nested `cell_is`/`formula`/`contains_text`/`color_scale`/`data_bar` conditional formatting specs, and `"action": "add"|"update"|"reply"|"resolve"|"delete"` in `comments`.
- **Fail-Fast `read_range` Parameter Validation (`m365_mac_mcp_server.py`):**
  - Rejects unrecognized kwargs (such as `start_cell`/`end_cell`) via `ValueError` listing accepted range keys (`cell_range`, `range_ref`, `range`) instead of silently falling back to the full used range.
- **Smart Live Dirty-Flag Verification (`excel_core.py`, `io_lifecycle.py`):**
  - Compares live worksheet names and cell formulas/inputs against disk in `open_workbook(auto_close_live=True)`, `save_workbook`, and `excel_live_recalc_and_save` when Excel reports `saved=false`, allowing harmless recalc-on-open dirty flags to proceed cleanly while preserving the hard stop whenever any actual cell value, formula, or sheet differs (and failing closed on errors).
- **Unified `v3.5.0` Release & Automated Coverage:**
  - Synced all code, plugin manifests, Settings Apps (`TOOL_COUNT_MAP`), `init_workspace.py`, System Prompt headers, and documentation to `v3.5.0`, expanding automated coverage to **129 passing tests** with `0` MCP static audit P0/P1 findings.

---

## [v3.4.3] - 2026-12-22

### Fixed & Hardened
- **Lossless Excel Scenario Manager OOXML Preservation & `numFmtId` Integrity (`scenarios_ooxml.py`, `io_lifecycle.py`):**
  - Preserves worksheet `<scenarios>` XML losslessly across `open_workbook`, `create_workbook(template_path=...)`, `rename_worksheet`, `delete_worksheet`, tab reordering, and `save_workbook`, remapping each `<inputCells numFmtId="...">` by exact `formatCode` against the saved `xl/styles.xml` (appending missing custom `<numFmt>` entries when needed) so `openpyxl` style renumbering never drifts integer-unit scenarios into currency formats.
  - Prevents `openpyxl` `TypeError` load crashes on workbooks containing blank Scenario Manager `<inputCells r="..."/>` elements (missing `val` attribute) in both `open_workbook` and `inspect_workbook(file_path=...)`.
  - Splices `<scenarios>` in exact ECMA-376 `CT_Worksheet` XSD element order without re-serializing unrelated worksheet XML.
- **Zero-New-Tool Scenario Manager Discovery, Read, CRUD, Restore & Native Apply (`formatter.py`, `reader.py`, `snapshot_cache.py`, `analyzer.py`, `register.py`, `m365_mac_mcp_server.py`):**
  - Surfaces `scenario_count` on every sheet with `> 0` scenarios in `inspect_workbook` and `excel_frontier_map`, and returns clean typed scenario definitions via `inspect_workbook(sections=["scenarios"])`, `inspect_workbook(include_scenarios=True)`, and `excel_frontier_read_sheets(include_scenarios=True)`.
  - Adds `scenarios` (create/update/delete), `copy_scenarios_from` (cross-file backup restore with `formatCode` preservation), and `apply_scenario` (native Excel `Show` semantics: writes changing-cell values, syncs cell number format, and updates `current`/`show` indices) inside `batch_format_workbook` with `0` new MCP tools (`26` standard / `33` frontier in `EXCEL,COMPACT` preserved).
- **Unified `v3.4.3` Release & Automated Coverage:**
  - Synced all code, plugin manifests, Settings Apps, `init_workspace.py`, System Prompt headers, and documentation to `v3.4.3`, expanding automated coverage to **115 passing tests** across all 5 suites with `0` MCP static audit P0/P1 findings.

---

## [v3.4.2] - 2026-12-22

### Fixed & Hardened
- **Save Path, Export, Write-Fence & Cloud URL Hardening (`io_lifecycle.py`, `word_controller.py`, `powerpoint_controller.py`, `base.py`, `excel_core.py`, `word_bridge.py`):**
  - Auto-derives sibling target extensions when `file_path` is omitted on non-native exports (`Memo.docx` -> `Memo.pdf`, `Model.xlsx` -> `Model.csv` or `Model.pdf`) so source files are never overwritten, validates export formats and VBA support before creating directories, and re-runs `assert_safe_write_path` after any suffix append.
  - Added shared `_verify_live_inplace_write_path()` for OneDrive and SharePoint `https://...` files (allowed normally; blocked with `PermissionError` when `M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR=true`).
  - Re-verifies active workbook/document/presentation handles inside per-handle locks and rejects non-`.pptx` extensions in `save_presentation`.
- **Excel Controllers, OOXML Comments & Layout Hardening (`comments_ooxml.py`, `io_lifecycle.py`, `reader.py`, `writer.py`, `formatter.py`, `charts_tables.py`, `sheet_layout.py`):**
  - Added thread-safe `_ET_NS_LOCK` around XML default-namespace serialization in `comments_ooxml.py` to prevent concurrent `<ns0:` corruption during parallel saves.
  - Fixed false `#CIRCULAR!` warnings on cross-sheet ranges, `$A$0` crashes, dense evaluated-value OOM in `audit_workbook_formulas`, and ghost-cell mutation in `sheet_layout.py` (`_sparse_val()`).
  - Enforced a `100,000`-cell cap on explicit formatting/clear ranges, deferred `sheet_order` until all ops validate, offloaded `batch_format_workbook` to `asyncio.to_thread`, fixed 8-char ARGB matching in `replace_colors`, and preserved comments on empty cells inside `read_range(include_comments=True)`.
  - Tightened missing-`=` formula repair against prose strings, sanitized quotes before formula translation in `fill_formula`, and fixed word-boundary matching in `resolve_workbook_magnitude` plus 2-column blank-label unit sub-header detection.
- **Frontier Mode Security, Wide-Sheet Chunking & Event-Loop Offloading (`config.py`, `snapshot_cache.py`, `dependency_graph.py`, `analyzer.py`):**
  - Extended `assert_safe_zip_size` zip-bomb checks to `.xlsb` workbooks, replaced the ReDoS regex check with a linear-time parenthesis-depth validator, and enabled case-insensitive formula reference parsing in `dependency_graph.py`.
  - Auto-chunked wide `>3,000`-cell sheets into `<=3,000`-cell row bands inside `excel_frontier_read_sheets(..., live_fallback=True)` and surfaced `awaiting_user_action: true` + `HARD STOP` on `FocusCollisionError` and `PermissionError`.
  - Offloaded `map_workbook` graph builds and `trace_dependencies` to `asyncio.to_thread`, rejected missing/typoed `sheet_names` in `diff_workbooks`, and mapped diff timeouts cleanly to `ValueError`.
- **AppleScript Bridge Reliability & Deduplication (`base.py`, `excel_core.py`, `excel_io.py`, `word_bridge.py`):**
  - Fixed 1x1 live Excel error cells (`#DIV/0!`, `#REF!`) returning empty grids in `read_live_excel_range` and `batch_read_live_excel_ranges`, sanitized single-sheet live formula quotes unconditionally, normalized reversed range bounds and `cell_range` aliases in `batch_write_live_excel_cells`, and routed live save/close/circle-invalid/custom-view/table-style mutations through `_execute_live_excel_write`.
  - Re-raised `TimeoutError`/`PermissionError` in `open_excel_file`, isolated uninstalled apps in `get_office_version_info()`, guarded `read_live_word_document` and `write_live_word_text(mode="insert_at_selection")` against background-document active-selection mismatches, and deduplicated shared AppleScript calculation snippets and A1 range helpers.
- **Word, PowerPoint & Antigravity Plugin Suite Hardening (`word_controller.py`, `powerpoint_controller.py`, `antigravity/install.py`, `init_workspace.py`, `antigravity/plugins/*/app/`):**
  - Fixed mixed single-run + cross-run `replace_text` and Row 0 `column_alignments` in `WordController`; fixed `add_slide(position=...)` index syncing, atomic `batch_add_slides` validation, and `asyncio.to_thread` offloading in `PowerPointController`.
  - Hardened both Antigravity Settings MCP Apps (`_validate_bool_str`, strict `_validate_int_range`, symlink refusal on `read_settings`/`save_settings`/backups, `is_error=True` structured error handling on corrupt JSON) with an automated cross-plugin parity lock test, plus symlink/non-directory guards in `install.py` and `init_workspace.py`.
- **Unified `v3.4.2` Release & Regression Coverage:**
  - Synced all code, plugin manifests, Settings Apps, `init_workspace.py`, System Prompt headers, and documentation to `v3.4.2`, expanding automated coverage to **113 passing tests** across all 5 suites with `0` MCP static audit P0/P1 findings.

---

## [v3.4.1] - 2026-12-22

### Fixed & Hardened
- **Live Office Focus-Collision Guard & Window Isolation (`base.py`, `excel_core.py`, `word_bridge.py`, `io_lifecycle.py`, `m365_mac_mcp_server.py`):**
  - Added `FocusCollisionError` with `awaiting_user_action: true` and `HARD STOP` guidance in `_error_response()` when `M365_MCP_BACKGROUND_MODE=no_focus|strict` detects Microsoft Excel or Microsoft Word is currently frontmost on a different document (`open_excel_file`, `create_excel_workbook`, `open_word_file`, `create_word_document`).
  - Reordered `open_excel_file` (LaunchServices and AppleScript paths) to hide/collapse the newly opened window and restore `prevFront` before running `calculate`, tightened initial LaunchServices polling to `0.02s`, and preserved `saved = true` across read-only `calculate` calls on clean workbooks containing volatile formulas.
  - Preserved `prevFrontWb` isolation and window restoration in `add_live_excel_worksheet`, `activate_live_excel_worksheet`, `reorder_live_excel_worksheets`, and `restore_excel_workbook_view_state`.
  - Degraded `save_workbook` auto-reopen gracefully on `FocusCollisionError` so completed disk saves succeed with a clear `live_sync_warning`.
- **Lossless Excel 365 Threaded Comments & Notes Preservation + Zero-New-Tool CRUD (`comments_ooxml.py`, `io_lifecycle.py`, `formatter.py`, `reader.py`, `snapshot_cache.py`, `analyzer.py`, `register.py`):**
  - Preserves `xl/persons/person.xml`, per-sheet `xl/threadedComments/threadedComment*.xml`, sheet/workbook relationships, default-namespace `[Content_Types].xml`, paired `tc={GUID}` fallback comments, and normalized `v:/o:/x:` VML drawings across tab additions, renames, deletions, reorders, and saves, while unconditionally scrubbing orphaned `tc={GUID}` pointers.
  - Added `"comments"` / `"notes"` CRUD inside `batch_format_workbook` (add, update, reply, resolve, delete; defaulting new annotations to classic Excel Notes with optional `type="threaded"`), plus clean comment discovery and reading via `comment_count` (`inspect_workbook`, `excel_frontier_map`), `inspect_workbook(sections=["comments"])`, `read_range(include_comments=True)`, and `excel_frontier_read_sheets(include_comments=True)` with `0` new MCP tools (`26` standard / `33` frontier preserved).
- **Native 2D Live Excel Range Writes, Auto-Chunking & Timeout UI Recovery (`excel_io.py`, `base.py`, `m365_mac_mcp_server.py`):**
  - Upgraded `excel_live_batch_write_cells` and `excel_live_write_range` to native 2D AppleScript range matrix writes with worksheet-reference caching, automatic high-IPC batch chunking with atomic Formula Guard pre-checks, non-black-screen live updates (`screen updating` self-heal), and automatic post-timeout/cancel UI and calculation state recovery.
- **Formatting Ergonomics (`formatter.py`):**
  - Extended `copy_style_from` with `target_range` multi-row/column tiling, same-sheet defaults, and self-copy/unknown-key warnings; hardened `row_heights` and `column_widths` against quoted string keys.
- **Unified `v3.4.1` Release & Expanded Automated Tests:**
  - Synced `src/__init__.py`, Antigravity plugins and Settings Apps, `init_workspace.py`, System Prompt headers, `README.md`, `skills/README.md`, `antigravity/README.md`, and `docs/*.md` to `v3.4.1`, and expanded test coverage to **109 passing tests** across all 5 suites with `0` MCP static audit findings.

---

## [v3.4.0] - 2026-12-21

### Added
- **Multi-Range Rules & Slice Syntax (`batch_format_workbook`, `src/controllers/excel/formatter.py`):**
  - Supports `"ranges": ["E12:E22", "P12:P22", ...]` alongside `"range"` in `styles` rules and flat range operations, reducing repeated formatting payloads by ~70% on multi-column summary schedules.
  - Pairs cleanly with slice keys in `column_widths` (`{"L:AY": 17}`), `row_heights` (`{"12:19": 19}`), and list `clone_images_from`.
- **Non-Overlapping Single-Column `<col>` Groups, Idempotent Resets & Palette Swap (`formatter.py`):**
  - Splits multi-column `ColumnDimension` entries into sorted, non-overlapping single-column `<col min=idx max=idx>` OOXML elements so Microsoft Excel preserves exact widths and `outlineLevel` collapse buttons on save.
  - Adds `replace_groups`, `replace_row_groups`, `replace_column_groups` (clearing stale `outlineLevel` automatically without touching standalone hidden rows/columns) and workbook- or sheet-level `replace_colors` (one-call fill, font, border, and conditional-formatting hex re-theming without tinting unstyled cells).
- **Selective `inspect_workbook(sections=...)` (`src/controllers/excel/reader.py`):**
  - Accepts `sections` (any subset of `["sheet_meta", "styles", "images", "merges", "tables", "values", "formulas"]`), skipping `data_only=True` disk reloads, layout scans, and 2D value grids when omitted (-72.8% response size on real 30-tab style audits).
- **Combined Save, Close & Live Recalc Round-Trips (`io_lifecycle.py`, `excel_core.py`, `m365_mac_mcp_server.py`):**
  - Adds `auto_close_live: bool = False` on `open_workbook` (closes a clean live Excel window for the same file before opening; refuses with `awaiting_user_action: true` if unsaved manual edits exist).
  - Adds `close_after_save: bool = False` on `save_workbook` (across `.xlsx`/`.xlsm`, `.csv`, and `.pdf` saves).
  - Adds `excel_live_recalc_and_save(file_path, workbook_name, check_ranges, close_after)` (registered in Frontier mode and non-compact `EXCEL`/`FULL` profiles while keeping `standard + EXCEL,COMPACT` locked at `26` tools with `0` `$defs`/`anyOf`), combining open-if-needed, single-script `calculate` + save, error/`"###"` range verification, and optional close in one call with write-fence and dirty-edit guards.
- **Quiet / Delta Responses & Clean Accounting `display_values` (`excel_controller.py`, `io_lifecycle.py`, `writer.py`, `formatter.py`, `charts_tables.py`, `excel_io.py`):**
  - Tracks session `modified_sheets` across all Excel write/format/sheet-CRUD paths and defaults `save_workbook` to `warnings_scope="modified"` (silencing untouched legacy tab warnings on opened existing models while keeping full cross-sheet checks on newly created models and flagging downstream sheets on `rename_worksheet`/`delete_worksheet`).
  - Adds opt-in `verbose: bool = True` on `batch_write_ranges` (preserving `cell_map` and `workbook_progress` by default for local models) and `verbose: Optional[bool] = None` on `batch_format_workbook` (auto-compacting `>10`-sheet runs unless `verbose=True`).
  - Collapses repeated interior accounting whitespace in live `display_values` (`" $            (1,095,664) "` -> `"$ (1,095,664)"`) after `"###"` clipping detection and error backfilling.

### Fixed & Hardened
- **Idempotent Multi-Save Image `BytesIO` Re-Hydration (`io_lifecycle.py`):** Consolidated `_save_workbook_ooxml` with cached-byte `BytesIO` stream re-hydration for `ws._images` across both `save_workbook` and PDF staging, preventing `openpyxl`'s `ValueError: I/O operation on closed file` on repeated saves of workbooks containing logos.
- **Per-Workbook Concurrency Locking (`formatter.py`, `charts_tables.py`):** Wrapped all 8 remaining single-sheet Excel mutators (`set_column_widths`, `format_range`, `format_worksheet`, `apply_cell_style`, `update_table_style`, `create_chart`, `add_data_validation`, `clear_data_validations`) in `_get_wb_lock` (`0` unlocked mutators across `src/controllers/excel/`).
- **Unified `v3.4.0` Versioning Across Server, Plugins, Docs & System Prompts:** Aligned `SYSTEM_PROMPT.md`, `SYSTEM_PROMPT_FRONTIER.md`, `SYSTEM_PROMPT_GEMMA4_31B.md`, `init_workspace.py`, Antigravity plugins/Settings Apps (with updated `TOOL_COUNT_MAP` for `33` Frontier+Compact / `52` EXCEL / `85` FULL / `91` Frontier+FULL), `README.md`, `skills/README.md`, `antigravity/README.md`, and `docs/HARDWARE_AND_PROFILE_GUIDE.md` to `v3.4.0`.
- **Expanded Automated Test Suite:** Grew coverage to **103 passing tests** across all 5 suites with `0` MCP static audit findings.

---

## [v3.3.0] - 2026-12-21

### Added
- **Lossless File-Level Worksheet Reordering (`batch_format_workbook`, `src/controllers/excel/formatter.py`):**
  - Accepts workbook-level `{"sheet_order": [...], "active_sheet": "..."}` operations (no `sheet_name` required), runnable standalone or combined atomically with `tab_color` and other per-sheet formatting in a single call.
  - Supports partial lists (places listed tabs first in exact sequence and appends unlisted tabs in original relative order), automatic deduplication, and exact-first -> `.strip()` -> `.strip().lower()` matching for trailing-space tab names.
  - Syncs `wb.active` and `wb.views[0].activeTab` (defaulting to index `0` when `active_sheet` is omitted), resets `ws.views.sheetView[0].tabSelected = (idx == target_idx)` on every worksheet to prevent Excel multi-tab grouping, and immediately syncs cached workbook handle metadata.
- **Live Open-Workbook Tab Reordering (`excel_live_reorder_sheets`, `src/integrations/applescript/excel_core.py`, `src/m365_mac_mcp_server.py`):**
  - Registered `@_tool(app="excel")` `excel_live_reorder_sheets(sheet_order, active_sheet=None, workbook_name=None)` (active on `EXCEL,COMPACT`, `EXCEL`, and `FULL`).
  - Resolves live tab names exact-first -> `.strip()` -> `.strip().lower()`, validates missing tabs before invoking `osascript`, and reorders tabs in one batched AppleScript call (`move worksheet ... to before worksheet 1` / `to after worksheet ...`, skipping already-positioned tabs, optional `activate object worksheet ...`, and restoring `screen updating` / `display alerts` on error).

### Fixed & Hardened
- **Aspect-Ratio-Safe Floating Image Cloning & Idempotency (`clone_images_from`, `formatter.py`):**
  - Defaults to `AbsoluteAnchor` (`anchor_mode="absolute"`), computing exact rendered `(x, y)` and `(cx, cy)` EMU geometry from source column widths and row heights so destination column widths never stretch or compress cloned logos.
  - Adds SHA-256 deduplication (`deduplicate=True` default, reporting `images_skipped_duplicates`), `replace_images: true`, optional `anchor_mode="one_cell"`/`"two_cell"`, optional `anchor="B1"` placement, and aspect-preserving `width_px` / `height_px` overrides.
- **Exact-First Whitespace Tab Resolution (`validators.py`, `excel_controller.py`, `formatter.py`, `io_lifecycle.py`, `excel_core.py`, `reader.py`, `analyzer.py`):** Consolidated exact-first -> `.strip()` -> `.strip().lower()` sheet matching into shared `match_sheet_name` / `resolve_sheet_name` helpers across direct lookups, worksheet CRUD (`rename_worksheet`, `delete_worksheet`, `set_active_worksheet`), embedded `'Sheet!A1:B2'` prefixes, workbook-wide operations, Frontier reads/audits, and live reordering.
- **Worksheet Locking, `activeTab`/`tabSelected` Sync & Frontier Concurrency (`io_lifecycle.py`, `snapshot_cache.py`):** Added `_get_wb_lock` + `wb.views[0].activeTab` / `tabSelected` sync to `set_active_worksheet`, and serialized in-memory Frontier snapshots with `_get_wb_lock` so parallel Frontier reads never race with workbook mutations.
- **Universal Local-LLM & Multi-Harness Parity (`m365_mac_mcp_server.py`, `excel_io.py`, `skills/`, `Sample Model Config/`):**
  - Added automatic schema-driven argument coercion in `_M365MCPServer.call_tool` (for Bionic, LM Studio, Qwen, Gemma, Claude Desktop, Cline, and CLI harnesses) handling JSON-encoded strings for arrays/objects, single-dict-to-list wrapping, single-string-to-list wrapping, and stringified booleans/integers; trimmed `batch_format_workbook` schema description for smaller local context windows (`~2,732` tokens in `EXCEL,COMPACT` with `0` `$defs`/`$ref`/`anyOf`/`oneOf`).
  - Upgraded the prompt suite to **`UNIVERSAL STERLING ENGINE V3.6`** across `Sample Model Config/SYSTEM_PROMPT.md`, `SYSTEM_PROMPT_GEMMA4_31B.md`, `SYSTEM_PROMPT_FRONTIER.md`, and `antigravity/skills/sjr-agwsofficeinit/scripts/init_workspace.py` (Smart Split native style discovery on existing models, Smart Hybrid Live-First editing with unsaved-edits guard, `excel_live_reorder_sheets`, atomic `sheet_order`/`active_sheet`, and `excel_frontier_diff`), plus updated `wall-street-formatter`, `model-auditor`, and all hardware/profile docs.
- **Settings MCP Apps Hardening (`antigravity/plugins/*/app/`):** Added explicit `ToolAnnotations` to `get_*_mcp_settings` and `save_*_mcp_settings`, fixed symlink leaf dereferencing in `_resolve_roots` so `save_settings` reliably rejects symlinked `mcp_config.json` files, updated the Excel fallback tool count to `32`, and wired `check_office_status` `server_version` directly to `src/__init__.py`.
- **Alignment Shorthand & Unrecognized-Key Warnings (`formatter.py`, `excel_io.py`):** Accepts `"alignment": "center"` string shorthand plus `"horizontal_alignment"` / `"h_align"` and `"vertical_alignment"` / `"v_align"` aliases across both file-level and live batch writes, and emits deduplicated warnings for unrecognized cell-formatting keys instead of ignoring them silently.
- **Expanded Automated Test Suite:** Grew test coverage to **99 passing tests** across all 5 suites (`test_basic.py`, `test_excel.py`, `test_frontier_mode.py`, `test_antigravity_suite.py`, `test_word_excel_rw.py`) and synced Antigravity plugins and Settings Apps to `v3.3.0`.

---

## [v3.2.0] - 2026-12-21

### Added
- **Complete Excel Formatting & Worksheet Layout Suite (`batch_format_workbook`, `src/controllers/excel/formatter.py`):** Expands file-level formatting with zero extra MCP tool-count bloat (`31` tools on `EXCEL,COMPACT` + Frontier):
  - **Cell Polish:** `shrink_to_fit`, outer-perimeter `box_border`/`outer_border`, `clear_formatting`, and safe alignment/wrap aliases (`align`, `valign`, `middle` -> `center`, `wrap`, `text_wrap`).
  - **Sheet Polish:** `tab_color`, `auto_filter`, `zoom`/`zoom_scale`, and `page_setup` (`orientation`, `fit_to_width`, `fit_to_height`, `print_area`, `print_title_rows`, `print_title_cols`, `center_horizontally`).
  - **Worksheet Layout Controls:** Overlap-safe `merge_cells`/`unmerge_cells`, `hidden_rows`/`unhide_rows`, `hidden_columns`/`unhide_columns`, and `row_groups`/`column_groups` (native Excel `1 2 3` outline collapse buttons with `outline_summary_below`/`outline_summary_right` while preserving per-column widths).
  - **Conditional Formatting (`conditional_formatting`):** Supports `cell_is`, `contains_text`/`text`, `formula`, 2/3-color `color_scale`, and `data_bar` rules.
  - **Native Style & Image Cloning:** `copy_style_from` (clones exact fonts, theme/hex fills, borders, alignments, number formats, and optional column widths/row heights across tabs) and `clone_images_from` (clones floating logos/PNGs across tabs with `BytesIO` re-hydration so source and target tabs all serialize cleanly).
- **Native Style Discovery (`inspect_workbook(include_styles=True)`, `src/controllers/excel/reader.py`):** Extracts compact native style profiles per sheet (fonts, hex/theme fill colors, borders, alignments, number formats, explicit column widths, row heights, tab color, zoom, gridlines, outline properties, floating image metadata, and merged range counts) without requiring screenshots.
- **Basic Live AppleScript Styling (`excel_live_batch_write_cells`, `src/integrations/applescript/excel_io.py`):** Supports optional `bold`, `italic`, `font_size`, `font_name`, `font_color`, `bg_color` (including `"none"`), `horizontal`, and `wrap_text` inside the same 1-call live AppleScript batch without closing an open workbook.

### Fixed & Hardened
- **Trailing-Space Worksheet Name Support (`writer.py`, `excel_controller.py`):** Preserves exact leading/trailing spaces on native worksheet names in batch operations and adds trimmed lookup fallback in `_get_sheet`.
- **Expanded Automated Test Suite:** Grew test coverage to **92 passing tests** across all 5 suites (`test_basic.py`, `test_excel.py`, `test_frontier_mode.py`, `test_antigravity_suite.py`, `test_word_excel_rw.py`) and synced Antigravity plugins and Settings Apps to `v3.2.0`.

---

## [v3.1.1] - 2026-12-21

### Enhanced
- **Live Range Formula Auto-Fill in `excel_live_batch_write_cells` (`src/integrations/applescript/excel_io.py`):** Enables surgical live edits across multi-column rows or rectangular ranges (for example, `{"range": "E42:AN42", "value": "=E40+E29"}`, capped at `500` cells per live range) inside an already-open Excel workbook without closing or reopening Excel:
  - Translates relative formula references deterministically in Python via `openpyxl.formula.translate.Translator` (preserving `$` anchors and auto-quoted cross-sheet sheet names) before dispatching one batched AppleScript call.
  - Enforces exact cell-by-cell `M365_MCP_FORMULA_GUARD` (`literals_only` / `strict` / `off`) checks across every cell in the range and preserves native Excel borders, fills, and formatting.
  - Collapses range readback into compact entries (`{sheet_name, range, cells_updated, first_cell_value, last_cell_value}`) while maintaining 100% backward compatibility for single-cell updates.
- **Expanded Automated Test Coverage:** Added `test_excel_live_batch_write_cells_range_formula_translation_and_bounds` (**89 passing tests** across all 5 test suites) and synced Antigravity plugins and Settings Apps to `v3.1.1`.

---

## [v3.1.0] - 2026-12-21

### Added
- **Incremental Change Detection in Frontier Mode (`excel_frontier_diff` & Per-Sheet Hashes, `src/frontier/`):** Eliminates redundant full-workbook re-audits across multi-session workflows (`31` tools on `excel,compact`, `56` on `excel`, `89` on `full`):
  - **`excel_frontier_map` Fingerprints:** Emits deterministic 12-character SHA-256 `workbook_structure_hash` / `workbook_value_hash` and per-sheet `structure_hash` / `value_hash` values so downstream recalculated tabs keep an identical `structure_hash` while directly edited tabs change immediately.
  - **New Read-Only Tool `excel_frontier_diff`:** Compares a baseline workbook (such as a verified checkpoint) against the current workbook in 1 fast call, separating direct user input/formula edits from cascading recalculation counts, flagging any new downstream Excel error cells (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`), skipping untouched sheets, and returning `recommended_sheets_to_audit` and `downstream_impacted_sheets`.

### Fixed & Hardened
- **OOXML Workbook-Save Corruption Guards (`io_lifecycle.py`, `reader.py`):** Fixed three Excel repair-triggering OOXML serialization bugs when round-tripping complex workbooks via `openpyxl`:
  1. **Excel Table Header / `tableColumns` Sync:** Guarantees every Excel Table header cell is non-empty, non-formula, unique, and aligned with XML `tableColumns` definitions before saving (preventing trailing-space and column-name desync repairs).
  2. **`externalLink` Relationship ID (`rId`) Alignment:** Aligns `openpyxl` `ExternalLink.file_link` relationship IDs with `externalBook.id` during workbook serialization.
  3. **VML Comment Namespace Normalization:** Normalizes auto-generated `ns0`/`ns1`/`ns2` prefixes inside `xl/drawings/*.vml` back to standard Excel `v`/`o`/`x` prefixes so workbooks with legacy notes/comments reopen in Excel with zero repair prompts.
- **Frontier `ArrayFormula` & Empty-String Normalization (`snapshot_cache.py`):** Properly unwraps `openpyxl` `ArrayFormula` objects into canonical formula strings (`=`) and treats empty strings (`""`) equivalently to blank cells (`None`), eliminating false-positive hash churn and diffs on dynamic-array workbooks.
- **Parenthetical Percentage Format & Shift-Safe Period Formula Linter (`test_excel.py`):** Preserves parenthetical percentage labels and guards against fragile column-shifted period formulas (included from commit `411d89e`).
- **Antigravity Plugins & Settings Apps Synced to `v3.1.0`:** Updated `excel-365-mac-mcp-sjr` and `word-ppt-365-mcp-sjr` manifests, Settings UI tool counts, and expanded Frontier + Excel test coverage.

---

## [v3.0.0] - 2026-12-07

### Added
- **Frontier Mode for Large Multi-Tab Financial Models (`M365_MCP_MODE=frontier`, `src/frontier/`):** Isolated high-throughput analysis engine for 15 to 25 worksheet workbooks (up to 150 rows x 55 columns per sheet) on cloud and Frontier agents (`Google Antigravity`, `Gemini`, `Claude`, `GPT`). Remains completely dormant (`src/frontier/` never imported) in default `standard` mode so local LLM / Bionic schemas stay untouched. Adds 5 read-only tools when Excel is active in `M365_MCP_PROFILE` (`30` tools on `excel,compact`, `55` on `excel`, `88` on `full`):
  - `excel_frontier_map`: Single-call workbook table of contents (sheet dimensions, hidden status, formula/uncached counts, header previews, and cross-sheet `sheet_dependency_graph`).
  - `excel_frontier_read_sheets`: Coordinate-keyed sparse row and formula reader across 1 to 5 wide sheets (`max_rows=160, max_cols=60`, `row_range`/`col_range` slicing, optional `python-calamine` fast path via `requirements-frontier.txt`, and opt-in read-only `live_fallback=True` for uncached formulas).
  - `excel_frontier_search`: Sub-50ms warm-cache value/formula/regex search across all tabs with row-label and column-header context (with ReDoS pattern/length guards).
  - `excel_frontier_trace`: Multi-hop cross-sheet precedent and dependent dependency graph tracer (`direction="both"`, range summarization).
  - `excel_frontier_audit`: Full 25-tab structural and SOX formula audit (Excel error tokens, broken cross-sheet links, circular references, R1C1 row-formula breaks, hardcoded literals inside formula rows, external links, and uncached formulas).
  - Companion prompt added at `Sample Model Config/SYSTEM_PROMPT_FRONTIER.md`.
- **Turnkey Google Antigravity Integration Suite (`antigravity/`):**
  - **1-Command Zero-Dependency Installer (`antigravity/install.py`):** Auto-detects the virtual environment and repository root, renders mode-`0600` `mcp_config.json` files while preserving local user `env` overrides (`--check`, `--dry-run`, `--venv`, `--reset-config`, `--uninstall`), and installs plugins, Settings Apps, and `/sjr-agwsofficeinit`.
  - **Versioned Plugins & Left-Panel Settings MCP Apps:** Packages `Sjr Excel 365 Mac MCP (v3.0.0)` (`excel-365-mac-mcp-sjr`) and `Sjr Word and PPT 365 MCP (v3.0.0)` (`word-ppt-365-mcp-sjr`), each bundled with an interactive Antigravity left-sidebar / side-pane Settings UI (`Excel MCP Settings` and `Word and PPT MCP Settings`) for configuring `M365_MCP_MODE`, `M365_MCP_PROFILE`, `M365_MCP_BACKGROUND_MODE`, `M365_MCP_LIVE_SYNC`, `M365_MCP_FORMULA_GUARD`, templates, write fences, timeouts, and debug logging.
  - **Global Work Agent Workspace Initializer Skill (`/sjr-agwsofficeinit`):** Multilingual (`EN / FR / ES`) workspace setup wizard (`SKILL.md` + `scripts/init_workspace.py`) that scaffolds hidden `<WORKSPACE>/.agents/rules/work-agent.md` rules (invisible in Finder, auto-discovered by Antigravity) across 3 personas (**Institutional Finance V3.5 + Frontier**, **Executive M365 Office & Operations**, **Custom Domain**), offers optional 9 Finance Playbooks routing via `check_office_status(skill_name=...)`, optional structured folders (`inputs/`, `deliverables/`, `templates/` + `~$*` `.gitignore`), hard-stops if run inside the MCP server repo or OS roots, and runs live `check_office_status(working_dir=...)` verification.
  - **Workspace-Scoped Antigravity Stress-Test Suite (`antigravity/ANTIGRAVITY_STRESS_TEST_SUITE.md`):** 9-Phase / 13-Chat validation suite covering all 91 endpoints strictly inside `<WORKSPACE>/`.
- **Opt-In Streamable HTTP & SSE Transports with Bearer Auth & DNS-Rebinding Guards:** Configurable via `M365_MCP_TRANSPORT` (`stdio`, `streamable-http`, `sse`), `--host`, `--port`, `--path`, `M365_MCP_AUTH_TOKEN` (constant-time `hmac.compare_digest` Bearer middleware, mandatory on non-loopback interfaces), and `M365_MCP_ALLOWED_HOSTS` / `M365_MCP_ALLOWED_ORIGINS`.

### Fixed & Hardened
- **MCP SDK v2 Modern `2026-07-28` Per-Connection Session Persistence (`_extract_session_key`):** Fixed per-request `Connection.from_envelope` handle and `working_dir` amnesia on modern MCP `2026-07-28` duplex clients (including Google Antigravity) by keying session isolation on explicit transport `session_id` or the persistent unwrapped `NotifyOnlyOutbound` `JSONRPCDispatcher`, while keeping concurrent client pipes isolated.
- **Session-Isolated Handle Store & Subprocess Reaper (`src/utils/handle_store.py`, `src/integrations/applescript/base.py`):** Isolated active Excel, Word, and PowerPoint in-memory handles per MCP session (`HandleLockMixin._visible_entries`), bound per-handle `asyncio.Lock` instances weakly per event loop, enforced `process.kill(); await process.wait()` child reaping + `CancelledError` propagation across AppleScript and LaunchServices subprocess calls, and raised the default ZIP uncompressed XML ceiling to `500 MB` (`100 MB` on `.dotx`/`.potx` templates) for 25-tab workbooks.
- **Key-Value & Data Validation Dropdown Header Guard (`sheet_layout.py`, `formatter.py`):** Prevented 2-to-4-column `Summary` and `Assumptions` body rows containing Excel Data Validation dropdowns or string inputs (such as `Active Scenario | Base` or `Accounting Basis | US GAAP`) from being misclassified as a second stacked dark-navy header row (`#1F4E79`), keeping `freeze_panes` at `B2` and styling interactive dropdown selectors and string assumption inputs in Wall Street Input Blue (`#0000FF`).
- **Expanded Automated Test Suite:** Grew test coverage to **81 passing tests** across `test_basic.py`, `test_excel.py`, `test_frontier_mode.py`, `test_antigravity_suite.py`, and `test_word_excel_rw.py` (including automated anonymization, writing-style, and plugin-version drift locks).

---

## [v2.4.0] - 2026-11-25

### Added
- **MoE Playbook Salience (`<mandatory_playbook>`):** `check_office_status(skill_name=...)` now wraps the loaded skill in a `<mandatory_playbook name=... version=...>` block plus a `precedence_rule`, and `Sample Model Config/SYSTEM_PROMPT.md` adds a 1-line rule that the playbook's tab names, row coordinates, formulas, and step order override generic modeling priors.
- **Cross-Turn State Anchor (`workbook_progress`):** `batch_write_ranges` responses include a compact per-sheet progress map (e.g. `{"Assumptions": "26 cells", "Project Cash Flows": "136 cells (105 fml)", "Sensitivity & Charts": "empty"}`) so models running with thinking stripped between turns can see what is already built.
- **Layout-Agnostic Semantic Multi-Table Analyzer (`src/utils/sheet_layout.py`):** 2D connected-component worksheet analyzer that detects multiple independent tables (`TITLE_BLOCK`, `SECTION_BANNER`, `DATA_TABLE`, `MATRIX_TABLE`), ERP account-code + label columns, subheaders, and 2-tier subtotals/totals anywhere on a sheet (never assuming Row 1 / Col A). Powers Wall Street auto-coloring, per-block R1C1 formula auditing, save linters, auto-fit column widths, `inspect_workbook` (`detected_tables`), and `freeze_panes="auto"`.
- **4-Line Institutional Headers & Smart Magnitude Scaling (`create_workbook(header_metadata=...)`):** Automatically writes clean 4-line institutional headers (Rows 1–4; `table_start_row=6`, `recommended_freeze_panes="B7"`) and applies whole-number Excel display scaling (`$#,##0,` for `$1,000's`, `$#,##0,,` for `$ Millions`) synced with Row 4 while keeping exact base currency on `Assumptions` and exact `$#,##0.00` on per-share/per-unit rows — plus a 1,000× magnitude-jump save linter.
- **Live Excel Formatted Display Readback (`display_values`) & `"###"` Detector:** `excel_live_read_range` and `excel_live_batch_read_ranges` automatically include Excel's formatted `display_values` on compact tables (`<= 50` cells) in the same AppleEvent and flag any `"###"` clipped cells.
- **Session-Scoped `working_dir` Isolation & Strict Write-Fence Controls (`validators.py`):** Async `ContextVar` session isolation prevents cross-chat `working_dir` leakage across concurrent sessions; adds `M365_MCP_BLOCKED_DIRS` and `M365_MCP_RESTRICT_WRITE_TO_PROJECT_DIR` enforced in `assert_safe_write_path()` and surfaced in `check_office_status`.
- **Word & PowerPoint Ergonomics Parity:** Optional `document_id` and `presentation_id`/`slide_id` auto-resolution across Word and PowerPoint tools, deferred working-copy saves with clean-first LRU eviction, `UnsavedInMemoryEditsError` dirty-edit guard on `word_live_save`, and 1-call **`batch_add_slides`** for multi-slide boardroom decks (cutting 6-slide builds from 26 to 3 MCP calls).
- **Modular Codebase Decomposition:** Refactored monolithic `excel_controller.py` (`4,358` → `155`-line facade) into `src/controllers/excel/` domain mixins and `applescript_bridge.py` (`3,369` → `45`-line facade) into `src/integrations/applescript/` domain mixins with 100% public API and monkeypatch parity.
- **Focus-Safe Background Multitasking (`M365_MCP_BACKGROUND_MODE`, default `no_focus`):** Prevents live Excel, Word, and PowerPoint automation from stealing OS focus or capturing stray user keystrokes while multitasking (including inside *another* open Excel workbook or Word document). Uses `open -g -j`, suppresses caller `activate=True` whenever mode != `off`, immediately minimizes newly opened MCP windows (`collapsed = true` in `no_focus`, `visible = false` in `strict`), restores the user's previously active workbook/document without bringing Office to the foreground, surfaces `background_mode` in `check_office_status`, and updates `live-what-if-runner` (`v2.3.1C`).
- **Expanded Regression Suite:** Grew automated test coverage to **60 passing tests** (`tests/test_basic.py` + `tests/test_word_excel_rw.py`).

### Fixed & Hardened
- **Anti-Shorthand Builder Skills (`capex-project-analyzer` `2.3.1J`, `dcf-investment-template-builder` `2.3.1F`):** Removed coordinate-colliding aliases (`A12`-style tokens, undefined `EndBV`, `<uRow>`/`<ebRow>`) in favor of explicit `Assumptions!$B$...` references and closed-form expressions (life-bounded depreciation, `MAX(0,CapEx-SUM(Depr))` salvage book value), while keeping `HARD STOP (ZERO TOOLS)` and `^(COLUMN()-2)` discounting.
- **MCP SDK v2 Session Keying:** `roots/list` now keys on the persistent connection instead of per-request `ServerSession` wrappers (1 `roots/list` per session instead of per call; `working_dir` persists across calls).
- **Formula Write Hardening (`batch_write_ranges` / `write_cell`):** Auto-repairs unambiguous formulas missing a leading `=` (including bare sheet links like `-Assumptions!$B$8`), atomically rejects bare ranges passed as `fill_formula` and combined `data` + `fill_formula` ops with a corrective 2-op snippet, reports `value_type: "formula"`, and expands `cell_map` to `<= 60` rows / `<= 8` columns with untruncated `"<Label>: <formula>"` entries.
- **Save-Time Model Linters:** `save_workbook` now warns on exponents referencing text year headers (`^C$6` → `#VALUE!`), blank `NPV()` rate cells, bare `$B$N` refs mixed with `Assumptions!`, missing Column-A labels on multi-row tables, `0`-formula calculation/sensitivity sheets, and exact share counts mixed with `$M` inputs.
- **Label-Aware Number Formats:** Word-bounded percent/multiple keyword matching with parenthetical stripping so `Enterprise Value (Gordon Growth)` and `Equity Value (Exit Multiple)` format as currency and `Share Price (...)` as `$#,##0.00`.
- **Audit False Positives:** `audit_workbook_formulas` no longer flags table header rows or Year-0 unity discount factors as suspicious literals.
- **Word `add_table`:** Infers `rows`/`columns` from `data` when omitted.
- **MCP SDK v2 Hook, Context-Window Payload Caps & Ghost-Row Hardening:** Subclassed `MCPServer` (`_M365MCPServer`) so `roots/list` + session `ContextVar` isolation bind before SDK v2 init; made `workbook_id` optional across all 14 remaining extended Excel tools (0 of 83 tools now require an ID param); converted `_compute_auto_fit_widths`, column-only `"B:F"` formatting bounds, and `audit_workbook_formulas` `wb_eval` reads to sparse populated bounds (eliminating 1,048,576-row ghost-sheet freezes); capped all unbounded read/audit payloads (`read_live_word_document` omits duplicate `"text"` by default + paginates, `read_document` & `read_tables` cap/paginate, `read_range` defaults to `150×30` with pagination hints, live Excel reads trim trailing empties & cap at 3,000 cells, `audit_workbook_formulas` caps `error_cells`/`sheet_ref_warnings` at 50, `inspect_workbook` auto-scales to 15 rows/sheet on `>6`-tab workbooks); merged LaunchServices pre-flight `osascript` spawns into 1 call with lightweight Word polling; and pruned 251 unused split imports.
- **Sparse `ws._cells` Iteration & Atomic `os.replace()` Saves:** Eliminated dense `1..ws.max_row` loops across layout analysis, formula auditing, and save linting (1,048,576-row ghost sheets now scan in milliseconds with <1 MB RAM); upgraded Excel, Word, and PowerPoint saves to crash-safe `os.replace()` atomic commits with per-workbook `asyncio.Lock` serialization.
- **Formula Quote Sanitizer, Chart Polish & Sign Linters:** Universal `sanitize_excel_formula_quotes()` fixes leaked `\"` and invalid single-quoted Excel string literals (`'Go'` → `"Go"`) while preserving `'Sheet Name'!`; upgraded `create_chart` for cross-sheet ranges, adjacent header/category detection, solid negative bars (`invertIfNegative=False`), bottom legends, and low X-axis labels; added cash-flow outflow sign linter.
- **AFK & Error-Handling Consistency:** Unified `awaiting_user_action: true` + `HARD STOP` on live Formula Guard responses; cleanly separated macOS Files & Folders `PermissionError` from AppleScript `-1743` Automation errors and write-fence errors; filtered tool recovery hints against `_REGISTERED_TOOL_NAMES` so compact profiles never suggest unregistered tools.
- **Finance Skills & System Prompt `V3.5` Sync:** Updated `Sample Model Config/SYSTEM_PROMPT.md` (`V3.5`) and all 9 Finance `SKILL.md` playbooks (`2.3.1B`–`2.3.1G`, including `boardroom-brief-generator` `2.3.1C` for `batch_add_slides`, all strictly `2–4 KB`).

---

## [v2.3.1] - 2026-11-23

### Fixed
- **OOXML Data Validation List Quoting (`add_data_validation`):** Automatically double-quotes literal comma-separated list strings (e.g., `"Base,Upside,Downside"` → `'"Base,Upside,Downside"'`) while preserving range references (`Sheet1!A1:A3`, `$A$1:$A$3`), fixing Microsoft Excel `Parameter error (-50)` / corrupt `.xlsx` open failures on string-passed dropdowns.
- **Excel Table Empty-Header Guard (`_ensure_valid_excel_table_headers`):** Validates and auto-repairs empty, formula, or duplicate OOXML Table header cells right before `wb.save()` so saved workbooks never trigger Excel `-50` file-open corruption.
- **`batch_format_workbook` `column_widths` List Fallback:** Accepts `column_widths` as either a dict (`{"A": 15, "B:F": 12}`) or a list (`[15, 10, ...]`, mapped sequentially from the op's range start column or `A`), eliminating raw `AttributeError` crashes and returning a clear `ValueError` hint on invalid types.
- **Anti-Loop Guards & Actionable Error Hints:**
  - `excel_live_*` timeouts now explicitly instruct stopping to let the user dismiss/approve any Excel modal or **Grant Access** dialog instead of suggesting file-level `read_range` fallback.
  - `read_range(evaluate_formulas=True)` now returns `uncached_formula_count` + an explicit anti-loop `warning` when formula cells are uncached (`null`).
  - `batch_write_ranges` redirects formatting-only ops (`number_format`, `styles`, `column_widths`, etc.) to `batch_format_workbook`, and auto-wraps scalar `"value"` / `"values"` / `"data"` entries as 1×1 `[[val]]`.
  - `batch_format_workbook` supports singular `column_width` + `range` (`"B:F"`, `"B1:F5"`) and skips empty no-op formatting rules.
  - `add_excel_table` accepts `range` as a fallback alias for `data_range`, defaults `table_name` to `"Table1"`, and names exact required parameters on empty-range errors.
  - `create_chart` accepts common chart-type aliases (`column`, `column_clustered`, `bar_clustered`, `bar_stacked`, `line_markers`, `pie_3d`, `doughnut`, etc.) and auto-detects text-only first columns as X-axis categories instead of plotting them as blank numeric series.
  - `excel_live_batch_read_ranges` accepts `cell_ref`/`cell` aliases for `range_ref` and `sheet`/`worksheet`/`worksheet_name`/`tab` aliases for `sheet_name`.
  - `create_document`, `create_workbook`, and `create_presentation` docstrings and `Sample Model Config/SYSTEM_PROMPT.md` clarify that parent directories are auto-created on save and anchor MCP routing via `check_office_status` across both wrapper clients (Bionic) and native MCP clients/CLIs.
- **Excel 16.115, Word 16.115 & PowerPoint Live Hardening:**
  - Fixed `excel_live_list_worksheets`, `excel_live_add_worksheet`, and `excel_live_activate_worksheet` `-50`/`-1700` errors on modern Microsoft Excel for Mac (`16.115`).
  - Fixed `save_document(format="pdf"|"rtf"|"txt"|"doc")` `-1708` errors in Microsoft Word 16.115 by opening export documents read-write (`read_only=False`), guarding post-`save as` document name reads, and auto-converting Word table `column_widths` passed in points (`>15`) or twips (`>500`) to inches.
  - Fixed `word_live_list_documents` (`count: 0`) and `word_live_read` mangling caused by Microsoft Word's reserved `us` enum shadowing the AppleScript unit separator (`uSep`/`rSep`/`gSep`), plus added `"insert"` / `"replace"` / `"overwrite"` mode aliases on `word_live_write`.
  - Fixed 5 PowerPoint bugs: removed temp UUID auto-open "Repair" popup (`6,186 ms` → `5.8 ms`), registered Slide 1 on `create_presentation`, stopped `add_text(placeholder="content"|"body"|"subtitle")` from overwriting slide titles, expanded `~` in `add_image`, formatted all paragraphs/`font_color`, defaulted blank decks to **16:9 widescreen**, and stripped duplicate leading bullet glyphs (`• •`).

### Added
- **Live MCP Skill Loader & 3-Tier Finance Skill Versioning (`check_office_status(skill_name=..., working_dir=...)`):** Reads live `skills/*/SKILL.md` directly from disk in 1 Turn-1 call (eliminating client skill caching/skipping), enforces synchronized 3-tier project-anchored skill versions (`2.3.1A`–`2.3.1C`), and mandates a dedicated pure-input `Assumptions` tab across all builder skills.
- **Deterministic R1C1 Financial-Logic Audit Detector (`audit_workbook_formulas`):** Catches silent wrong-month / wrong-period formula breaks (valid numbers with 0 Excel errors) with `expected_formula` & R1C1 signatures, canonicalizes pure commutative `+` sums, flags `#CIRCULAR!` self-references and 1-argument `#SYNTAX!` `NPV()` calls in `error_cells`, and eliminates Year-0 `0` literal false positives.
- **`save_workbook` Compile-Time Sanity Linter & Ground-Truth Write Helpers:** Fast post-build warnings on empty sheets, unformatted large/rate numbers, broken sheet refs, self-referencing circular formulas, and 1-arg `NPV()`; `batch_write_ranges` returns compact `cell_map` coordinates, range-spill warnings, `'Sheet'!A1` routing, formatted-number/`""` auto-coercion, and plural `fill_formulas` expansion; `excel_live_save` guards against clobbering dirty in-memory `openpyxl` edits.
- **4-Tier File Path Priority & Hard MCP Project-Folder Write Protection (`validators.py`):** Enforces exact path resolution `(1) Explicit user path > (2) Active client/Bionic Project Working Folder (MCP roots/list or check_office_status(working_dir=...)) > (3) Optional M365_MCP_OUTPUT_DIR` while **permanently blocking** any write inside the MCP server's own project folder (`PermissionError`).
- **Scoped LaunchServices Auto-Open & 7 Away-From-Keyboard (AFK) Hard-Stop Guards:** Waives macOS `Grant Access` popups strictly inside the trusted Project Working Folder via LaunchServices (including Project Folder PDF export staging) while preserving macOS `Grant Access` everywhere else with extended `45s` timeout (`M365_MCP_GRANT_ACCESS_TIMEOUT`), `grant_access_notice` on external saves, instant `already_open: true` recovery, and unified `awaiting_user_action: true` `HARD STOP` responses across timeouts, live-sync reload timeouts, unsaved manual edits, `-1743` Automation errors, and Formula Guard blocks.
- **Optional Corporate Templates (`M365_MCP_TEMPLATES_DIR`, `M365_MCP_PPT_TEMPLATE`, `M365_MCP_WORD_TEMPLATE`):** Seamless `.pptx`/`.potx` & `.docx`/`.dotx` corporate template loading with typo-safe numeric config parsing.
- **Model-Agnostic Stress-Test Suite (`Model-MCP Stress Test/STRESS_TEST_SUITE.md`):** 9-Phase / 12-Chat stress-test battery covering all 82 MCP tools (`EXCEL,COMPACT`, `EXCEL`, and `WORD,POWERPOINT`) and all 7 non-import Finance Skills.
- **Local Model Compatibility Documentation:** Documented tested local models (`Qwen3.6 35B A3B` GGUF Q6_K/Q8_0 primary with `Preserve Thinking = OFF`, `Qwen3.8 27B` MLX `Compatible (Slow)`, `Gemma 4 26B A4B` MLX on `oMLX 0.5.0` `Not Compatible`, `Nemotron 3 Nano Omni` GGUF `Not Compatible`) and recommended Bionic/llama.cpp settings (`Presence Penalty = 0.2`, `Repeat Penalty = 1.0`, Command Approvals `Off`, avoiding `&` in MCP server names) across `README.md`, `docs/HARDWARE_AND_PROFILE_GUIDE.md`, `docs/EXECUTIVE_COMPARISON_MATRIX.md`, `skills/README.md`, and `AGENTS.md`.
- **Automated Regression Tests:** Expanded suite to **46 passing tests** covering every fix above.

---

## [v2.3.0] - 2026-11-22

### Added
- **Excel-Style Formula Drag/Fill (`fill_formula`) in `batch_write_ranges`:** Supports 1D horizontal/vertical rows and 2D sensitivity grids (`{"sheet_name": "...", "range": "C4:H4", "fill_formula": "=C2*C3"}`) using `openpyxl.formula.translate.Translator`, cutting formula output tokens by 60–80%, eliminating off-by-one column typos, and respecting `$` anchors, spaced sheet quoting, and `M365_MCP_FORMULA_GUARD`.
- **Opt-In MCP Wire Debug Logger (`M365_MCP_DEBUG_LOG`):** Optional local JSONL logger (off by default) recording tool name, arguments, latency (ms), status, warnings, errors, and response previews for real-time debugging without polluting `stdout`/`stderr`.
- **Dedicated Gemma 4 System Prompt (`Sample Model Config/SYSTEM_PROMPT_GEMMA4_31B.md`):** Separate Finance & M365 system prompt tailored for Gemma 4 (`31B` / `26B A4B` MLX) with strict JSON, `fill_formula`, `SKILL-FIRST`, and `HARD STOP` rules.
- **Dirty In-Memory Warning on Live Excel Reads:** `excel_live_read_range` and `excel_live_batch_read_ranges` now emit a 1-line `warning` **only** when a matching in-memory `openpyxl` workbook has unsaved file-level edits not yet synced via `save_workbook` (zero extra tokens when clean).
- **Automated Test Coverage:** Expanded suite from **30 → 37 passing tests** covering `fill_formula` 1D/2D translation, `workbook_id` auto-resolution, LLM parameter aliases & shape-aware orientation, internal temp-file Grant Access guards, live `#VALUE!`/`#DIV/0!` surfacing, boolean `save_changes` coercion, dirty-state warnings, and `M365_MCP_DEBUG_LOG`.

### Changed
- **Universal `workbook_id` Auto-Resolution:** Made `workbook_id: Optional[str] = None` across all 12 compact Excel workbook-handle tools (`list_worksheets`, `add_worksheet`, `delete_worksheet`, `read_range`, `write_cell`, `batch_write_ranges`, `batch_format_workbook`, `add_data_validation`, `add_excel_table`, `create_chart`, `save_workbook`, `close_workbook`), auto-resolving when exactly 1 workbook is active in memory while remaining 100% backwards-compatible for explicit positional/keyword callers.
- **Universal LLM Parameter Aliases & Shape-Aware Orientation:**
  - `batch_write_ranges` now resolves `start_cell`/`range`/`cell_range`/`cell`, `sheet_name`/`sheet`/`worksheet`/`worksheet_name`/`tab`, and `data`/`values`, wraps flat 1D lists, and auto-orients transposed `N×1`/`1×N` arrays to match explicit ranges (e.g., `B3:F3`).
  - `read_range` now accepts `range` alongside `cell_range` and `range_ref`; `excel_live_close` and `word_live_close` coerce boolean `save_changes` (`true`/`false` → `"yes"`/`"no"`).
- **Hardened Live Excel Recalculation & macOS Sandbox Safety:**
  - Added live `calculate` in `open_excel_file` and `batch_read_live_excel_ranges`, plus `string value` fallback so `#VALUE!`, `#DIV/0!`, `#REF!`, `#NAME?`, `#N/A`, and `#NUM!` surface verbatim instead of blank strings.
  - Blocked `excel_live_open` and `word_live_open` on internal `/tmp` and macOS `/var/folders/.../T/` UUID temp files to eliminate macOS Office **Grant Access** modal hangs.
- **Hardened Prompts & Builder Skills:** Updated `SYSTEM_PROMPT.md` (`HARD STOP (ZERO TOOLS)`, `SKILL-FIRST`, no sandbox/Python bypass, `save_workbook` sync, no mental pre-calculation) and builder skills (`capex-project-analyzer`, `dcf-investment-template-builder`, `three-statement-projector`) for 1-call-per-sheet `fill_formula` builds; updated `README.md` reference config to `Repeat Penalty = 1.0 (Off)`.

---

## [v2.2.0] - 2026-11-21

### Added
- **2 New Multilingual (EN / FR / ES) Financial Statement Normalization Skills (`skills/`):**
  - **`financial-statement-extractor`:** Read-only discovery (`list_worksheets` → targeted `read_range`) of any raw company Excel file across any number of historical years, preserving every unique company account name verbatim and producing an IFRS/FASB Account Mapping Blueprint for 1-click approval.
  - **`historical-3stmt-rebuilder`:** Rebuilds raw company financials into a brand-new, formula-driven 3-statement `.xlsx` workbook (preserving verbatim account names, adding dynamic subtotals/totals/margins/CAGRs, cross-statement links, data validation, and live Excel proof that rebuilt totals equal raw reported totals).
- **Built-In Fresh-Chat Handoff Notes:** Added deterministic phase-boundary Fresh-Chat Handoff guidance (tied to Bionic's bottom-right `Context` meter) across `historical-3stmt-rebuilder`, `three-statement-projector`, `capex-project-analyzer`, and `dcf-investment-template-builder` without risky LLM token-count guessing.
- **Multilingual System Prompt (`V3.4`):** Updated `Sample Model Config/SYSTEM_PROMPT.md` to respond in the user's language (English, French, or Spanish) and register all 9 Finance Skills.
- **Automated `excel,compact` Skill-Coverage Test:** Extended `test_all_finance_skills_valid_schema_size_and_compliance` to verify all 9 skills (2–4 KB, 5-block, IFRS/FASB/SOX) and guarantee zero missing tools in `excel,compact` across all 8 Excel skills.
- **Targeted Multi-Tab Inspection (`inspect_workbook(sheet_names=...)`) & `read_range` Guardrails:** Added optional `sheet_names` filtering to `inspect_workbook` (returning both evaluated values and sparse A1 formulas for only the requested tabs in 1 call) plus `max_cols=50` capping and trailing-blank trimming on explicit `read_range` calls.

### Changed
- **Standardized `m365-mac-mcp` Naming Across Code, Skills & Docs (Backwards-Compatible):** Renamed main entrypoint to `src/m365_mac_mcp_server.py` (with a thin deprecation shim at `src/office365_mcp_server.py`), standardized the MCP server wire name (`m365-mac-mcp`), resource URI (`m365-mac-mcp://status`), temp directories (`/tmp/m365-mac-mcp`), and all environment variables (`M365_MCP_PROFILE`, `M365_MCP_LIVE_SYNC`, `M365_MCP_FORMULA_GUARD`, `M365_MCP_LOG_LEVEL`, `M365_MCP_APPLESCRIPT_TIMEOUT`, etc.) with silent deprecation-warning fallback for legacy `OFFICE_MCP_*` / `OFFICE365_MCP_*` keys, plus updated System Prompt (`V3.4`), all 9 Finance Skills, and documentation.
- **High-Precision SOX 404 Formula Audit:** Refined `audit_workbook_formulas` `suspicious_literals` detection to flag literal `'""'`, horizontal formula-row breaks, and hardcoded values on calculated rows (EN/FR/ES keywords) — eliminating ~95% of false-positive warnings on legitimate historical input rows.
- **Deferred Disk Persistence & Full `STRICT` Formula Guard:** Deferred `.xlsx` disk serialization until `save_workbook` (preventing redundant full-zip rewrites and ensuring intermediate writes never bypass `M365_MCP_LIVE_SYNC` unsaved-edits protection), staged PDF exports via temp files, extended `M365_MCP_FORMULA_GUARD=STRICT` to `add_formula`, and added `close_workbook` cleanup to all builder skills.

---

## [v2.1.2] - 2026-11-21

### Added
- **Standalone Executive Comparison Matrix (`docs/EXECUTIVE_COMPARISON_MATRIX.md`):** Added a dedicated, quick-reference Markdown matrix comparing 16 GB, 32 GB, and 64 GB Apple Silicon M4/M4 Pro/M4 Max configurations for `m365-mac-mcp`.

---

## [v2.1.1] - 2026-11-21

### Added
- **Hardware, Local Model & MCP Profile Guide (`docs/HARDWARE_AND_PROFILE_GUIDE.md`):** Comprehensive Apple Silicon (16 GB / 32 GB / 64 GB M4, M4 Pro, M4 Max) local model recommendations (MLX & GGUF) and a full 8-profile `OFFICE_MCP_PROFILE` performance, skill-compatibility, and hallucination-risk matrix.
- **Main README Summary:** Added a compact Hardware Tier & MCP Profile quick-reference table in `README.md` linking to `docs/HARDWARE_AND_PROFILE_GUIDE.md`.

---

## [v2.1.0] - 2026-11-21

### Added
- **`OFFICE_MCP_FORMULA_GUARD` (`literals_only` default | `strict` | `off`):** Atomic pre-write formula protection across all 6 Excel write tools (`write_cell`, `write_range`, `batch_write_ranges`, `excel_live_write_cell`, `excel_live_write_range`, `excel_live_batch_write_cells`), returning `status: "confirmation_required"` before modifying any cell and reporting `"formulas_updated"` counts.
- **One-Call Multi-Tab Creation:** Added optional `sheet_names: List[str]` parameter to `create_workbook` to create multiple tabs in a single call with zero leftover blank `Sheet1`.
- **7 IFRS / FASB / SOX 404 Finance Skills (`skills/`):** Added pure-Markdown (`2.5–3.4 KB` each) Finance Skills (`wall-street-formatter`, `model-auditor`, `live-what-if-runner`, `three-statement-projector`, `capex-project-analyzer`, `dcf-investment-template-builder`, `boardroom-brief-generator`) plus a comprehensive WIP user guide in `skills/README.md`.
- **`Sample Model Config/`:** Added verified Mac mini M4 Pro (64 GB) + `Qwen3.6 35B A3B — Q8_0` LM Studio & Bionic MCP screenshots and hardened **Finance & M365 Specialist System Prompt (`V3.4`)**.
- **Automated Test Coverage:** Expanded suite to **29 passing tests** including formula guard, LLM style aliases, multi-sheet `create_workbook`, and automated Finance Skills schema/compliance verification.

### Changed
- **Token & Latency Optimization (-43.3% Turn-1 Static Prefix):**
  - Rebalanced `OFFICE_MCP_PROFILE=excel,compact` to **25 non-overlapping tools (~2.4K tokens)** covering 100% of all 6 Excel Finance Skills (`create_chart`, `delete_worksheet`, and `excel_live_list_workbooks` promoted to compact).
  - Compacted MCP wire responses (`separators=(",", ":")`, `structured_output=False`), sparse A1 formula maps in `inspect_workbook` & live Excel reads, deduplicated Word `read_document` (`include_full_text=False` default), and stripped redundant Pydantic schema noise (`title`, nullable `anyOf`, `default: null`, `additionalProperties: true`).
- **Hardened `batch_format_workbook`:** Added support for flat per-range operation items, style-list aliases (`rules`, `formats`, `number_formats`), nested `font`/`fill`/`alignment`/`style` dicts, and explicit unknown-key `"warnings"`.
- **Blank Env Var Safety:** Hardened `src/utils/config.py` so blank/whitespace environment variable values safely fall back to documented defaults.
- **Licensing:** Switched to **Custom Non-Commercial / Source-Available License** (free for personal & academic use; commercial license available via `stejimenez@gmail.com`) with preserved upstream MIT attribution in `NOTICE`.

---

## [v2.0.0] - 2026-11-20

### Added
- Rebranded to **Microsoft 365 for Mac MCP (`m365-mac-mcp`)** by **Sterling Jimenez, Ph.D.** (`stejimenez@gmail.com`).
- Dual-mode architecture combining file-level manipulation (`openpyxl`, `python-docx`, `python-pptx`) with serialized, `argv`-safe AppleScript automation verified on **macOS 27.2.1** and **Microsoft Office for Mac 16.115 / 16.115.1**.
- Composable `OFFICE_MCP_PROFILE` tool filtering (`full`, `compact`, `excel`, `excel,compact`, `word`, `powerpoint`, `excel,word`, `word,powerpoint`).
- Live Excel Auto-Sync (`OFFICE_MCP_LIVE_SYNC=auto|off`) with window/sheet/zoom/scroll/selection restoration and unsaved-edits protection.
- Batch Excel & live AppleScript operations (`batch_write_ranges`, `batch_format_workbook`, `excel_live_batch_read_ranges`, `excel_live_batch_write_cells`), formula auditing (`audit_workbook_formulas`), one-call inspection (`inspect_workbook`), native Excel tables, named cell styles, data validation, invalid-data circles, and rich `.docx` table/paragraph styling.
