# LXC VIET EXCEL — Excel Feature Gap Matrix

Audit basis: effective source on `overhaul/ai-native-foundation` at commit `4ffe86d` (build #371), current patch inventory, regression logs, Windows installer smoke test, GUI proof, and the AI-native overhaul plan. Build #371 passed 8/8 regression shards (three rounds each) and Windows packaging/launch/install checks; LibreOffice Calc interoperability was skipped in that run. Build #372 changes the workflow to run Calc interoperability by default and is pending.
Status vocabulary:
- **Có**: implemented and represented by current source/tests; does not imply full Excel parity.
- **Một phần**: limited implementation or incomplete interaction/round-trip guarantees.
- **Thiếu**: not implemented or explicitly documented as unsupported.
- **Chưa xác minh**: source inventory is insufficient; do not advertise support until tested.

This is an engineering backlog, not a claim that the features below have already been implemented.

## 1. Current feature inventory

| Excel capability | Current LXC status | Gap / acceptance needed |
|---|---|---|
| Ribbon, quick commands, Name Box, Formula Bar, worksheet grid, sheet tabs, status bar | Có / Một phần | Complete keyboard navigation, accessibility, resize behavior, responsive layouts, and actual Windows screenshot review. |
| Multi-sheet workbook, create/rename/delete/switch sheets | Có | Verify cross-sheet references, copy/move sheets, grouped sheets, and sheet visibility. |
| XLSX open/save | Một phần | Add broad real-world round-trip fixtures; verify styles, drawings, links, formulas, print settings, tables, and extensions without silent loss. |
| XLSM preservation | Một phần | Preserve VBA project only; test actual macro-containing fixtures. Never execute VBA without a reviewed sandbox. |
| XLS legacy format | Một phần | Values-focused path; full legacy formulas/styles/charts are not guaranteed. |
| CSV import/export | Một phần | Flat current-sheet export; add import wizard, encoding/delimiter preview, locale-aware numbers/dates, and explicit loss warnings. |
| ODS interoperability | Một phần | Expand round-trip fixtures and report feature loss, not only successful conversion. |
| Formula calculation | Một phần | Add dependency graph, recalculation, cross-sheet/range references, dates, lookup, financial/statistical/text functions, error propagation, circular-reference handling, and conformance suite. |
| Cell formatting, number formats, borders, merge, wrap, AutoFit | Một phần | Complete format painter, styles dialog, custom formats, row/column hide/unhide, outline/grouping, and richer alignment. |
| Find / Replace | Một phần | Search all sheets, formulas/values, case/whole-cell options, replace-all preview, and next/previous navigation. |
| Sort / Remove duplicates | Một phần | Stable multi-column sort, header detection, locale-aware comparison, and safe undo/redo. |
| AutoFilter | Một phần | 0.6.1 adds a column/value checklist dialog, multi-column criteria, visible-row hiding and clear/restore behavior; native filter criteria persist in XLSX. Search, custom conditions, header dropdown arrows and full Excel semantics remain. CI pending. |
| Charts | Một phần | 0.6.3 adds column/bar/line/area/pie/doughnut creation, title/axis/legend/size/anchor controls, chart management and XLSX round-trip tests. In-grid rendering, full series/axis formatting, combo charts and chart fidelity remain. CI pending. |
| Tables (structured references) | Một phần | 0.6.0 creates native XLSX tables; 0.6.8 adds table style selection, rename and safe definition deletion with round-trip tests. Resize, totals row, structured-reference parser and in-grid banded rendering remain. CI pending. |
| Named ranges / Name Manager | Một phần | Workbook- and sheet-scoped create/edit/delete and XLSX persistence exist; still add robust formula resolution, validation against invalid references, UI edge cases and compatibility fixtures. |
| Data Validation | Một phần | 0.5.7 rule manager plus 0.6.7 adds in-cell list Combobox and entry validation for list/whole/decimal/date/textLength/custom rules. Named ranges, formula edge cases, error-style override UX and broader round-trip fixtures remain. CI pending. |
| Conditional Formatting | Một phần | 0.6.2 adds cell-value rule manager (equal/not equal/comparison/between), fill/font colors, XLSX rule persistence and temporary visible-cell preview. Formula rules, priority manager UI, color scales/data bars/icon sets remain. CI pending. |
| PivotTables / PivotCharts | Một phần | 0.7.7 adds a local aggregation-based PivotTable builder. 0.8.2 adds PivotChart-style column/bar/line/area/pie charts from the generated summary sheet, with multi-series support, grand-total exclusion, placement and XLSX chart round-trip tests. It is not a native refreshable Excel PivotTable/PivotChart: field drag/drop, cache refresh, interactive pivot filters, slicers, grouping/date buckets and chart-to-pivot cache linkage remain absent. |
| Power Query / Get & Transform | Một phần | 0.7.9–0.8.0 adds an offline Query Studio subset: filters, column selection, sorting, deduplication, grouping/aggregates, append and key-based joins, saved definitions and refresh into output sheets. It is not the Microsoft M engine; source connectors, type inference, preview/error-row UX, query folding, cancellation and full M compatibility remain. |
| Data Model / Power Pivot | Một phần | 0.8.1 adds workbook-local one-to-many relationship metadata, integrity checks (duplicate/orphan/blank keys) and aggregate summaries across related sheets. It is not the full Power Pivot engine: multiple relationship paths, many-to-many, DAX measures, calculation groups, model compression and external data sources remain. |
| Dynamic arrays / spill formulas | Thiếu | Add array evaluation, spill-range ownership, #SPILL! errors, and formula compatibility tests. |
| Advanced formula library | Thiếu | Expand lookup/reference, date/time, financial, statistical, engineering, text, information, and modern Excel functions. |
| What-if analysis / Goal Seek / Scenario Manager | Một phần | 0.6.6 adds numerical Goal Seek for supported same-sheet formulas with bracket/secant solving and convergence/error handling. Scenario Manager, multi-sheet formula edge cases and full formula-engine conformance remain. CI pending. |
| Sheet/workbook protection | Một phần | 0.6.5 adds sheet and workbook-structure protection/unprotection, password verification and XLSX persistence tests. Excel legacy protection hashes are not encryption. CI pending. |
| Comments / threaded notes | Một phần | 0.6.5 adds cell comment add/remove and XLSX persistence. Threaded collaboration is not available. CI pending. |
| Hyperlinks / external links | Một phần | 0.6.5 adds safe http/https/mailto hyperlink add/remove and persistence; external workbook link management remains. CI pending. |
| Images and drawings | Một phần | Image insertion/removal and image drag/cache/throttle patches are present; build #371 image-editing and three-language preflight passed. Still require broader actual UI interaction coverage, crop/resize/anchor fidelity, shapes, and save-close-reopen round-trip fixtures. |
| Print layout / page breaks / headers / footers | Một phần | 0.5.8 page setup plus 0.6.4 print-area pagination preview and manual row/column breaks. Headers/footers, repeat titles, print scaling fidelity and actual printer/PDF parity remain. CI pending. |
| Keyboard shortcuts / accessibility | Một phần | Excel-style shortcut coverage, focus order, screen-reader labels, high contrast, and keyboard-only test pass. |
| Co-authoring / cloud sync / version history | Thiếu | Separate optional collaboration architecture; never silently upload local workbook data. |
| Add-ins / Office Scripts / VBA execution | Thiếu | Do not execute untrusted code. Any future extension system requires permissions, signing, sandboxing, and audit logs. |
| Machine output import / EditWay integration | Một phần | 0.7.0 adds CSV/XLSX/XLSM/XLS import, Vietnamese/English/Chinese header aliases, explicit mapping, preview, validation, duplicate-safe append and source-row/file traceability; the File menu and Data ribbon expose the import flow. Build #371 regression tests pass. Vendor-specific EditWay export schemas, machine-specific protocol adapters, order-to-cut-layout export, and machine-result reconciliation are not implemented yet. |\n| AI Ask / Plan / Edit with preview and undo | Một phần | Expand typed operations to formatting, charts, sheets, tables, pivots and data cleaning; preserve explicit user approval, audit, privacy scopes, and rollback. |

## 2. Implementation order

### P0 — protect workbook integrity
1. Build a canonical, reviewable source tree from the current ordered patch pipeline.
2. Introduce a capability registry by file format and feature (full / partial / read-only / values-only / unsupported).
3. Warn before save/export when unsupported workbook features may be lost; never silently discard them.
4. Add real XLSX/XLSM/ODS/CSV fixtures and semantic round-trip assertions.
5. Complete formula dependency/recalculation behavior and error semantics.

### P1 — complete daily Excel workflows
1. Interactive AutoFilter dropdowns with checklist/search/clear and correct visible-row behavior.
2. Name Manager with workbook/sheet scope and formula integration.
3. Data Validation editor and in-cell dropdown behavior.
4. Conditional Formatting rule manager and visible rendering.
5. Chart editor and chart rendering inside the worksheet.
6. Print setup and print preview.
7. Sheet/workbook protection and robust comments/hyperlinks handling.

### P2 — analytical spreadsheet capabilities
1. PivotTable aggregation/data model, then interactive field layout and PivotCharts.
2. Power Query-style deterministic transformation pipeline.
3. Dynamic array formula engine and expanded Excel formula coverage.
4. Goal Seek / Scenario Manager and large-data benchmarks.

### P3 — advanced and collaborative capabilities
1. Optional co-authoring and version history with explicit cloud data controls.
2. Signed/sandboxed extension model; VBA execution remains disabled until security review.
3. Office Scripts / automation compatibility only after a safe permission model exists.

## 3. Required acceptance gates for every new feature

- A feature has a documented support level and user-visible limitation.
- Unit tests cover normal, boundary, malformed, and regression cases.
- Integration tests operate on real workbook files, not only mocked objects.
- Round-trip tests compare cell values, formulas, styles, workbook structure, and supported objects.
- UI tests exercise the feature through actual controls and keyboard interaction.
- Undo/redo and save/reopen behavior are verified where applicable.
- Unsupported content is preserved or the user receives a clear warning before a destructive conversion.
- Windows build, launch, installer, and actual application-window screenshot pass before release.
- No feature is marked complete based only on a successful Python import, static source scan, or CI job that skipped the relevant tests.

## 4. Immediate next implementation slice

Start with **Name Manager** and **interactive AutoFilter** after the canonical source baseline is established. These are high-frequency spreadsheet workflows, smaller and safer to validate than PivotTables or Power Query, and provide a foundation for later formula and data-model work.

Do not claim full Microsoft Excel compatibility. LXC should publish an evidence-backed feature matrix and improve compatibility incrementally.

## 5. Additional implementation slice on `overhaul/ai-native-foundation`

The following patch sets have been added to the canonical build and Windows UI workflows. They are **implementation candidates pending the latest CI runs**, not release-certified features:

- `patch_ribbon_actions_060.py`: merge/unmerge, clear contents/formats, number formats, format painter, table creation, hide/show and AutoFit commands.
- `patch_autofilter_ui_061.py`: checklist filter dialog with multi-column criteria and hidden-row restoration.
- `patch_conditional_formatting_062.py`: native XLSX cell-value rules and temporary preview overlay.
- `patch_chart_editor_063.py`: chart creation and management for six chart families.
- `patch_print_preview_064.py`: print pagination preview and manual page breaks.
- `patch_workbook_tools_065.py`: comments, safe hyperlinks, sheet/workbook protection, text-to-columns and formula trace commands.
- `patch_goal_seek_066.py`: Goal Seek for formulas supported by the current formula evaluator.
- `patch_data_validation_input_067.py`: in-cell list dropdown and input validation enforcement.
- `patch_table_manager_068.py`: table style manager, table rename and non-destructive definition deletion.

Do not promote any item above to **Có** until the targeted tests, XLSX round-trip tests, Windows UI proof, and installer workflow pass. Build #371 passed the 8 regression shards and Windows build/launch/install checks, but its optional LibreOffice interoperability tests were skipped. Build #372 is intended to close that gap. Remaining major parity areas include native refreshable PivotTables/PivotCharts, Power Query, Data Model, dynamic arrays, advanced formula coverage, full chart rendering, and collaboration/extensions.


### 0.8.2 — PivotChart-style summaries

- Added `patch_pivot_chart_082.py` and `test_pivot_chart_082.py` to the Windows build, canonical effective-source validation, and interactive UI proof workflows.
- Creates column, bar, line, area, and single-series pie charts from an existing LXC PivotTable summary sheet; supports multiple numeric series, excludes the grand-total row from plotted categories, sets chart title and anchor, and persists as an editable XLSX chart object.
- This is a chart generated from the PivotTable result range, **not** a native Excel PivotChart connected to a PivotCache. Native PivotChart refresh/filter linkage and slicers remain open work.
- The source-validation workflow file list also had a missing comma between `lxc_updater.py` and `patch_auto_update_071.py`; the separator is corrected in this change.
