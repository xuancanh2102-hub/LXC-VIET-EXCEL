# LXC VIET EXCEL — Excel Feature Gap Matrix

Audit basis: repository README 0.5.4, current effective patch inventory, UI tests, and the AI-native overhaul plan.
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
| CSV import/export | Một phần | Import regression coverage now includes UTF-8 BOM, UTF-16 (LE/BE BOM), CP1258 Vietnamese, comma/semicolon/tab/pipe delimiters, quoted delimiters/quotes, embedded newlines, and leading-zero identifiers. Still needs an interactive import preview, explicit encoding/delimiter override, locale-aware numbers/dates, formula-injection policy, and export-loss warnings. |
| ODS interoperability | Một phần | Expand round-trip fixtures and report feature loss, not only successful conversion. |
| Formula calculation | Một phần | Add dependency graph, recalculation, cross-sheet/range references, dates, lookup, financial/statistical/text functions, error propagation, circular-reference handling, and conformance suite. |
| Cell formatting, number formats, borders, merge, wrap, AutoFit | Một phần | Complete format painter, styles dialog, custom formats, row/column hide/unhide, outline/grouping, and richer alignment. |
| Find / Replace | Một phần | Search all sheets, formulas/values, case/whole-cell options, replace-all preview, and next/previous navigation. |
| Sort / Remove duplicates | Một phần | 0.5.4 adds selected-range whole-row sorting and duplicate-key removal (values, translated formulas, styles, comments, hyperlinks and row dimensions); merged-cell intersections are rejected. The current development branch extends sorting to multiple selected columns with left-to-right priority, keeps blank keys last in ascending/descending order, and asks for confirmation when a conservative heuristic detects unique text headers above typed data; duplicate removal uses the same header confirmation. Run #538 passes the focused 8-test suite and Windows installer smoke test. Two real XLSX save/reopen tests cover sort and duplicate removal. The sort round-trip assertions are being extended to include row-level styles; locale-aware collation and explicit undo/redo verification remain. |
| AutoFilter | Một phần | 0.6.1 adds a column/value checklist dialog, multi-column criteria, visible-row hiding and clear/restore behavior; native filter criteria persist in XLSX. 0.6.9 adds case-insensitive substring search in the value checklist; its focused tests and Windows build passed in both push and pull-request CI. Custom conditions, header dropdown arrows and full Excel semantics remain. |
| Charts | Một phần | 0.6.3 adds column/bar/line/area/pie/doughnut creation, title/axis/legend/size/anchor controls, chart management and XLSX round-trip tests. In-grid rendering, full series/axis formatting, combo charts and chart fidelity remain. CI pending. |
| Tables (structured references) | Một phần | 0.6.0 creates native XLSX tables; 0.6.8 adds table style selection, rename and safe definition deletion with round-trip tests. Resize, totals row, structured-reference parser and in-grid banded rendering remain. CI pending. |
| Named ranges / Name Manager | Một phần | Workbook- and sheet-scoped create/edit/delete and XLSX persistence exist; Undo history restores both scopes. New formula integration resolves workbook/sheet-scoped single-cell names, cross-sheet named cells, constant names, and named ranges inside aggregate functions, with focused XLSX round-trip tests. Complex external references, dynamic formulas, full Excel name grammar, and reference validation remain. CI pending. |
| Data Validation | Một phần | 0.5.7 rule manager plus 0.6.7 adds in-cell list Combobox and entry validation for list/whole/decimal/date/textLength/custom rules. Named ranges, formula edge cases, error-style override UX and broader round-trip fixtures remain. CI pending. |
| Conditional Formatting | Một phần | 0.6.2 adds cell-value rule manager (equal/not equal/comparison/between), fill/font colors, XLSX rule persistence and temporary visible-cell preview. Formula rules, priority manager UI, color scales/data bars/icon sets remain. CI pending. |
| PivotTables / PivotCharts | Thiếu | Implement data model + aggregation engine first; then field layout, filters, grouping, sorting, subtotals, refresh, and PivotCharts. |
| Power Query / Get & Transform | Thiếu | Add repeatable import/transform steps, type inference, preview, error rows, source provenance, refresh, and cancellation. |
| Data Model / Power Pivot | Thiếu | Separate analytical model, relationships, measures, and documented compatibility boundary. |
| Dynamic arrays / spill formulas | Thiếu | Add array evaluation, spill-range ownership, #SPILL! errors, and formula compatibility tests. |
| Advanced formula library | Thiếu | Expand lookup/reference, date/time, financial, statistical, engineering, text, information, and modern Excel functions. |
| What-if analysis / Goal Seek / Scenario Manager | Một phần | 0.6.6 adds numerical Goal Seek for supported same-sheet formulas with bracket/secant solving and convergence/error handling. Scenario Manager, multi-sheet formula edge cases and full formula-engine conformance remain. CI pending. |
| Sheet/workbook protection | Một phần | 0.6.5 adds sheet and workbook-structure protection/unprotection, password verification and XLSX persistence tests. Excel legacy protection hashes are not encryption. CI pending. |
| Comments / threaded notes | Một phần | 0.6.5 adds cell comment add/remove and XLSX persistence. Threaded collaboration is not available. CI pending. |
| Hyperlinks / external links | Một phần | 0.6.5 adds safe http/https/mailto hyperlink add/remove and persistence; external workbook link management remains. CI pending. |
| Images and drawings | Một phần | Image insert/remove exists; add shape drawing, crop/resize/anchor controls and robust round-trip tests. |
| Print layout / page breaks / headers / footers | Một phần | 0.5.8 page setup plus 0.6.4 print-area pagination preview and manual row/column breaks. Headers/footers, repeat titles, print scaling fidelity and actual printer/PDF parity remain. CI pending. |
| Keyboard shortcuts / accessibility | Một phần | Excel-style shortcut coverage, focus order, screen-reader labels, high contrast, and keyboard-only test pass. |
| Co-authoring / cloud sync / version history | Thiếu | Separate optional collaboration architecture; never silently upload local workbook data. |
| Add-ins / Office Scripts / VBA execution | Thiếu | Do not execute untrusted code. Any future extension system requires permissions, signing, sandboxing, and audit logs. |
| AI Ask / Plan / Edit with preview and undo | Một phần | Expand typed operations to formatting, charts, sheets, tables, pivots and data cleaning; preserve explicit user approval, audit, privacy scopes, and rollback. |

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

Do not promote any item above to **Có** until the targeted tests, XLSX round-trip tests, Windows UI proof, and installer workflow pass. Remaining major parity areas include PivotTables, Power Query, Data Model, dynamic arrays, advanced formula coverage, full chart rendering, and collaboration/extensions.
