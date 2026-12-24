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
| CSV import/export | Một phần | Flat current-sheet export; add import wizard, encoding/delimiter preview, locale-aware numbers/dates, and explicit loss warnings. |
| ODS interoperability | Một phần | Expand round-trip fixtures and report feature loss, not only successful conversion. |
| Formula calculation | Một phần | Add dependency graph, recalculation, cross-sheet/range references, dates, lookup, financial/statistical/text functions, error propagation, circular-reference handling, and conformance suite. |
| Cell formatting, number formats, borders, merge, wrap, AutoFit | Một phần | Complete format painter, styles dialog, custom formats, row/column hide/unhide, outline/grouping, and richer alignment. |
| Find / Replace | Một phần | Search all sheets, formulas/values, case/whole-cell options, replace-all preview, and next/previous navigation. |
| Sort / Remove duplicates | Một phần | Stable multi-column sort, header detection, locale-aware comparison, and safe undo/redo. |
| AutoFilter | Một phần | Current filter range setup is not a complete Excel-style interactive filter dropdown UI with value checklists, search, custom conditions, and visible-row semantics. |
| Charts | Một phần | Basic chart insertion exists; chart rendering/editing, chart types, series formatting, labels, axes, combo charts, and round-trip fidelity are incomplete. |
| Tables (structured references) | Chưa xác minh | Add create/resize/style table UI, totals row, structured-reference parser, and table round-trip tests. |
| Named ranges / Name Manager | Một phần | Workbook- and sheet-scoped create/edit/delete and XLSX persistence exist; still add robust formula resolution, validation against invalid references, UI edge cases and compatibility fixtures. |
| Data Validation | Một phần | Basic rule manager supports list/whole/decimal/date/textLength/custom and XLSX persistence; still add in-cell dropdown rendering, input/error enforcement during cell edit, broader formula rules and round-trip fixtures. |
| Conditional Formatting | Một phần | Add rule manager, priority/stop-if-true, formula rules, color scales/data bars/icon sets, and rendering parity. |
| PivotTables / PivotCharts | Thiếu | Implement data model + aggregation engine first; then field layout, filters, grouping, sorting, subtotals, refresh, and PivotCharts. |
| Power Query / Get & Transform | Thiếu | Add repeatable import/transform steps, type inference, preview, error rows, source provenance, refresh, and cancellation. |
| Data Model / Power Pivot | Thiếu | Separate analytical model, relationships, measures, and documented compatibility boundary. |
| Dynamic arrays / spill formulas | Thiếu | Add array evaluation, spill-range ownership, #SPILL! errors, and formula compatibility tests. |
| Advanced formula library | Thiếu | Expand lookup/reference, date/time, financial, statistical, engineering, text, information, and modern Excel functions. |
| What-if analysis / Goal Seek / Scenario Manager | Thiếu | Add reproducible solver/scenario engine and result audit. |
| Sheet/workbook protection | Chưa xác minh | Add protection UI and tests; document that file protection is not encryption. |
| Comments / threaded notes | Một phần / chưa xác minh | Preserve legacy comments and define a separate notes model; threaded collaboration is not currently available. |
| Hyperlinks / external links | Một phần / chưa xác minh | Add safe link editor, update/break links, link status, and no-network-by-default behavior. |
| Images and drawings | Một phần | Image insert/remove exists; add shape drawing, crop/resize/anchor controls and robust round-trip tests. |
| Print layout / page breaks / headers / footers | Thiếu hoặc chưa xác minh | Add page setup, print area, scaling, margins, page breaks, headers/footers, and print preview. |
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
