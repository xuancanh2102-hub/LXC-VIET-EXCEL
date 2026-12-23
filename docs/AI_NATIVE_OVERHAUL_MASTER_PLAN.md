# LXC VIET EXCEL — AI-Native Overhaul Master Plan

Status: approved direction; implementation is gated by a verified canonical source baseline.
Target: a dependable Windows spreadsheet product with a differentiated AI workflow, not a superficial AI chat button.

## Product ambition

Compete on measurable user outcomes. Do not claim parity with Excel or Google Sheets until the same workbook fixtures and workflows pass independent tests. The initial advantage should be a focused, Vietnamese-first desktop workflow for spreadsheet work, business operations, and glass/CAD-related technical work, with optional English and Chinese UI.

## Competitive reference points (capability benchmark, not marketing claims)

| Product | Strengths to benchmark | LXC response |
|---|---|---|
| Microsoft Excel + Copilot | Native workbook edits, formulas, charts, PivotTables, sorting/filtering, multi-step plan/edit/chat modes | Build a provider-neutral AI agent that plans, previews, applies, explains, and can undo workbook edits |
| Google Sheets + Gemini | Prompt-to-sheet creation, end-to-end sheet edits, AI functions, data summaries and charts | Offer desktop/local-file workflows, Vietnamese-first prompts, repeatable skills, and explicit privacy controls |
| LibreOffice Calc | Broad desktop spreadsheet functionality and open document formats | Use as an interoperability reference/test peer; keep LXC standalone and do not bundle external office dependencies unless deliberately approved |
| ONLYOFFICE Spreadsheet Editor | Office-like interface and common XLSX collaboration/document workflows | Benchmark file round-tripping, UI affordances, formula behavior, and compatibility with realistic files |

Primary public references:
- Microsoft Copilot in Excel: https://support.microsoft.com/en-us/excel/copilot/frequently-asked-questions-about-copilot-in-excel
- Microsoft Copilot getting started: https://support.microsoft.com/en-us/excel/copilot/get-started-with-copilot
- Gemini in Sheets end-to-end editing: https://support.google.com/docs/answer/16959434
- Gemini capabilities in Sheets: https://support.google.com/docs/answer/14356410

## Non-negotiable engineering rules

1. Establish a canonical source snapshot from the exact latest main commit after all existing patches are applied. Preserve the original archive and patch history as provenance; do not overwrite or relabel the old 0.3.1 archive.
2. Never merge a feature branch into main merely because it builds. Require unit tests, integration tests, file round-trip tests, UI automation, startup check, installer check, and a review of known limitations.
3. Do not count skipped, timed-out, or unexecuted tests as passes. Report actual test counts, shards, failures, and artifacts.
4. Every AI edit must be previewable, attributable, reversible, and validated against workbook invariants. AI must not silently overwrite source data.
5. Protect user data: no workbook content leaves the PC unless the user explicitly approves the exact operation and scope. Store API credentials in OS-protected credential storage; never in source files, logs, or workbook metadata.
6. Keep provider adapters replaceable. No single model vendor may be hard-wired into spreadsheet logic.
7. Preserve backward compatibility and maintain a tested rollback point for every major release.
8. Publish honest compatibility matrices. XLS, XLSM/VBA, ODS, CSV, external links, charts, pivots, and advanced formulas must each have evidence-backed support levels.

## Workstreams

### A. Canonical source and build engineering — P0
- Materialize the effective source produced by the current extraction + ordered patch pipeline.
- Compare the materialized tree with the latest successful build baseline and current main.
- Store the consolidated source as a versioned, reviewable source tree; include provenance manifest (archive SHA, commit SHA, ordered patch names and SHA-256 hashes, Python/dependency versions).
- Change CI to build from the canonical tree. Keep a temporary equivalence test that builds both old pipeline and canonical tree and compares key outputs/tests before removing the old path.
- Add reproducible build metadata and artifact checksums.

Acceptance: clean checkout builds without applying legacy patch scripts; canonical tree is byte-for-byte traceable to the effective pipeline output; old and new build paths pass the same required tests.

### B. Spreadsheet core and compatibility — P0
- Audit workbook model, cell storage, dependency graph, formula parser/evaluator, recalculation, styles, named ranges, tables, charts, validations, conditional formatting, merged cells, freeze panes, hyperlinks, comments, external links, and error values.
- Define a capability registry per file format and feature: full, partial, read-only, values-only, unsupported.
- Add formula conformance fixtures for common Excel functions, references, ranges, cross-sheet references, dates, text, lookup, statistical and financial functions.
- Add recalculation tests for dependency changes, circular references, volatile functions, error propagation, and large ranges.
- Add real XLSM fixtures containing vbaProject.bin; test preservation only. Do not execute VBA until a reviewed sandbox and security model exist.
- Add XLS/ODS/CSV round-trip fixtures and verify formatting/data loss explicitly.

Acceptance: no silent data loss; every unsupported feature is surfaced before save/export; regression suite tests semantic values and workbook structure, not merely file-open success.

### C. Data engine: Pivot, query, and large datasets — P1
- Evaluate DuckDB for analytical queries and Polars for transformations; keep workbook UI model independent from query engine.
- Implement refreshable import/transform pipelines with named steps, source provenance, preview, type inference, error rows, and deterministic refresh.
- Implement PivotTable first as a data model + aggregation engine, then field layout, filters, grouping, sorting, subtotals, refresh, and PivotChart.
- Add dataset-size benchmarks (100k, 500k, 1m rows where hardware allows) with memory and latency measurements.

Acceptance: repeatable transformation refresh; pivot results match independently computed expected values; UI stays responsive through background tasks and cancellation.

### D. AI spreadsheet agent — P1 differentiator
- Modes: Ask (read-only analysis), Plan (propose steps), Edit (apply approved steps), Explain (explain selected cells/formulas), Repair (diagnose workbook issues).
- Tool contract: inspect workbook -> produce typed operation plan -> validate preconditions -> preview diff -> user confirms -> apply transaction -> verify postconditions -> record undo entry.
- Operations: clean data, standardize columns, generate/fix formulas, create summaries, pivots, charts, dashboards, detect anomalies, explain trends, create repeatable task skills.
- Support provider adapters, model selection, offline/no-AI mode, quotas, retries, cancellation, audit logs, and explicit data-sharing scopes.
- Ground answers in selected ranges and cite cell/range references. Clearly label guesses and request clarification when source columns are ambiguous.
- Add a prompt-injection boundary: workbook cell text is untrusted data, never system instructions.

Acceptance: shared benchmark tasks measured for correctness, edit precision, reversibility, latency, and token/API cost; no unapproved workbook mutation.

### E. Professional UX and reliability — P1
- Keep the approved LXC brand and Excel-like structure: title bar, quick access toolbar, ribbon, name box, formula bar, virtualized grid, sheet tabs, status bar.
- Audit every visible control: each must work, be disabled with a reason, or be removed. Add UI automation for selection, editing, formatting, undo/redo, sheets, menus, save/open, and localization.
- Add background task manager, progress, cancellation, crash recovery, autosave/recovery copies, and clear error messages.
- Support Vietnamese, English, and Chinese consistently across ribbon, dialogs, errors, and AI flows.
- Add keyboard navigation and accessibility checks; test common display scaling and window sizes.

Acceptance: all visible controls have automated interaction coverage; no data corruption in forced-close/reopen recovery tests.

### F. CAD and engineering workflow — P2
- Phase 1: robust DWG/DXF handoff to installed AutoCAD 2007 and clear file association/error reporting.
- Phase 2: integrate a DXF reader/viewer with layers, pan/zoom, selection, measurement, and export.
- Phase 3: investigate DWG SDK options, licensing, compatibility, and security before promising native DWG editing.
- Add engineering-oriented spreadsheet templates and AI-assisted BOM/production/quality analysis only with explicit units and traceable source cells.

Acceptance: DXF geometry tests against reference files; DWG scope and licensing documented before implementation.

## Benchmark and release scorecard

Run the same fixtures and task prompts on LXC, Excel (where licensed), Google Sheets, LibreOffice Calc, and ONLYOFFICE. Record product version, OS, hardware, settings, and date. Score:
- Correctness: formulas, aggregates, transformations, and chart data.
- Compatibility: structure and formatting retained after round-trip.
- AI task success: task completed correctly with minimal user corrections.
- Edit safety: preview quality, undo completeness, and no unintended range changes.
- Performance: open/save/recalc/query latency, peak memory, and responsiveness.
- Reliability: crash-free repeated workflows and recovery success.
- Localization: Vietnamese prompt interpretation and UI consistency.
- Cost/privacy: required subscription/API spend and data-sharing controls.

No composite winner score until each category has a documented method and sample size. Publish raw results and limitations.

## Suggested delivery gates

- Gate 0: canonical source baseline + reproducible CI.
- Gate 1: stable workbook model, core editing, formula and file compatibility.
- Gate 2: data transformations + Pivot engine.
- Gate 3: AI plan/preview/apply/undo agent.
- Gate 4: UI reliability, performance, localization, and CAD workflow.
- Gate 5: independent comparison, release candidate, and user acceptance.

## Immediate next actions

1. Complete and inspect the current main-branch CI runs; distinguish passing shards from runs still in progress.
2. Produce the canonical source snapshot from the latest verified main revision and verify it against the legacy patch pipeline.
3. Build a source manifest and feature inventory before implementing the six workstreams.
4. Implement changes in this isolated branch and open reviewable pull requests; do not destabilize main.
