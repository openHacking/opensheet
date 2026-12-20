# Changelog

## 0.2.0-dev.0 — Unreleased development candidate

This candidate is not a stable release and has not been published to npm. Review the [capability inventory](docs/capabilities.md), [known limits](docs/implementation-status.md) and [roadmap gates](ROADMAP.md) before deploying it.

### Added and changed

- Replace inherits the Find query’s visibility setting. Preview and commit skip hidden and filtered cells when Include hidden cells is off.
- Replace literal text across visible worksheets from workbook Find, with one preview and one undo step.
- Expand spreadsheet workflows with multi-key filtering and sorting, fill and paste options, find/replace, annotations, and row, column and freeze controls.
- Copy visible cells as formatted text from the editor's Cell actions menu, including in read-only mode.
- Preview and apply supported custom number format codes from the editor's Number format menu.
- Use numeric thresholds in custom decimal formats to switch between units such as thousands and millions.
- Preserve stored numbers and conditional decimal formats when transferring Calc clipboard HTML.
- Expand formula functions and documented coercion, error, date, lookup and reference behavior; retain explicit limits and documented differences from other spreadsheet applications.
- Calculate factorials and unordered selections with `FACT`, `FACTDOUBLE`, `COMBIN` and `COMBINA`. XLSX conversion reports potential differences in how readers evaluate `COMBINA`.
- Classify scalar values and spreadsheet errors with `TYPE` and `ERROR.TYPE`. The local file review recalculates the type of a formula result after import.
- Select a scalar result by position with `CHOOSE`. Only the selected choice is evaluated, and XLSX conversion flags potentially range-valued arguments.
- Generate A1 or R1C1 address text with `ADDRESS`, including absolute and mixed anchors and optional sheet qualifiers.
- Rank numeric values with `RANK`, `RANK.EQ` and `RANK.AVG`, including ascending order and average ranks for ties.
- Calculate middle and kth values with `MEDIAN`, `LARGE` and `SMALL`, counting duplicate numeric values separately.
- Calculate inclusive and exclusive percentiles and quartiles, including the legacy `PERCENTILE` and `QUARTILE` formulas.
- Calculate population and sample variance and standard deviation with `VAR.P`, `VAR.S`, `STDEV.P` and `STDEV.S`, including their legacy names.
- Return rounded decimal and US dollar text with `FIXED` and `DOLLAR`. XLSX conversion flags potential differences in locale and rounding.
- Add native file verification, binary and JSON streaming, safer import boundaries, compatibility reporting and additional XLSX metadata handling.
- Preserve very hidden worksheets through native backups and XLSX round trips. The editor’s show menu lists ordinary hidden worksheets.
- Save worksheet zoom independently of the editor session’s temporary scale. Native backups and supported XLSX views retain the setting.
- Toggle row and column headings per worksheet. The editor reclaims the heading space, and native and XLSX backups retain the setting.
- Set tab colors and per-worksheet visibility of gridlines, formulas and numeric zeros. Native backups and the supported XLSX worksheet views preserve these settings. [Worksheet API](docs/api.md#atomic-transactions-and-events).
- Save worksheet print layouts, download standalone browser print layouts, and round-trip the supported XLSX print settings. [Print API and limitations](docs/api.md#print-and-pdf).
- Print worksheets in black and white while preserving their on-screen colors and conditional formatting.
- Add worksheet validation with warning and rejection policies, plus conditional formatting in the grid. Native backups preserve both rule collections. Add bounded inspection and revision-aware mutation APIs.
- Improve Worker recovery, transaction fault handling, cancellation, browser support and keyboard navigation; add installed-package React, Vue, Vite and esbuild integration fixtures.
- From the worksheet grid, Tab and Shift+Tab follow the page focus order. During a cell edit, they still save and move to the next or previous cell. [Keyboard verification](docs/verification.md#keyboard-focus-through-the-worksheet-grid-2026-12-20).
- Add row-batched snapshot reads and Node JSON reading examples. Batch size bounds the returned matrix, not the complete source file, formula cache or process memory.

### Upgrade boundaries

- The Vue adapter now requires Vue 3.5.42 or later in the 3.x line; upgrade older Vue hosts before installing this candidate. Core now uses Zod 4.6.6.
- This is a preview API and behavior can change before a stable release. Review the [API guide](docs/api.md), [storage version policy](docs/adr/0001-native-format-versions.md) and compatibility reports before upgrading.
- Native schema 3 remains the rule-free interchange format. The candidate reads and writes schema 4 for validation rules, schema 5 for conditional formatting and schema 6 for named ranges. Pre-0.1.1 persisted engine layouts remain unsupported. Retain a verified independent backup so the previous application can restore it if you roll back. [Upgrade and rollback policy](docs/adr/0001-native-format-versions.md).
- `scanCells` cursors issued by 0.1.1 expire on upgrade. Start a new scan without the old cursor. [API changes since 0.1.1](docs/candidate-packaging.md#package-api-comparison-with-011-2026-12-03).
- To upgrade an existing workbook to schema 6 while preserving rollback, publish a guarded copy and retain the original workbook and its history. [Worked migration from 0.1.1](docs/api-compatibility.md#worked-migration-from-011).
- Published 0.1.1 rejects schema-3 JSON and OSB3 backups that include print settings, a very hidden sheet, a tab color, a saved zoom or a nondefault row and column heading, gridline, formula or zero-value view. For an otherwise schema-3 workbook, clear these settings in the candidate and export fresh backups for the old reader. Keep the original backup to retain the settings. [Historical workbook gate](docs/candidate-packaging.md#historical-workbook-gate-2026-12-04).
- Strict cross-device performance, independent spreadsheet compatibility, native IME and assistive-technology gates remain open; local passing tests are not a v1 or industry-leading certification.

## 0.1.1 — 2026-10-08

- Replace editor workbooks with asynchronous Worker/IndexedDB block storage and bounded caches; persist revisions, undo/redo and multi-tab writer coordination.
- Add Performance Lab with deterministic mixed data, configurable storage budgets, cancellation, full recovery verification and capacity bracketing.
- Stream JSON/table exports, stage structural edits/replacements and sort through disk merge passes. Migrate plugins, wrappers, examples and browser benchmarks to async I/O.
- Remove the 200,000 total-cell cap. This breaks synchronous workbook APIs and does not migrate old persisted formats.

## 0.1.0 — Development preview

### Added

- Headless workbook model, command validation, atomic transactions and undo/redo.
- Formula parser and evaluator with reference transforms and resource limits.
- Canvas grid, DOM editor, keyboard and clipboard interactions, frozen panes and zoom.
- SheetJS adapters, Worker imports, compatibility diagnostics and XLSX export.
- LaTeX, Markdown, HTML, CSV, TSV and native JSON workflows.
- Plugin SDK, React/Vue wrappers, schemas and consumer build checks.
- English documentation, OpenSheet branding and four interactive demo scenes.
- GitHub Pages deployment workflow.

### Changed

- Scoped packages now use `@opensheetjs/*`. The main package remains `opensheet` and its stylesheet remains `opensheet/style.css`.

The ten packages are published to npm as version 0.1.0. The API and supported behavior may change before v1.0.
