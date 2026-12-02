# @opensheetjs/adapter-sheetjs

Part of [OpenSheet](https://github.com/openHacking/opensheet), an embeddable TypeScript spreadsheet.

Version 0.1.1 is a development preview published to npm; this workspace is the unreleased 0.2.0-dev.0 candidate. This package provides ESM and TypeScript declarations. The main browser entry is `opensheet`; scoped packages use `@opensheetjs/*`.

See the [API guide](https://github.com/openHacking/opensheet/blob/main/docs/api.md) and [implementation status](https://github.com/openHacking/opensheet/blob/main/docs/implementation-status.md) for supported behavior. Local setup, builds and tests are documented in [Contributing](https://github.com/openHacking/opensheet/blob/main/CONTRIBUTING.md).

Licensed under [Apache-2.0](LICENSE).
When reading XLSX with SheetJS, enable `bookFiles: true`, `sheetStubs: true` and `cellFormula: true`. `fromSheetJSWithRules(workbook)` retains supported validation and guarded numeric conditional formatting. `fromSheetJSWithValidation(workbook)` imports supported validation rules alone. Load the native file with `book.importJSON(file)` or `app.loadJSON(file)`. The report counts omitted rules. `fromSheetJS(workbook)` provides schema-3 conversion and reports worksheet rules as omitted. Strict conversion rejects losses. [Import scope and evidence](../../docs/04-sheetjs-and-formats.md).

`writeXlsx(await book.toNativeJSON(), XLSX)` writes non-overlapping numeric validation as XLSX decimal rules when the bounds fit Excel's range and 15-digit precision. The rules carry their target, comparison, blank setting and stop or warning alert. The report lists unsupported rules and skipped archive patching. Strict conversion refuses an export with losses.

The same entry points import and export supported date validation using the workbook's 1900 or 1904 date system. Import accepts serial literals and valid constant `DATE(year,month,day)` expressions. Export writes the serial bounds with their fractional time component. [Reader evidence](../../docs/verification.md#xlsx-date-validation-round-trip-2026-12-03).

List imports preserve inline text choices and copy literal values from verified absolute ranges on the same worksheet. XLSX export writes representable short text lists. The report identifies comparison differences, copied source ranges and omitted lists. Strict conversion rejects these compatibility warnings. [List validation evidence](../../docs/verification.md#xlsx-list-validation-import-and-export-2026-12-03).

Text-length validation imports and exports non-overlapping rules with literal integer bounds. OpenSheet counts Unicode code points in text values. The report flags character-count and input-type differences across editors. [Text-length verification](../../docs/verification.md#xlsx-text-length-validation-and-unicode-2026-12-03).

Custom validation round-trips logical constants and comparisons of a same-sheet cell to a numeric literal. The rule preserves its rectangular target, relative or absolute reference components and alerts. The report flags differences in mixed-type comparisons and blank handling. [Custom validation verification](../../docs/verification.md#xlsx-custom-validation-2026-12-03).

The same export writes numeric and text conditional formatting as type-guarded expressions with separate differential styles. Import also recognizes literal numeric `cellIs` comparisons and verified literal text predicates. Reports flag differences in mixed-type and Unicode comparisons and any omitted predicates. LibreOffice can remove stop-if-true on save. Strict mode rejects these compatibility warnings. [Reader evidence](../../docs/verification.md#xlsx-ordinary-and-text-conditional-formatting-2026-12-03).

Formula conditional formatting round-trips a bounded set of same-sheet comparisons, arithmetic, logical tests and aggregates. The adapter preserves operator precedence and reports unsupported predicates and differences in formula evaluation. [Formula verification](../../docs/verification.md#xlsx-formula-conditional-formatting-2026-12-03).

XLSX import and byte export map supported direct font, fill, alignment and uniform thin outlines, including styled blanks. Export retains each cell's number format and discloses omitted fields or skipped patches. Import of styled blanks requires SheetJS stubs. [Style verification](../../docs/verification.md#xlsx-direct-base-style-export-2026-12-03), [border verification](../../docs/verification.md#xlsx-uniform-cell-borders-2026-12-03).

Supported XLSX theme colors, legacy indexed colors and lightness tints in cell and conditional styles are imported as fixed RGB. The compatibility report records the lost palette linkage. [Theme color verification](../../docs/verification.md#xlsx-theme-and-tinted-colors-2026-12-03), [indexed color verification](../../docs/verification.md#xlsx-legacy-indexed-colors-2026-12-03).

Verified named XLSX cell styles are flattened into supported individual cell formatting. The compatibility report records the lost shared style linkage and omitted properties. [Named styles verification](../../docs/verification.md#xlsx-named-cell-styles-2026-12-03).

`fromSheetJSWithRules` and `writeXlsx` map workbook- and worksheet-scoped names for absolute rectangular targets and standalone `#REF!` definitions. The compatibility report identifies skipped definitions and referencing cells. [Named ranges verification](../../docs/verification.md#xlsx-named-range-round-trip-2026-12-03).

XLSX import and export report a potential semantic difference for detected `MATCH` and `VLOOKUP` calls. This conservative warning does not inspect the current lookup data: errors, blanks and wildcard matches can behave differently across applications. Strict conversion rejects the warning. The independent reader cases and their limits are documented in [formula reader findings](../../docs/formula-reader-findings.md). Other lookup functions and syntaxes are not fully audited.

XLSX export writes literal boolean cells. LibreOffice 26.8.2.2 can rewrite those cells as `TRUE()` and `FALSE()` formulas on save while keeping the calculated values. The export report warns about that change to the cell inputs, and strict conversion rejects it. [Independent round trip](../../docs/verification.md#order-workbook-round-trip-in-libreoffice-2026-12-02).
