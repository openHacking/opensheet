# XLSX compatibility

This contract covers the pinned SheetJS reader and OpenSheet's XLSX byte writer. The playground imports through `fromSheetJSWithRules`, with raw package parts and cell stubs available, and exports through `writeXlsx`. Direct callers of `fromSheetJS` get the values-only rules profile. Calls without raw parts have access only to the declarations exposed in the SheetJS object. [API and mapping details](04-sheetjs-and-formats.md).

The matrix describes the supported fields and the cases exercised by the corpus. A single workbook can preserve one property and report a loss on another. [Indexed corpus and independent readback](../tests/fixtures/interop/README.md).

| Feature | XLSX import | XLSX byte export |
| --- | --- | --- |
| Text, finite numbers, Boolean values and ordinary blanks | Exact for supported scalar values the reader delivers. Verified raw parts recover some supplementary Unicode and literal XML entities. Reported OOXML escape cases have their own rules. | Exact for supported values within the writer limits. Literal entity text uses shared strings. Literal empty text and selected escapes or control characters can be approximate. Text over 32,767 UTF-16 units is blocked. |
| Spreadsheet errors | Exact for supported spreadsheet error codes. | Exact for codes supported by the writer. OpenSheet-specific error codes can be replaced by `#VALUE!` with an approximation warning. |
| Date system and serials | Exact for verified 1900/1904 epochs and ordinary stored serials in the sampled profile. Date text display depends on the number-format profile. | Preserves the epoch and supported serials. Other editors can change precision, formatting and date display on save. |
| Formulas | Supported expressions are imported and recalculated. Detected lookup and `COUNT` reference differences are reported alongside unsupported functions, structured references and external workbook references. | Supported expressions are serialized. Reported approximations include lookup semantics, `COUNT` reference coercion and long formulas. Recalculation depends on the reader. |
| Defined names | Exposed names are dropped. A bounded formula scan locates some references to those names. | Defined names are outside the native interchange profile. Prior import warnings remain visible when retained with the workbook. |
| Sheet names, merges, row and column metadata | Supported names, merges, row heights and hidden rows/columns are preserved. Column widths are font-dependent approximations. | Supported names, merges and hidden dimensions are preserved. Unsafe sheet names block export. Widths are approximate and zero row heights are dropped. |
| Notes and hyperlinks | Supported note text and approved links are preserved. Some raw Unicode hyperlink targets can be restored after relationship verification. | Supported note and link targets are written. Tooltip and blank hyperlink cases have reported loss or approximation rules. |
| Frozen panes and worksheet selection | Verified unscrolled freezes are preserved. Split panes, unsupported views and detected selection settings are dropped. | Supported freezes are written. Unsupported pane mappings are dropped. |
| Number formats and cell styles | Supported explicit formats and direct visual fields are preserved. Named styles, theme colors, tints, indexed colors and border substitutions are approximate. Unmapped fields and unsupported default or axis overrides are dropped when detected. | Supported explicit formats and visual fields are written as direct XLSX formatting. Unrepresentable style properties and skipped archive patches are reported. |
| Worksheet protection | Detected editing restrictions are dropped. | Worksheet protection is outside the native export profile. |
| Validation and conditional formatting | Verified rules in the supported profile are preserved or approximated. Unsupported targets, rule types and ambiguous sources are dropped. | Supported native rules are written. Unsupported rules and known reader differences are reported, including conditional stop flags and validation matching. |
| Structured tables, worksheet filters and sort settings | Verified worksheet ranges with supported literal and numeric predicates become native filters with an approximation warning. Unsupported groups, recognized table package parts and sort settings are dropped. Cell content and supported row metadata still import. | Supported native filters are written with the calculated visibility stored as hidden-row flags. The report warns about matching and visibility differences. Unmapped or skipped filters are dropped. Table definitions and sort settings are outside the native export profile. |
| Charts, media and other workbook parts | Recognized chart and media package parts are reported as dropped. Unrecognized declarations, unavailable parts and other parts outside the inspections are uninspected. | The writer serializes the native workbook model and supported XLSX patches. |

## Reading the report

- `preserved` records a supported mapping. Exact totals count the preserved occurrences of the current conversion.
- `approximated` records a representation or semantic difference, or an inspection limit that leaves some properties uncertain.
- `dropped` records a detected feature omitted by conversion.
- `blocked` records a condition that prevents the requested conversion. Invalid input or inspection budgets can also raise a validation or limit error.
- A clean report covers the available parsed fields and inspected raw parts. Uninspected features can remain outside the issue list.

The playground shows a compatibility review before replacing a workbook or downloading an export when conversion reports warnings. Issues can include a sheet ID and the first affected cell, depending on the scope. Table, chart and media counts describe package parts and can include orphaned parts. Filters and sort reports count verified worksheet declarations and name the sheet when the part can be bound to it. Sort settings inside table parts are covered by the table-part loss.

The report retains at most 200 issue groups. Repeated occurrences in a group increase its count. Blocked groups take precedence when possible. Summary counts include omitted occurrences, and the preview identifies when detail was truncated. XLSX export carries retained import losses forward with the original workbook's report, even after the source artifact has been converted. [Report aggregation](../packages/adapter-sheetjs/src/report.ts).

Strict conversion rejects detected approximations, drops and blocks with an `UNSUPPORTED_FEATURE` error and its report. An invalid input can fail earlier. Strict acceptance means the checks on that conversion path found no such issue. XLSX byte export also refuses some blocked operations in report mode, such as writing an over-limit text cell. [Report and strict-mode examples](../tests/independent-interop.test.ts).
