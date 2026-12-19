# Workbook command reference

The `0.2.0-dev.0` candidate accepts the commands below through `Workbook.execute()` and a scoped `Workbook.transaction()`. See the [generated command schema](../schemas/commands.schema.json) for payload shapes and the [API manifest](../api-manifest.json) for the command inventory. The command envelope uses `protocolVersion: 1`. Native workbook schema versions have a separate [version policy](adr/0001-native-format-versions.md).

## Publication, undo and errors

`execute()` resolves to a commit after the Worker acknowledges the published revision. Commands in one transaction share one atomic publication and undo entry. Validation or cancellation that stops publication preserves the prior revision and its history. Successful writes invalidate redo and are subject to the 100-step history limit and 32 MiB undo budget. A standalone `execute()` that returns `undefined` publishes no revision and leaves history intact. The tables identify the declared no-op cases. Other commands can commit even if the visible result is unchanged.

Send an envelope with `baseRevision` when a write depends on an earlier read. Batch commands in a transaction without individual envelopes. Range coordinates and positional indexes are zero-based. Range ends are exclusive. Commands are evaluated against the state staged by earlier commands in the transaction. Cell reads through the scoped API still describe the committed revision. [Transactions and events](api.md#atomic-transactions-and-events).

Use `OpenSheetError.code` to handle OpenSheet errors. Read the message for diagnostic detail. These errors apply across command families. The tables show additional checks specific to each command. See the [SDK error code reference](errors.md) for recovery beyond command execution.

| Code | When to expect it |
| --- | --- |
| `UNSUPPORTED_FEATURE` | The command type is unknown or the operation cannot preserve a supported contract. |
| `INVALID_ARGUMENT` | The payload fails schema validation, an envelope is invalid, a cached command ID is reused with a changed envelope, or a referenced sheet no longer exists. |
| `INVALID_RANGE` | A rectangle or positional index is out of bounds or violates a geometric constraint. |
| `REVISION_CONFLICT` | The required revision or a cell precondition changed, or a validation approval has expired. |
| `READ_ONLY`, `BUSY`, `DISPOSED` | The instance cannot write, an incompatible operation is pending, or the instance or transaction scope has expired. |
| `LIMIT_EXCEEDED`, `STORAGE_BUDGET` | A command exceeds a working-set or history limit, or the workbook exceeds its configured storage budget. Browser quota is separate and can report `QuotaExceededError`. |
| `VALIDATION_REJECTED`, `VALIDATION_WARNING` | Staged data violates a hard rule or needs approval. Neither result publishes the staged edit. Use an available warning token to confirm the reviewed operation at its captured revision. |
| `ABORTED` | An abort signal stopped an operation before publication. A command that has already committed may still resolve successfully. |
| `WORKER_FAILED`, `WORKER_TIMEOUT`, `SYNC_UNAVAILABLE` | The active session can no longer reliably report or coordinate saved state. Reopen and inspect the saved revision before repeating an operation with an uncertain result. |

## Cells

| Command | Change and validation |
| --- | --- |
| `core.cells.set` | Writes inputs at the given positions while preserving direct formatting and annotations. Covered merge cells give `INVALID_RANGE`; the merge anchor is writable. All identity and optional original-input checks in the command use its starting staged state. A failed check gives `REVISION_CONFLICT`. If the same position appears twice and both checks pass, the last input wins. |
| `core.cells.annotation` | Sets a supplied note or link over the rectangle. Omitted fields stay unchanged and `null` clears a field. At least one field is required. A merged cell can be annotated through its anchor without including its covered cells. A range that includes covered cells gives `INVALID_RANGE`. |
| `core.cells.style` | Merges the given direct style into the range. An explicit number format replaces the legacy per-cell override. A range that cuts through a merge gives `INVALID_RANGE`. |
| `core.cells.clearFormats` | Removes direct styles and legacy number formats while preserving inputs, annotations and conditional rules. A range that cuts through a merge gives `INVALID_RANGE`. A range with no direct formats produces no commit. |
| `core.cells.clear` | Clears inputs and formula caches. `all: true` also clears the cell records, including their styles and annotations. A range that cuts through a merge gives `INVALID_RANGE`. |
| `core.cells.replace` | Replaces literal substrings in text inputs across the sheet or a supplied rectangle. Matching is case-sensitive by default. Set `caseSensitive: false` to ignore case with locale-independent lowercasing and `wholeCell: true` to match complete strings. Formula expressions and other input types stay unchanged. Text exceeding the cell limit gives `LIMIT_EXCEEDED`. A scan that changes no text produces no commit. |
| `core.cells.merge` | Adds a merge and keeps the top-left input. Existing merges may touch its edges. Overlap gives `INVALID_RANGE`. Discarding a covered nonblank input requires `discardCoveredValues: true` or the command gives `INVALID_ARGUMENT`. Adding more than 10,000 merges to one sheet gives `LIMIT_EXCEEDED`. |
| `core.cells.unmerge` | Removes all merges intersecting the requested rectangle. It leaves stored inputs as they were immediately before unmerging. Undoing the original merge is the history operation that can restore covered inputs discarded by that merge. |
| `core.cells.copy` | Copies inputs, direct formats and annotations. Source and target must have equal dimensions and avoid merged cells or the command gives `INVALID_RANGE`. Overlapping copies read the original staged source. An absent source record removes its destination record. Relative formulas shift. |
| `core.cells.copySpecial` | Copies the selected values, formulas or direct formats from the staged source between equal rectangles. Source or destination merge intersections and unequal dimensions give `INVALID_RANGE`. The target is limited to 200,000 cells and the operation has a 32 MiB serialized working estimate. |
| `core.cells.paste` | Applies one or more explicit cell patches. Each patch must supply input, style, note or link. Omitted fields are preserved, and `null` notes or links clear those fields. A target in a merged range gives `INVALID_RANGE`. |
| `core.cells.pasteTile` | Repeats a row-major tile into a range. The tile and destination dimensions must align or the command gives `INVALID_ARGUMENT`. A `null` tile slot preserves its destination. New merges must be in bounds and disjoint, with a paste cell in every slot and blank inputs in covered slots. Overwriting any part of an existing merge gives `INVALID_RANGE`. The 200,000-cell and expanded payload limits apply. An all-null tile keeps the revision and undo/redo history. |
| `core.cells.fillSeries` | Replaces inputs with a finite numeric progression or an integer month or year progression in the workbook date system. Direct styles and annotations stay unchanged. Overflow or a calendar step outside the supported dates gives `INVALID_ARGUMENT`. Any merge intersection gives `INVALID_RANGE`, and the 200,000-cell limit applies. |
| `core.cells.fillDown` | Repeats the first row or first `sourceSize` rows downward. See the common fill rules below. |
| `core.cells.fillUp` | Repeats the last row or last `sourceSize` rows upward. See the common fill rules below. |
| `core.cells.fillRight` | Repeats the first column or first `sourceSize` columns rightward. See the common fill rules below. |
| `core.cells.fillLeft` | Repeats the last column or last `sourceSize` columns leftward. See the common fill rules below. |

Directional fill keeps the source stripe intact, copies inputs, direct styles and annotations, and adjusts relative formulas. A source larger than the range or a merge intersection gives `INVALID_RANGE`. Passing `sourceSize` applies a 200,000-cell limit to the whole range. A fill with no destination or no changes produces no commit. [Copy, paste and fill examples](api.md#selective-copy-and-atomic-paste).

## Rows and columns

| Command | Change and validation |
| --- | --- |
| `core.axis.insert` | Inserts rows or columns at the given position, including at the end. Raw commands require the next contiguous physical IDs and reject invalid IDs with `INVALID_ARGUMENT`. Prefer the worksheet helpers to allocate them. Inserting through a merge gives `INVALID_RANGE`; exceeding the sheet dimensions gives `LIMIT_EXCEEDED`. |
| `core.axis.delete` | Deletes a contiguous run and updates references and worksheet metadata. Invalid positions or cutting through a merge give `INVALID_RANGE`. Removing the entire axis gives `LIMIT_EXCEEDED`. |
| `core.axis.resize` | Sets the size of a contiguous run to 20–2,000 pixels and preserves hidden flags. An invalid span gives `INVALID_RANGE`. |
| `core.axis.visibility` | Changes hidden flags in a contiguous run and preserves sizes. An invalid span gives `INVALID_RANGE`. An unchanged standalone command produces no commit. |
| `core.axis.visibilityAll` | Changes hidden flags on the whole current axis, with its extent resolved when the Worker applies the command. An unchanged standalone command produces no commit. |
| `core.axis.meta` | Sets any supplied size and hidden flag for one row or column. An unknown index gives `INVALID_RANGE`. |

## Worksheets

| Command | Change and validation |
| --- | --- |
| `core.sheet.add` | Appends a sheet. Its ID and case-insensitive name must be unique or the command gives `INVALID_ARGUMENT`. Initial cells use physical IDs and are subject to the command working-set limits. Prefer `addSheet()` for an empty sheet. |
| `core.sheet.remove` | Removes the sheet and updates references. Removing the last visible sheet gives `INVALID_ARGUMENT`. |
| `core.sheet.move` | Sets the sheet's final position in the order, counting hidden sheets. An invalid position gives `INVALID_RANGE`. Moving it to its own position produces no commit. |
| `core.sheet.visibility` | Sets worksheet visibility with `{ sheetId, hidden }`. Use `false` to show, `true` to hide, or `'veryHidden'` to omit the sheet from the tab menu’s show list. Hiding the last visible sheet gives `INVALID_ARGUMENT`. An unchanged state produces no commit. |
| `core.sheet.tabColor` | Sets a worksheet tab accent using `{ sheetId, color }`. Set `color` to a six-digit RGB hex string or `null` to clear it. An unchanged color produces no commit. |
| `core.sheet.gridLines` | Sets screen gridline visibility using `{ sheetId, visible }`. The default is visible. An unchanged setting produces no commit. |
| `core.sheet.viewZoom` | Saves a worksheet zoom using `{ sheetId, percent }`. Use a whole percentage from 50 to 200 or `null` to clear it. An unchanged setting produces no commit. |
| `core.sheet.headers` | Sets visibility of row and column headings in the worksheet view using `{ sheetId, visible }`. Headings are visible by default. An unchanged setting produces no commit. |
| `core.sheet.zeroView` | Sets numeric zero visibility in the worksheet view using `{ sheetId, visible }`. Zeros are visible by default. An unchanged setting produces no commit. |
| `core.sheet.formulaView` | Sets formula display in the worksheet view using `{ sheetId, visible }`. The default displays calculated results. An unchanged setting produces no commit. |
| `core.sheet.printSettings` | Replaces one worksheet's print settings. Use `settings: null` to clear them. Title spans and page breaks require a print area and valid boundaries. Equivalent settings produce no commit. |
| `core.sheet.rename` | Changes the sheet name and updates references. A case-insensitive name collision gives `INVALID_ARGUMENT`. |
| `core.sheet.freeze` | Sets the number of frozen rows and columns. Counts beyond the sheet dimensions give `INVALID_RANGE`. |
| `core.sheet.filter` | Replaces the sheet filter or clears it with `null`. Invalid range, key column or header geometry gives `INVALID_RANGE`. The published revision includes derived visibility. |
| `core.sheet.validation` | Replaces validation rules for the sheet. Duplicate identities, invalid ranges or invalid formulas give `INVALID_ARGUMENT`. Metadata budgets apply, and staged values can trigger rejection or warning approval. |
| `core.sheet.conditionalFormats` | Replaces the sheet's conditional rules. Duplicate identities, invalid ranges, invalid formulas and empty styles give `INVALID_ARGUMENT`. Rule and text budgets apply. |
| `core.sheet.sort` | Reorders the selected row payloads by one or more keys, keeping original order on ties and shifting relative formula references. Keys must be distinct and inside the range. Invalid key sets give `INVALID_ARGUMENT`. Keys outside the range or a merge intersection give `INVALID_RANGE`. The scratch and working-set budgets apply. |

## Workbook names

| Command | Change and validation |
| --- | --- |
| `core.workbook.namedRanges` | Replaces the full named-range table. IDs and case-insensitive names within each scope must be unique. Each scope and non-null target must refer to a valid sheet and bounds or the command gives `INVALID_ARGUMENT`. Named-range metadata has a separate work budget. |
| `core.workbook.renameNamedRange` | Renames the entry by ID and rewrites references in formulas and rules where binding changes. An unknown ID or invalid new name in that scope gives `INVALID_ARGUMENT`. Renaming to the exact existing name produces no commit. |
| `core.workbook.removeNamedRange` | Removes an entry by ID and rewrites references bound to it as `#REF!`. An unknown ID gives `INVALID_ARGUMENT`. |

Named-range edits and their formula and rule rewrites share the command's atomic publication and undo entry. See [named-range semantics](named-range-design.md).
