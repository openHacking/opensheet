# Data, commands and consistency

> Design notes, not a claim of implemented functionality. See [implementation status](implementation-status.md) and the [current API](api.md) for supported behavior.

## Model and identity

A WorkbookFile is serializable, validated data, without DOM nodes, functions, plugin instances, credentials or network objects. Runtime indexes use typed arrays and sequence/interval trees; native JSON uses homogeneous page columns, axis runs and sparse metadata objects. Model schema, command protocol and package versions are distinct.

Rows and columns have stable sheet-local uint32 IDs and independently ordered positions. A1 addresses map to current positions; numeric ranges use zero-based, exclusive ends. Sparse storage retains nonempty cells and supported metadata. Blank, empty string, zero and false are distinct. Numbers must be finite; long identifiers and unsafe integers should be text. Spreadsheet dates preserve date-system semantics rather than silently becoming UTC timestamps.

Formula text is separate from derived calculation results. Imported cached results have provenance and expire after edits. Viewport and transient selection belong to UI session state rather than the business snapshot. Snapshot reads are defensive or frozen; internal mutation is prohibited.

## Commands and transactions

All mutations enter through validated commands. A transaction stages commands against one starting state, validates invariants, then atomically commits one revision, one history entry and one event. Asynchronous callbacks receive an isolated transaction facade; nested transactions and concurrent writes through the outer facade are rejected. Failure must preserve the previous workbook, even if an inner error is caught.

An envelope may provide workbookId, commandId, baseRevision and protocolVersion. Current retry deduplication is instance-local; durable idempotency and remote authorization are host responsibilities. Unknown command types and incompatible schemas must fail explicitly.

The intended processing boundary is syntax validation, resource budgeting, host authorization where applicable, revision checks, staged model changes, invariant validation, commit, history and notifications. Listener failures do not reverse a completed transaction.

## References and structural changes

A1 ranges are case-insensitive. Stable identities do not imply complete Excel structural semantics. Merge rejects overlapping ranges and covered nonempty values unless discarding is explicit and undoable. Edits cutting through merged ranges fail. Formula references must be transformed consistently with structural changes; unsafe rewrites must block the edit.

Row and column edits preserve the original worksheet binding of cell references. After a cross-sheet copy, a local reference uses the destination sheet and an explicit qualifier continues to identify its named sheet. Relative coordinates move with the copy. [Verification](verification.md#local-cell-references-after-structural-edits-2026-12-05).

Sorting moves data/styles with copy-relative formulas while row IDs and heights stay fixed. Sorting includes all selected rows, including manually hidden and filtered-out rows; manual hidden flags and heights remain attached to row identities, not moved records; filter visibility is recomputed from the resulting cell values. Any intersecting merged range is rejected before staging. Formula sort keys are evaluated against the complete pre-sort command stage (including earlier edits in the same transaction), then held fixed during output movement. Multi-column sorting compares 1–64 distinct columns in priority order, each with an independent direction; all-key ties retain original row order. Blanks stay last; nonblank keys use a deterministic number/text/logical/error ordering with stable equal keys. Computation-limit failures abort atomically. See [formula sort design](formula-sort-design.md) for budgets and remaining acceptance. Filters are visibility projections, not data deletion. Typed filters combine up to 64 conditions with all/any matching and an explicit header prefix; the legacy formatted-text search remains supported. Column edits shift or remove conditions, and history/reopen recompute visibility from restored data. Deleting reference endpoints can conservatively yield #REF!.

## History, events and errors

Current history stores persistent block-level deltas and retains at most 100 transactions or an estimated 32 MiB. Oversized mutations fail atomically. New edits clear redo history. Undo/redo creates new revisions; calculation caches do not become separate business history entries.

The current event contract is documented in [API](api.md). Commit events are not complete network replication records. Standard error codes include INVALID_ARGUMENT, INVALID_RANGE, READ_ONLY, LIMIT_EXCEEDED, UNSUPPORTED_FEATURE, REVISION_CONFLICT, PLUGIN_CONFLICT and DISPOSED. Dispose is idempotent and invalidates old handles.

## Persistence and migration

IndexedDB holds the editor source of truth. Native JSON encodes occupied 64 × 32 physical-ID pages, homogeneous value columns, numeric style references, sparse ID-keyed metadata and fixed axis runs. Schema 4 adds worksheet validation rules, and schema 5 adds conditional formatting. OSB4 and OSB5 use the corresponding metadata schemas. The schema-3 `WorkbookFile` object remains available for rule-free data. See [format](storage-format.md). The default database is `opensheet`. An unversioned directory head with the current layout gains its marker on the next successful publication. Pre-0.1.1 persisted-engine layouts remain unsupported. Remote durability requires an explicit host acknowledgement before showing a saved state.
