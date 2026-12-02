# Named-range integration boundary

The rectangle model supports formula binding against a detached metadata revision. Read-only JSON access uses it for schema 6. Editable workbooks retain the existing formula and schema contracts. CALC-05 and its COR-02 dependency remain open.

The prototype identifies a name and its optional worksheet scope with stable IDs. Its target is either a half-open rectangle on a stable sheet ID or a broken target. ASCII names are case-insensitive within a scope; a sheet-local name shadows a workbook name of the same spelling, even if the local target is broken. Duplicate IDs and duplicate names within one scope are rejected. Names that conflict with the current parser's A1 tokenization, booleans, or the reserved single letters `R` and `C` are rejected. This is a deliberately narrow provisional syntax, not an Excel compatibility claim.

An axis insertion at or before a target shifts it, an insertion inside expands it, and an insertion at its end leaves it unchanged. Deletion shrinks the covered membership; removing every member leaves a broken target rather than silently rebinding the name. Removing a worksheet removes names scoped to that sheet and breaks surviving names whose target was on it. A sheet rename does not alter targets because they use IDs. Unit tests compare 2,000 seeded transformations with an independent membership model; Chromium, Firefox and WebKit Workers exercise 8,192 definitions and lookup/transform isolation. These tests do not exercise persisted workbooks or formulas.

The model limits a collection to 8,192 names and one million UTF-16 units of name text. The original validation and transformation are synchronous. Reusing the rectangle schema reduced local Node timings substantially; the measurements and their limits are in [performance](performance.md). Internal staged variants check cancellation and yield between groups of entries; they return a detached result only after full validation. Their caller must keep the input and sheet metadata stable until the operation settles. They do not themselves acquire a revision, enforce immutability or publish changes. These prototypes are not yet suitable for an interactive publication path without integration and end-to-end measurement. Limits are provisional, not established product budgets.

## Formula binding

`parseNamedFormula` preserves the name and optional worksheet qualifier through printing and ordinary A1 reference transforms. The scope lookup is case-insensitive. An unqualified name resolves the current sheet's definition first and then the workbook definition. A qualified name resolves only within the specified worksheet scope. Missing definitions produce `#NAME?`, and a broken target or missing qualifier sheet produces `#REF!`. A single-cell name behaves like a scalar reference. A rectangle is accepted by functions that take ranges, while applying scalar arithmetic to it produces `#VALUE!`.

The binder resolves stable sheet IDs against the names and dimensions in a detached metadata revision. Both calculators evaluate bound targets through their regular reference paths, preserving cycle and work-budget checks. The Worker also indexes the projected value range of conditional aggregates. Replacing a named-range revision requires a new binder and calculation cache. Validation formulas offset ordinary relative references before binding names, keeping named targets fixed. Unit and real browser Worker cases cover local shadowing, quoted scope names, broken targets, reference cycles and recalculation after edits to cross-sheet and projected cells.

Commands, name rename/delete behavior, workbook copy/sort and structural integration, file import/export, UI and durable undo/reopen remain open. Formula-defined names, Unicode names, external references and multi-area ranges are outside the rectangle model. Persistence requires explicit versioning and a verified upgrade and rollback path under [ADR 0001](adr/0001-native-format-versions.md).

## Schema 6 JSON preflight

The preview schema reserves version 6 for the schema-5 worksheet collections plus a required top-level `namedRanges` array. Each entry carries a stable ID, name, scope and rectangle or broken target. Range and scope validation use the saved sheet identities and dimensions. [Preview JSON schema](../schemas/workbook-named-ranges.schema.json).

The staging reader upgrades schemas 3, 4 and 5 into detached schema-6 metadata with an empty name collection. It preserves the source cell pages and supported worksheet rules. For a schema-6 candidate it validates all rule collections and named targets before requesting the first page write. Stage callers own the input and scratch records until the operation settles. Downgrade to 5 requires an empty name collection. A broken target still counts as a definition.

## Read-only schema 6 JSON

`verifyJSON` accepts schemas 3–6 and validates the metadata, page identities and cell payloads. `new FileReader(file)` accepts the same JSON versions after parsing. In schema 6 it uses the saved definitions to calculate cell formulas, including targets on other sheets, with the existing bounded page cache. It preserves the original formula text and holds its own copy of the definitions. Worksheet rules are validated as file metadata. The reader evaluates cell formulas and display values.

`Workbook.importJSON` and native workbook export support schemas 3–5. The manifest lists the read-only and installable JSON versions explicitly. [Verification](verification.md#read-only-named-range-json-2026-12-03).

## OSB6 snapshots

`streamNamedRangeBinary(file, { signal })` converts a materialized schema-6 JSON file to OSB6 using the existing OSP3 cell pages. It validates names and worksheet rules before the first chunk and validates each cell page during conversion. Keep the input stable until iteration finishes and discard a partial output if conversion fails. `BinaryReader.open` validates the metadata and directory, while `verifyBinary` also checks every framed page against the saved sheet axes and styles. Both reject invalid definitions before returning pages.

The editable Worker's import and export use OSB3–5. The OSB6 metadata and container are versioned separately from IndexedDB publication. [Verification](verification.md#named-range-binary-snapshots-2026-12-03).
