# Named-range integration boundary

The rectangle model supports formula binding against a detached metadata revision. Schema-6 JSON, OSB6, and engine version 4 preserve the same named-range definitions.

The prototype identifies a name and its optional worksheet scope with stable IDs. Its target is either a half-open rectangle on a stable sheet ID or a broken target. ASCII names are case-insensitive within a scope; a sheet-local name shadows a workbook name of the same spelling, even if the local target is broken. Duplicate IDs and duplicate names within one scope are rejected. Names that conflict with the current parser's A1 tokenization, booleans, or the reserved single letters `R` and `C` are rejected. This is a deliberately narrow provisional syntax, not an Excel compatibility claim.

An axis insertion at or before a target shifts it, an insertion inside expands it, and an insertion at its end leaves it unchanged. Deletion shrinks the covered membership; removing every member leaves a broken target rather than silently rebinding the name. Removing a worksheet removes names scoped to that sheet and breaks surviving names whose target was on it. A sheet rename does not alter targets because they use IDs. Unit tests compare 2,000 seeded transformations with an independent membership model; Chromium, Firefox and WebKit Workers exercise 8,192 definitions and lookup/transform isolation. These tests do not exercise persisted workbooks or formulas.

The model limits a collection to 8,192 names and one million UTF-16 units of name text. The original validation and transformation are synchronous. Reusing the rectangle schema reduced local Node timings substantially; the measurements and their limits are in [performance](performance.md). Internal staged variants check cancellation and yield between groups of entries; they return a detached result only after full validation. Their caller must keep the input and sheet metadata stable until the operation settles. They do not themselves acquire a revision, enforce immutability or publish changes. These prototypes are not yet suitable for an interactive publication path without integration and end-to-end measurement. Limits are provisional, not established product budgets.

## Formula binding

`parseNamedFormula` preserves the name and optional worksheet qualifier through printing and ordinary A1 reference transforms. The scope lookup is case-insensitive. An unqualified name resolves the current sheet's definition first and then the workbook definition. A qualified name resolves only within the specified worksheet scope. Missing definitions produce `#NAME?`, and a broken target or missing qualifier sheet produces `#REF!`. A single-cell name behaves like a scalar reference. A rectangle is accepted by functions that take ranges, while applying scalar arithmetic to it produces `#VALUE!`.

The binder resolves stable sheet IDs against the names and dimensions in a detached metadata revision. Both calculators evaluate bound targets through their regular reference paths, preserving cycle and work-budget checks. The Worker also indexes the projected value range of conditional aggregates. Replacing a named-range revision requires a new binder and calculation cache. Validation formulas offset ordinary relative references before binding names, keeping named targets fixed. Unit and real browser Worker cases cover local shadowing, quoted scope names, broken targets, reference cycles and recalculation after edits to cross-sheet and projected cells.

Formula-defined names, Unicode names, external references and multi-area ranges are outside the rectangle model. Worksheet rename updates explicit scope qualifiers in cells and native rules.

Native validation and conditional formatting resolve names against the staged metadata revision. Ordinary relative references offset per covered cell, while a named rectangle retains its saved coordinates. Renaming a definition rewrites bound rule expressions. Removing a referenced definition can produce a hard validation failure and leave the workbook at the original revision. For conditional formatting, a broken reference makes the predicate fail to match.

## Schema 6 JSON preflight

The preview schema reserves version 6 for the schema-5 worksheet collections plus a required top-level `namedRanges` array. Each entry carries a stable ID, name, scope and rectangle or broken target. Range and scope validation use the saved sheet identities and dimensions. [Preview JSON schema](../schemas/workbook-named-ranges.schema.json).

The staging reader upgrades schemas 3, 4 and 5 into detached schema-6 metadata with an empty name collection. It preserves the source cell pages and supported worksheet rules. For a schema-6 candidate it validates all rule collections and named targets before requesting the first page write. Stage callers own the input and scratch records until the operation settles. Downgrade to 5 requires an empty name collection and formula syntax with the same meaning in the older dialect. A broken target still counts as a definition.

## Read-only schema 6 JSON

`verifyJSON` accepts schemas 3–6 and validates the metadata, page identities and cell payloads. `new FileReader(file)` accepts the same JSON versions after parsing. In schema 6 it uses the saved definitions to calculate cell formulas, including targets on other sheets, with the existing bounded page cache. It preserves the original formula text and holds its own copy of the definitions. Worksheet rules are validated as file metadata. The reader evaluates cell formulas and display values.

`Workbook.importJSON` restores schema-6 definitions and cell pages. Native export emits schema 6 when the name collection is present. The legacy schema-3 JSON export rejects that metadata. [Verification](verification.md#editable-named-ranges-2026-12-03).

## OSB6 snapshots

`streamNamedRangeBinary(file, { signal })` converts a materialized schema-6 JSON file to OSB6 using the existing OSP3 cell pages. It validates names and worksheet rules before the first chunk and validates each cell page during conversion. Keep the input stable until iteration finishes and discard a partial output if conversion fails. `BinaryReader.open` validates the metadata and directory, while `verifyBinary` also checks every framed page against the saved sheet axes and styles. Both reject invalid definitions before returning pages.

The editable Worker accepts OSB6 and uses it to export named-range workbooks. Engine version 4 marks published IndexedDB metadata and retains that gate while older schema-3–5 history remains readable. [Verification](verification.md#editable-named-ranges-2026-12-03).

## Collection edits

`Workbook.getNamedRanges()` returns a detached copy for the current revision. `Workbook.setNamedRanges(names, { signal })` replaces the collection atomically, including when it is empty. The formula dialect remains enabled for that revision, and undo restores the prior revision and its dialect. Definitions carry stable IDs. Renaming an entry in the replacement collection leaves formula text intact, so an old name resolves by the definitions and scope available in the new collection.

`Workbook.renameNamedRange(id, name, { signal })` updates cell formulas that resolve to that ID in the prior revision. It preserves explicit worksheet qualifiers. The rename fails atomically if an updated reference would resolve to a shadowing definition or an existing reference would switch from a different definition to the renamed one. An unresolved reference using the new spelling can resolve after the rename. `Workbook.removeNamedRange(id, { signal })` replaces references bound to the removed definition with `#REF!`, including when a same-spelling definition is visible. Undo and redo restore the definition and the formula revisions together.

Formula-only copy applies the usual offsets to relative cell references. A copied unqualified name resolves in the destination worksheet, and an explicit qualifier retains its scope.

## Editor dialog

Select a range and open **Named ranges** in the toolbar. Choose **New named range**, enter a name, and choose workbook or current-sheet scope. Existing definitions display their scope and target and offer **Go to range**, **Rename**, and **Delete name**. Read-only workbooks support browsing and navigation. Broken targets and targets on hidden sheets appear in the list with navigation disabled.

Creation uses the selection from when the dialog opened. A workbook or selection change requires reopening the dialog before creating a name, so an intervening structural edit cannot silently change the target. The collection API also supports replacing target geometry.

## XLSX mapping

`fromSheetJSWithRules` and the playground XLSX import carry absolute single-sheet rectangles and standalone `#REF!` targets into schema 6. Names retain workbook or worksheet scope, and import assigns IDs from their source order. Named targets can extend worksheet dimensions past the last populated cell. `writeXlsx` writes explicit absolute A1 references and worksheet scope indices. [Excel names and scope](https://support.microsoft.com/en-us/excel/names-in-formulas), [SheetJS name storage](https://docs.sheetjs.com/docs/csf/features/names/).

The compatibility report counts definitions outside this profile, such as relative references, formulas, external targets and unions. It also reports comments and hidden visibility that cannot be represented in native definitions. If a lost local definition would expose a retained global name, references to the lost definition become `#NAME?`. The legacy `fromSheetJS` and `fromSheetJSWithValidation` paths report name loss. XLSX mapping for named references inside worksheet rules remains part of IO-04.
