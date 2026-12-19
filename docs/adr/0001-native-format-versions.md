# ADR 0001: Separate native file and engine storage versions

Status: accepted on 2026-10-30. Guarded copy and explicit schema-6 upgrade verified on 2026-12-04.

## Problem

A validation rule changes workbook meaning: an older reader must not silently drop it and allow invalid edits. The public JSON file, binary container and IndexedDB engine currently share some data but do not have the same version boundary. Treating them as interchangeable would make upgrades and rollback unsafe.

## Current contract

| Layer | Current identifier | Reader behavior | Compatibility scope |
| --- | --- | --- | --- |
| Native JSON | Schema 3 for rule-free workbooks, schema 4 with validation, schema 5 with conditional formatting, schema 6 with named ranges | Editor import, file reading and verification accept 3–6. | Schemas 5 and 6 carry both rule collections on every worksheet |
| Native binary | `OSB` signature and container byte `3`, `4`, `5` or `6` | Editor import and standalone readers accept OSB3–6. | Each container carries the corresponding metadata schema and uses OSP3 cell pages |
| IndexedDB physical database | IndexedDB database version 1 and four object stores | Browser opens the existing database without a format migration | This version describes object stores, not workbook semantics |
| Persisted engine head | Version 1 uses schema-3 metadata. Version 2 adds validation metadata in schema 4. Version 3 adds conditional formatting metadata in schema 5. Version 4 adds named ranges in schema 6. | Accepts versions 1 through 4 and the existing unversioned directory layout | A head retains its highest engine version, including after rules or names are removed |

Schema 3 rejects unknown native fields, including nested styles, axis metadata, freeze settings and cached scalars. The explicitly open `extensions` namespace is not an enforcement boundary; an older reader can ignore its contents.

The current reader recognizes optional worksheet presentation fields in schemas 3–6. These include `printSettings`, `tabColor`, `showGridLines`, `showFormulas` `showZeros`, `showRowColHeaders`, `zoomScale` and `veryHidden`. They use the same strict worksheet metadata and history validation. The binary framing and engine directory are unchanged. Published 0.1.1 rejects schema-3 JSON and OSB3 backups containing any of these fields. For a workbook that otherwise uses schema 3, clear the settings in the candidate and export fresh backups to import its cell data in the old reader. Keep the original backup to retain the worksheet settings. [Installed historical reader verification](../candidate-packaging.md#historical-workbook-gate-2026-12-04).

Recognizable versions outside the relevant reader's support return `UNSUPPORTED_VERSION`. The legacy object validator accepts schema 3. Unsupported metadata-container pairings and malformed data fail before restoration.

Pre-0.1.1 persisted engine layouts are **unsupported**. Keep a separate backup and use a compatible application to export data in a supported form. Verify unsupported features and conversion loss before replacing the original.

Adding the version marker does not change the directory format or workbook semantics. Existing unversioned directory heads are read without rewriting the head; the next successful atomic head publication adds version 1. A failed publication leaves the original head in place. Older applications that ignore this new field cannot be relied upon to reject future engine versions, so this marker alone does not guarantee safe downgrade.

The current reader also rejects unknown head and top-level stored-metadata fields before recovery or cleanup. This prevents unrecognized mandatory semantics or references from being silently treated as ordinary version-1 data. It does not make earlier released readers safe for downgrade, and it does not replace a future engine-format version bump.

Opening also checks each distinct revision referenced by undo or redo before reclamation. It validates the metadata envelope, schema marker, sheet identities, compressed axis intervals and membership of axis metadata. Freeze, filter and merge limits use the validated dimensions. The check works on axis runs and defers expanding their identities until the revision is restored. It does not decode every historical cell page.

Before undo or redo publishes a new head, the engine validates the pages that operation brings into the workbook. It reads each page and its size ledger together and checks the decoded page, its cell identities and its directory entry against the target metadata. A failed check preserves the published head and both history branches.

`Workbook.verifyHistory()` audits the saved revision and both history branches, including unchanged pages when historical sheet metadata changes. `Workbook.verifyMigrationBackup(blob)` verifies a separately saved native backup against the same saved revision within that audit. Both preflight methods require a stable head. The native backup holds the current revision, so rollback of historical data still requires retaining the source workbook. A migration must stage converted records, check the verified revision and publish atomically.

`destination.importMigrationBackup(source, blob)` implements guarded publication for OSB3–6. The destination Worker verifies the source snapshot, including any rules, and history, then writes the destination head only if the source head still matches in that transaction. The two workbooks have distinct IDs in the same browser database. The successful import starts fresh history in the destination, and the original remains available with its undo and redo branches. The `upgradeToNamedRanges` option publishes the destination with engine format 4 and schema-6 metadata in the same transaction. The preflight rejects cell and rule expressions whose meaning would change when the name grammar is enabled.

## Rules for future changes

1. A semantic addition such as validation rules must have an explicit file-schema version and a reader that either preserves and enforces its semantics or rejects it. Hiding mandatory semantics in generic extensions is insufficient because older readers may ignore them.
2. Container framing and engine storage must be versioned independently of the WorkbookFile schema and IndexedDB object-store version. Never infer a supported version solely from a field name.
3. Before offering an upgrade, create and verify a separate backup. Stage converted records under new identities; validate all supported features and resource limits. Publish the new head only after the complete result is durable. A crash, cancellation or quota error before publication must leave the old head readable.
4. Rollback and downgrade must be explicit. Preserve the original backup and report features that cannot be represented; do not claim lossless downgrade without a feature-indexed independent verification corpus.
5. Unsupported or partially upgraded data must remain untouched and produce an actionable error. Do not automatically create a replacement workbook or reclaim unreferenced-looking records when a head is missing.

## Implementation status

Streaming JSON writes schema 4 and the playground Save action writes binary OSB4 when the saved revision has validation rules alone. Import stages pages and validates rule definitions and hard rejections before publishing. Warning values in a saved snapshot are restored and later edits use the normal warning policy. Older readers reject the new schema or binary container version. Legacy object exports reject active rules. Wider historical compatibility and physical interruption testing remain open.

Local engine format 3 permits conditional formatting in stored metadata schema 5 and continues to read schema-3 and schema-4 history records. Clearing rules, undoing or replacing a workbook retains the engine version gate because the existing store can contain newer records. The engine validates conditional rules before adopting stored metadata. Native JSON schema 5 and binary OSB5 carry conditional formatting and validation rules across workbooks. Legacy schema-3 object exports require a rule-free workbook.

The guarded internal importer also compares a candidate's metadata and pages with a separately verified schema-3 backup. Its rule-free path rejects active rules, and its explicit retain-rules mode requires the candidate to pass validation before committing.

The internal schema-5 downgrade helper rejects lossy conversion to schema 4. Public native import publishes only after page and rule validation finish.

Named-range snapshots use schema 6 for mandatory scoped definitions alongside worksheet rules. OSB6 carries the same metadata and the existing OSP3 pages. Imports and name edits publish definitions and pages under engine format 4. The staged JSON downgrade rejects a file containing definitions. [Named-range file formats](../named-range-design.md#osb6-snapshots).

For a rollback that retains history, take a native backup in the original release and keep the original IndexedDB workbook. In the candidate, open the original as the source and use `destination.importMigrationBackup(source, backup, { upgradeToNamedRanges: true })` to publish a schema-6 destination. If you roll back, reopen the retained source using its original release and workbook ID. The destination starts its own history. The 0.1.1 reader rejects the tested schema-6 JSON and OSB6 exports. Rollback of an IndexedDB workbook that uses newer features requires the retained original. [Published-package verification and interruption test](../verification.md#guarded-upgrade-to-named-ranges-2026-12-04).
