# ADR 0001: Separate native file and engine storage versions

Status: accepted as a compatibility policy; migration implementation remains open. Date: 2026-10-30.

## Problem

A validation rule changes workbook meaning: an older reader must not silently drop it and allow invalid edits. The public JSON file, binary container and IndexedDB engine currently share some data but do not have the same version boundary. Treating them as interchangeable would make upgrades and rollback unsafe.

## Current contract

| Layer | Current identifier | Reader behavior | Compatibility scope |
| --- | --- | --- | --- |
| Native JSON WorkbookFile | `schemaVersion: 3` | Validates the schema and rejects unknown file fields | Schema 3 only; no automatic migration |
| Native binary | `OSB` signature and container byte `3`; metadata is a schema 3 WorkbookFile | Checks the container and metadata separately | Container 3 with supported metadata only |
| IndexedDB physical database | IndexedDB database version 1 and four object stores | Browser opens the existing database without a format migration | This version describes object stores, not workbook semantics |
| Persisted engine head | Version 1 uses schema-3 metadata. Version 2 supports the guarded internal validation import and its rule-bearing schema-4 metadata. | Accepts both versions and the existing unversioned directory layout | Version 2 stays marked when a later revision removes all rules. Public native files remain at schema 3 |

Schema 3 rejects unknown native fields, including nested styles, axis metadata, freeze settings and cached scalars. The explicitly open `extensions` namespace is not an enforcement boundary; an older reader can ignore its contents.

Recognizable JSON schema versions other than 3 and recognizable `OSB` container versions other than 3 return `UNSUPPORTED_VERSION`. Invalid signatures, incomplete objects and malformed current-version data remain invalid input. Detection does not prove a future format is otherwise well formed. The error directs users to a compatible reader; it does not promise that a newer workbook can be exported to schema 3 without loss.

Pre-0.1.1 persisted engine layouts and native schema versions other than 3 are **unsupported**. This policy does not delete them or infer their contents. Keep a separate backup and use a compatible older application to export data in a supported form; verify unsupported features and conversion loss before replacing the original. Browser-origin storage can be evicted and is not a backup service.

Adding the version marker does not change the directory format or workbook semantics. Existing unversioned directory heads are read without rewriting the head; the next successful atomic head publication adds version 1. A failed publication leaves the original head in place. Older applications that ignore this new field cannot be relied upon to reject future engine versions, so this marker alone does not guarantee safe downgrade.

The current reader also rejects unknown head and top-level stored-metadata fields before recovery or cleanup. This prevents unrecognized mandatory semantics or references from being silently treated as ordinary version-1 data. It does not make earlier released readers safe for downgrade, and it does not replace a future engine-format version bump.

Opening also checks each distinct revision referenced by undo or redo before reclamation. It validates the metadata envelope, schema marker, sheet identities, compressed axis intervals and membership of axis metadata. Freeze, filter and merge limits use the validated dimensions. The check works on axis runs and defers expanding their identities until the revision is restored. It does not decode every historical cell page.

Before undo or redo publishes a new head, the engine validates the pages that operation brings into the workbook. It reads each page and its size ledger together and checks the decoded page, its cell identities and its directory entry against the target metadata. A failed check preserves the published head and both history branches.

`Workbook.verifyHistory()` audits the saved revision and both history branches, including unchanged pages when historical sheet metadata changes. `Workbook.verifyMigrationBackup(blob)` verifies a separately saved native backup against the same saved revision within that audit. Both preflight methods require a stable head. The native backup holds the current revision, so rollback of historical data still requires retaining the source workbook. A migration must stage converted records, check the verified revision and publish atomically.

`destination.importMigrationBackup(source, blob)` implements the guarded publication path for a schema-3 backup. The destination Worker verifies the source snapshot and history, then writes the destination head only if the source head still matches in that transaction. The two workbooks have distinct IDs in the same browser database. The successful import starts fresh history in the destination, and the original remains available with its undo and redo branches.

## Rules for future changes

1. A semantic addition such as validation rules must have an explicit file-schema version and a reader that either preserves and enforces its semantics or rejects it. Hiding mandatory semantics in generic extensions is insufficient because older readers may ignore them.
2. Container framing and engine storage must be versioned independently of the WorkbookFile schema and IndexedDB object-store version. Never infer a supported version solely from a field name.
3. Before offering an upgrade, create and verify a separate backup. Stage converted records under new identities; validate all supported features and resource limits. Publish the new head only after the complete result is durable. A crash, cancellation or quota error before publication must leave the old head readable.
4. Rollback and downgrade must be explicit. Preserve the original backup and report features that cannot be represented; do not claim lossless downgrade without a feature-indexed independent verification corpus.
5. Unsupported or partially upgraded data must remain untouched and produce an actionable error. Do not automatically create a replacement workbook or reclaim unreferenced-looking records when a head is missing.

## Not yet implemented

The provisional schema-4 path streams native schema-3 backups into JSON with empty validation collections. The guarded internal importer compares the candidate's metadata and pages with that backup. An explicit retain-rules mode publishes the validation collections under engine format 2, which checks their staged values before committing. The rule-free path rejects active rules. Public commands and the Data validation dialog edit persisted rules. Public native readers still reject schema 4, and native exports refuse to drop active rules. A rule-preserving file format, wider historical compatibility and physical interruption testing remain open.

A separate internal schema 5 experiment carries both provisional validation rules and conditional formatting; it rejects lossy downgrade to the experimental schema 4. These numbers are test artifacts, not a final version assignment or a supported file format. No engine head is published by these staging helpers.
