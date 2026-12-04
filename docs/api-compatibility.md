# API compatibility for the development candidate

The workspace targets `0.2.0-dev.0`. The current [API manifest](../api-manifest.json) identifies the candidate package version, selected SDK entrypoints, enabled commands, known errors, native schema versions and explicit preview declarations. Use the [package declaration comparison](candidate-packaging.md#package-api-comparison-with-011-2026-12-03) when reviewing the complete exported package surface for a particular candidate.

| Boundary | Contract |
| --- | --- |
| Package API | Import through paths declared in each package's `exports`. The package version identifies the JavaScript API and TypeScript declarations. Review changed public declarations and peer requirements before changing the candidate baseline. Document intentional breaking changes and their migration steps. |
| Command envelope | `protocolVersion: 1` governs the envelope. Use `baseRevision` to pin positional edits and an unchanged envelope for retry. Command payloads have a [generated schema](../schemas/commands.schema.json) and separate [semantic checks](commands.md). Use a new protocol version if a reader cannot distinguish incompatible envelope semantics. |
| Errors | The SDK exposes [known error codes](errors.md) and diagnostic messages. Review changes to the meaning, recovery or details of an existing code as API changes. Allow unknown codes in clients so added cases and platform errors can reach a fallback. |
| Native formats | JSON, binary and the persisted engine head have separate version boundaries. Use the [native format policy](adr/0001-native-format-versions.md) for reader support, migration and rollback. The package version alone does not identify the stored format. |
| Plugin declarations | The SDK accepts `apiVersion: '0.1.0'` or `'^0.1.0'`. This names the installation contract independently of the package version. [Plugin lifecycle and capabilities](plugins.md). |

Writes are asynchronous. A transaction publishes once after validation and retains the previous revision if publication fails before commit. When acknowledgement is uncertain, reopen and inspect before retrying. Command-ID deduplication has an instance-local memory limit. Cancellation uses the operation's documented `AbortSignal` option and can race with publication. Use the parent workbook after a transaction scope expires. `close()` releases the Worker and writer lock, and `dispose()` terminates outstanding work. [Transactions and events](api.md#atomic-transactions-and-events), [creation and disposal](api.md#create-restore-and-close).

## Explicit preview declarations

Published declarations marked `@experimental` are listed separately in the manifest's `preview` field. Their signatures or behavior may change during candidate development. The current entries are `checkPluginConformance`, `PluginConformanceResult`, and `PluginRegistry.definitions()` in `@opensheetjs/plugin-sdk`. The diagnostic runs plugin code and cleanup, so use a disposable test host. [Plugin SDK guidance](../packages/plugin-sdk/README.md).

Tag a preview declaration at its source so the marker travels in the emitted TypeScript declarations and applies through re-exports. The installed release check compares those declarations against the generated preview list and rejects entries that also appear in the main manifest inventory. Changes to the preview classification are visible in the API manifest diff. [Installed contract gate](candidate-packaging.md#installed-contract-gate-2026-12-04).

## Release documentation templates

### Changelog entry

```markdown
## <version> — <unreleased status or publication date>

### Added and changed

- <User-visible behavior, affected package or entrypoint, and supported environment.>

### Upgrade boundaries

- <Previous and new behavior, affected versions, and action required.>
- <Supported saved formats, rollback boundary, and migration guide link.>
- <Preview or known limit that affects deployment, with evidence from this candidate.>
```

### Deprecation notice

```markdown
`<package and qualified API name>` is deprecated as of <version>.
Use `<replacement qualified name>` for <supported use case>.
<Show the smallest before-and-after example and describe changed behavior.>
<State the confirmed removal version, or say that removal is unscheduled.>
<Link the changelog, migration guide and affected compatibility evidence.>
```

When deprecating a public declaration, put the notice in a source `@deprecated` tag and verify it in the emitted declaration. The changelog should identify affected callers and any data migration independently of the TypeScript warning.

### Migration guide

```markdown
## Upgrade from <source version> to <target version>

1. Identify the affected packages, runtime and saved formats. List unsupported inputs.
2. Save the source IDs and an independent backup. Specify how to verify the backup
   against the saved revision and where the original history is retained.
3. Apply the package and code changes. State which operation publishes new data.
4. Reopen the destination and verify the expected values, metadata and history.
5. Describe which failures require a retry, which require an older reader, and how
   to roll back using the retained original. State what happens to edits made
   after the upgrade.

<Link the reviewed API diff and the installed-package migration evidence.>
```

## Worked migration from 0.1.1

1. Save the workbook in 0.1.1, record its origin, database and workbook ID, and export a native binary backup to independent storage. Retain the original browser profile and IndexedDB workbook with its undo and redo history.
2. Upgrade older Vue hosts to at least 3.5.42 within the supported Vue 3 range before installing the candidate adapter. Restart any paginated cell scans from their original scope without reusing a 0.1.1 cursor. [Reviewed API comparison](candidate-packaging.md#reviewed-api-gate-2026-12-04).
3. Open the source in the candidate and use `source.verifyMigrationBackup(backup)` to verify the saved revision. To enable named ranges, create a separate writable destination in the same database and call `destination.importMigrationBackup(source, backup, { upgradeToNamedRanges: true })`. This call verifies the backup again and compares the source head when publishing the destination. If the source changed, export and verify a fresh backup before retrying. [Migration API](api.md#native-json-and-binary-io).
4. Reopen the destination and verify the expected values, formulas and workbook metadata before directing users to it. The destination uses engine format 4, exports schema-6 JSON and OSB6, and starts fresh history.
5. To roll back, reopen the original ID with 0.1.1 in the original browser profile, origin and database. Its original history is available. Edits made in the destination stay there, and 0.1.1 rejects its schema-6 JSON and OSB6 exports. [Storage version and rollback policy](adr/0001-native-format-versions.md), [browser acceptance](candidate-packaging.md#historical-workbook-gate-2026-12-04).
