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
