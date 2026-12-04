# SDK error codes

The API manifest lists OpenSheet-owned error codes and the browser quota error observed through the workbook API. Branch on `OpenSheetError.code` and use `message` for diagnostics. Exact message wording can change. Native platform exceptions, abort reasons, injected runtimes and plugins can also supply their own errors. A client should retain an unknown error's details and show a fallback message. Spreadsheet values such as `#REF!` are cell results and have a separate [formula contract](formulas.md).

The codes below describe the current development candidate. Review changes to existing meanings and recovery behavior alongside command and package API changes. New codes can extend the list. [API manifest](../api-manifest.json), [command reference](commands.md), [native format policy](adr/0001-native-format-versions.md).

| Code | Meaning and recovery |
| --- | --- |
| `INVALID_ARGUMENT` | The request, options, payload or referenced object failed validation. Inspect the message and correct the inputs. A reused command ID with a changed envelope also gives this code. |
| `INVALID_RANGE` | The range or positional index is outside the supported sheet geometry, or the operation crosses a prohibited merge boundary. Reselect or adjust the range. |
| `READ_ONLY` | The current instance cannot write. If another tab holds the writer lock, wait for it to release the lock before requesting handover. If the application selected read-only mode, enable editing where permitted. |
| `LIMIT_EXCEEDED` | A documented dimension, text, work or history limit was exceeded. Narrow the operation or use a supported streamed workflow where available. |
| `UNSUPPORTED_FEATURE` | The requested command or conversion falls outside the supported profile. Choose a supported operation or inspect the structured loss report when a strict file conversion supplies one. |
| `REVISION_CONFLICT` | A required revision, cell input, axis identity, or approval is stale. Read the current workbook and prepare the change again. |
| `VALIDATION_REJECTED` | A hard rule rejected a staged mutation. Review the reported cells or rules and correct the input. |
| `VALIDATION_WARNING` | A staged mutation needs an explicit decision. Present the warning and use `confirmValidationWarning()` with the approval token when one is returned. Approval is bound to the checked changes and revision. |
| `PLUGIN_CONFLICT` | A plugin dependency, capability, version or lifecycle rule prevented the operation. Check the plugin definition and dependency order, then retry with an active context. |
| `DISPOSED` | The workbook, editor or transaction scope has ended. Use an active instance or a fresh transaction scope. |
| `ABORTED` | Cancellation interrupted the operation. A write cancelled before publication leaves the prior revision. An operation can still complete after the cancellation point if the revision has committed. |
| `BUSY` | A pending write, transaction or replacement conflicts with the requested operation. Allow the in-flight operation to settle and recheck the relevant state before retry. |
| `STORAGE_BUDGET` | The operation exceeds the workbook's configured storage budget, including staged data and history. Reduce its scope or choose an appropriate workbook budget for the available device storage. |
| `STORAGE_UNAVAILABLE` | IndexedDB is unavailable or denied for the current origin or context. Allow site storage and open the same workbook again in a supported context. |
| `CORRUPT_STORAGE` | Saved records or native file contents failed an integrity check. Keep the source data available and verify an independent backup before attempting recovery. |
| `WORKER_UNAVAILABLE` | The browser or host could not provide a Worker. Check the runtime and the module Worker policy. |
| `WORKER_FAILED` | The Worker stopped, failed to start, or needs reopening after an uncertain commit. Check Worker assets and policy for startup failures. For an interrupted write, reopen and inspect the saved revision before retry. |
| `WORKER_TIMEOUT` | The Worker exceeded its request or progress time budget. Reopen the workbook and inspect the saved revision before repeating the operation. |
| `QuotaExceededError` | Browser storage rejected a write due to quota. It may appear as a platform exception `name` or as a Worker-forwarded `code`. Check storage and inspect the saved revision before retrying an unconfirmed write. |
| `BACKUP_MISMATCH` | A backup differs from the source or saved revision being verified. Find or regenerate a backup of the intended revision before migration. |
| `BROADCAST_CHANNEL_UNAVAILABLE` | The host cannot create the revision coordination channel. Use a supported browser and origin with site storage enabled. |
| `STORAGE_CLEANUP_FAILED` | The editor failed to remove an unattached candidate workbook after an earlier failure. Inspect the candidate's `workbookId`, original `reason` and `cleanupError` in `details` before deciding how to recover. |
| `SYNC_UNAVAILABLE` | An acknowledged write saved its revision, but the host failed to notify other tabs. Reopen the workbook and inspect any other pending operations. Readers can need a refresh. |
| `UNSUPPORTED_VERSION` | The native workbook or stored-engine version is outside the supported range. Keep the original and use a reader that supports its version. See the migration and rollback policy. |
| `WEB_LOCKS_UNAVAILABLE` | The Worker cannot request the writer lock. Open from a supported secure context with Web Locks available. |
| `WORKBOOK_DELETED` | A reader confirmed the saved workbook was deleted by another tab after receiving a notification. Choose another workbook or restore a separately verified backup. |

See [runtime capability evidence](runtime-capabilities.md) for denied browser facilities and [backup verification](api.md#native-json-and-binary-io) for recovery procedures. The inventory covers explicit codes emitted by package sources. It cannot enumerate browser-, dependency- or host-provided error names forwarded at runtime.
