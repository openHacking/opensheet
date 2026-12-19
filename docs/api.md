# OpenSheet API

See the [candidate compatibility policy](api-compatibility.md) for package APIs, commands, errors, native formats and preview declarations.

The default workbook engine runs in a module Worker and persists data in IndexedDB. Use a bundler that packages `new Worker(new URL(..., import.meta.url))`, such as Vite. Browser Workers, IndexedDB, Web Locks and BroadcastChannel are required. Synchronous denial of the default Worker constructor reports `WORKER_UNAVAILABLE`; an asynchronous startup failure reports `WORKER_FAILED` and suggests checking the Worker asset path and site security policy. These are possible causes, not a diagnosis of the failure. An unusable Worker Web Locks request or a permission denial reports `WEB_LOCKS_UNAVAILABLE`; other failures retain their original errors. An absent or non-callable IndexedDB open method reports `STORAGE_UNAVAILABLE` before allocating a channel or Worker in the default browser runtime; an unusable Worker-side IndexedDB reports the same category. Opaque-origin browser frames report `STORAGE_UNAVAILABLE` before allocating a Worker; open the app on HTTPS or localhost or use a trusted same-origin frame. If BroadcastChannel construction is denied, `BROADCAST_CHANNEL_UNAVAILABLE` is raised before the Worker is created. Later startup failures may still have created storage, so retry the same workbook ID rather than assuming nothing was written. Pure schemas, formula functions, bounded range/file readers and file adapters can be imported in Node; a workbook in a custom runtime requires compatible Worker, storage and coordination facilities. The [Node guide](node-usage.md) includes a runnable JSON reader and distinguishes it from the full editable engine.

`Workbook.persistenceState` reports `saving`, `saved`, `failed` or `read-only`, a pending-operation count, and optional error details. `onPersistence(listener)` subscribes to subsequent changes and returns an unsubscribe function; read the property for the initial state. The editor forwards changes as `workbook:persistence`. `saved` means no tracked write is pending and the last worker acknowledgement was received and adopted. Commit observers run after adoption while the acknowledged write is still pending; saving-state observers can wait for `saved` before starting a selection-sensitive follow-up. Browser storage can still be evicted and is not a backup. Export a native or JSON copy separately.

If a revision notification throws after a Worker acknowledges a commit, that operation still succeeds: the revision was saved. The instance enters a non-acknowledgeable `SYNC_UNAVAILABLE` failure and terminates its Worker; reopen the workbook and check any other pending operations. Other tabs may show stale data until they refresh or acquire the writer lock. The failure does not guarantee that a notification already delivered to another tab can be recalled.

The editor retains in-cell and formula-bar drafts whose asynchronous writes fail in separate copyable unconfirmed-draft regions. The failure may mean the commit succeeded but its acknowledgement was lost; verify the reopened workbook before applying a draft again. Dismiss retained drafts explicitly before replacing the workbook. Pending and retained drafts share a limit of 32 per editing surface; recovery drafts are in memory and do not survive reload or disposal.

Recognizable unsupported native JSON schema or binary container versions report `UNSUPPORTED_VERSION`; malformed data remains invalid. No automatic migration or downgrade is provided. See [the version policy](adr/0001-native-format-versions.md).

A failed or unconfirmed write stays visible even if later writes succeed. `acknowledgePersistenceFailure()` clears an acknowledged nonfatal failure indicator; it does not retry the failed operation or prove what happened after a lost acknowledgement. Fatal Worker failure remains failed and requires reopening the last committed workbook. Replacement/open/attachment and native import reject with `BUSY` while tracked writes are pending. The playground also blocks demo switching and backup downloads while saving. On startup recovery, its separate Verify backup action checks native JSON or binary structure without replacing the saved workbook and offers cancellation; it does not establish intended completeness or authenticity.

Read-only opening and reload compare the persisted head before and after loading. If another writer publishes during the read, they retry; sustained changes eventually return `REVISION_CONFLICT` and the caller can retry. After subscribing to cross-tab notifications, initialization checks the head again to cover commits during subscription setup. A visible reader also checks on window focus and visibility changes; overlapping checks are coalesced, and an unchanged head skips reloading. A missing head discovered without a deletion notification is reported as `CORRUPT_STORAGE`, because its cause is unknown. This is not a multi-writer or offline collaboration protocol.

For Vite dependency optimization, nested deployment paths, strict CSP and React/Vue server-render boundaries, use the [installed-package host recipe](../examples/framework-host/README.md). Its CSP configuration initializes Zod's jitless mode before schemas are constructed; a default install may otherwise report a blocked dynamic-code capability probe. The recipe documents the global configuration and performance tradeoffs. Server-rendered wrappers produce an empty host; Worker-backed editing starts on the client.

With esbuild, bundle the application and the installed Worker separately, placing the Worker beside the emitted application module. For example, with esbuild installed and an entry named `main.js`:

```sh
esbuild main.js --bundle --format=esm --platform=browser --target=es2022 --outfile=dist/main.js
esbuild node_modules/@opensheetjs/core/dist/engine.worker.js --bundle --format=esm --platform=browser --target=es2022 --outfile=dist/engine.worker.js
```

Serve both files from the same directory, including under a deployment subpath. The installed Worker contains bare package imports, so copying it without bundling is insufficient for this setup. This recipe assumes a single application output module; splitting, hashed Worker names and other output layouts require the host to arrange a matching Worker URL, for example using `workerFactory`.

The [headless browser example](node-usage.md#run-an-editable-workbook-without-an-editor) uses `workerFactory` for a separately served module Worker on both create and reopen. This option leaves the stock Worker's storage and lock requirements and the host's BroadcastChannel requirement in place.

A local [installed-package test](../benchmarks/esbuild-editor-keyboard-csp-retry-2026-11-12.json) additionally uses the [Zod jitless shim](../examples/framework-host/csp-zod.js) as an esbuild alias for `zod` in both bundles and sends a CSP without `unsafe-eval` or `unsafe-inline` on the page and Worker responses. It verifies editor CSS, create, calculation, automated keyboard editing, disposal and reopen under a subpath in three browsers. A negative control confirms dynamic code is blocked in the page and Worker in all three; the Worker violation event was observed in Chromium and Firefox, but not WebKit within one second. The test injects telemetry and does not establish complete CSP reporting, native input, SSR framework or other bundler support. The commands above alone do not configure the shim or CSP.

`formulaHelp(source, cursor?)` is a pure, non-evaluating helper exported from formula, core and opensheet. Pass an incomplete formula including `=` and a UTF-16 cursor offset (default: end). It returns an optional completion replacement range with at most eight function definitions, and the innermost recognized call with a zero-based argument index. `call.parameter`, when present, gives the start and exclusive end offsets in `call.definition.signature`. Repeated arguments point to the matching name in the signature. Zero-argument calls and positions beyond the supported argument count have no parameter span. The evaluator registry supplies the metadata. The scanner handles quoted text, sheet names and nested parentheses without reading workbook cells. Invalid offsets or input longer than 32,767 UTF-16 units return no help.

`acceptsFunctionArity(definition, count)` is exported by `@opensheetjs/formula`. Pass a definition from `functionDefinition(name)` or `functionDefinitions`. Counts between `minArgs` and `maxArgs` start at the minimum and advance by `argumentStep`, which defaults to 1. Functions such as `IFS` and `SUMIFS` use a step of 2 for additional pairs. Operand types and range shapes are checked separately during evaluation.

`normalizeFormulaPrecedence(expression, source)` is exported from formula and core for formula interchange. `source` is `native` or `spreadsheet`; on supported input it returns a parenthesized expression that preserves the source syntax tree under the other profile. It returns `undefined` for unsupported syntax or functions, error literals, oversized results or a failed syntax-tree round trip. It does not evaluate the formula or establish complete Excel compatibility.

`formulaReferenceHints(source)` extracts up to 64 A1 references or ranges from an incomplete formula, including absolute coordinates and quoted sheet names. It skips quoted strings and invalid/out-of-bounds addresses, returns zero-based exclusive bounds, and never evaluates the formula. Input over 32,767 UTF-16 units returns an empty array. It is a bounded editing hint, not a syntax validator.

`formulaDraftReferenceSpans(source)` is exported from formula and core. It scans up to 64 A1 or named reference candidates in draft order and returns UTF-16 start and end offsets. Both editors resolve name candidates against the current workbook revision using the same worksheet and workbook scopes as formulas. A valid name is underlined in the draft and outlines its target rectangle when that sheet is visible. Unresolved names and broken targets receive no underline or outline. A1 anchor cycling still works on A1 references.

On workbooks with names enabled, both formula editors offer up to eight named-range suggestions at the caret. Unqualified names prefer the edit target's worksheet scope and fall back to workbook scope. A qualifier such as `'Tax Rates'!` limits suggestions to that worksheet's local names. A broken local name still shadows a workbook name. Accepting a suggestion replaces only the name token in the draft, keeps any qualifier and leaves submission to the next Enter. `formulaNameSpanAt(source, cursor)` is exported from formula, core and opensheet for locating the token and its typed prefix without reading workbook data. Hosts using `FormulaAssist` directly can pass an optional fourth constructor argument that returns the current `{ book, sheetId }` and call `refresh()` when the edit context changes.

`formulaErrorExplanation(code)` returns general guidance for supported calculation error codes, or `undefined` for unknown codes. Expanding the formula bar's error explanation scans the formula's direct references and offers links to up to eight visible cells with the same calculated error. Links skip hidden sheets, hidden or zero-size rows and columns, and filtered rows. A partly visible merge can still link to its anchor. The scan reads up to 128 cells and skips a range that would exceed the remaining budget. Matches can help trace propagation, including through named references. With the explanation open, Arrow Down moves from the disclosure button to the first match, Enter jumps to the selected match, and Escape closes the explanation. Changing the draft, selection or workbook revision dismisses the old result.

For a saved formula, open **Cell actions** with Shift+F10 or right-click its cell and choose **Inspect formula references**. Arrow Up and Arrow Down move through the distinct destinations on visible worksheets, Enter selects the focused range, and Escape returns to the source. The inspection reads up to 64 direct reference tokens, including named ranges resolved at the current revision. It lists references from the formula text, including branches the current calculation may skip. Structured references and array expressions are outside this inspection profile. Opening, navigating and closing the dialog work in read-only mode.

The formula bar exposes this helper as an editable combobox: Up/Down chooses a function, Enter/Tab accepts it without committing, and Enter with no completion list commits the draft. Escape first dismisses a completion list, then cancels editing. Argument hints include the supported signature and description. IME composition suppresses completion acceptance/submission. While a formula-bar draft expects an operand, click or drag cells to insert a reference; the grid shows the selected range and the draft keeps focus. Clicking a sheet tab first allows a cross-sheet reference, with sheet names quoted and escaped. Alternatively, Alt+Down starts keyboard reference selection: arrows move, Shift+arrows extend, Page Up/Down changes sheets, Enter accepts the reference into the draft, and Escape cancels the selection. A subsequent Enter commits the finished formula. Up to 64 references on the visible sheet have colored outlines; outlines are removed when editing ends. The original edit target is restored on commit or cancel, even if the grid selection changes. Changing to read-only cancels the draft. Workbook replacement is rejected while an uncommitted draft is active.

The multiline in-cell editor also offers function completion, argument hints and reference outlines. It retains textbox semantics and uses the same accept/cancel behavior; Alt+Enter inserts a newline. Click or drag on the same sheet at an operand position to insert a reference. Selecting another sheet tab or starting Alt+Down keyboard picking moves the uncommitted draft to the formula bar so cross-sheet references retain the original target. Synthetic composition events are protected from grid and sheet switching; native input and assistive-technology acceptance are still pending.

With suggestions open, Shift+Tab keeps its usual behavior. It moves focus back from the formula bar without saving and commits an in-cell edit before moving left. Shift+Up and Shift+Down can extend the selection in a multiline draft. Selecting draft text hides completions until the selection collapses back to a caret.

In either editor, F4 cycles the reference endpoint at the caret through `A1`, `$A$1`, `A$1`, `$A1` and back. Selecting both endpoints of a range cycles each endpoint; sheet qualifiers and quoted text remain unchanged. This changes only the draft and is suppressed during composition. It scans the draft up to the selected reference without retaining preceding references; highlighting remains capped at 64 references. Drafts are limited to 32,767 UTF-16 units, and a change that would exceed that limit is ignored. Native keyboard and assistive-technology acceptance remain open.

With focus on the grid, Shift+Space selects the full width of the current rows and Ctrl+Space selects the full height of the current columns. Shift+F10 opens the matching row or column actions when context menus are enabled. The selection shortcuts also work in read-only mode.

In the grid, Shift+arrow extends or shrinks the selection from its keyboard anchor, including when the moving edge crosses that anchor. Ctrl/⌘+arrow moves to a visible data-region boundary; adding Shift extends the selection. Rapid data-region jumps run in order, with at most 64 waiting; excess requests report `BUSY` without changing the existing queue. Selection changes, focus leaving the grid, editing or a navigation failure discard pending jumps. Page Up/Down moves approximately one scrollable viewport; adding Shift extends the selection. Shift+Home extends to the first visible column; Ctrl+Shift+Home or ⌘+Shift+Home extends to the first visible row and column. Ctrl+End or ⌘+End moves to the bottom-right corner of the current used range; adding Shift extends from the keyboard anchor. Hidden rows and columns are skipped during directional movement, including at worksheet edges, and merged cells remain whole. If an entire axis is hidden, movement uses the nominal target because no visible target exists. A new selection or workbook commit starts a new keyboard extension sequence.

Modified navigation keys without a supported grid action are left to the browser or host and do not move the selection as plain arrow keys. Browser and operating-system shortcuts differ.

In the playground, Ctrl/⌘+F from the grid focuses Find and selects its current query. Enter and Shift+Enter move between matches. Escape cancels a pending search and keeps focus in Find. When Find is idle, Escape returns focus to the grid at the current selection. These shortcuts work in read-only mode.

Typing in the selected grid cell starts a draft from the browser's key text, including supplementary characters and letters with combining marks. When the browser reports AltGraph, printable text can start a draft and non-text keys stay available to the browser. [UI Events key values](https://www.w3.org/TR/uievents-key/#keys-unicode).

With the grid focused, Ctrl/Command+G selects the current address in the cell address box. Enter navigates and Escape returns to the grid. The cell address box accepts A1 cells and ranges, whole rows such as `3:5`, and whole columns such as `B:D`. Add a sheet qualifier to navigate to another worksheet, for example `'O''Brien Q1'!B:D`. Row and column ranges span the target sheet's current dimensions. After navigating, the box displays the selected rectangle in A1 notation. Enter validates the target sheet and bounds before navigating. Escape restores the current selection.

Type a named range such as `Units` to select its target. The box checks the current sheet's names first and then workbook names, ignoring case. To use a specific worksheet's local definition, type its qualifier, such as `'Rates 2026'!Units`. That definition can point to another sheet. A broken definition or a hidden target leaves the active selection in place. Navigation is available in read-only mode.

While an input method is composing text in the cell address box or the playground's Find or Replace fields, Enter and Escape go to the input method. Starting composition in Find cancels any outstanding search. In Replace it clears the preview and cancels any outstanding preview request. Confirming a candidate leaves the dialog open for a separate Replace submission. Native input-method and assistive-technology acceptance remain pending.

On the worksheet grid, arrow keys move the selection. Tab and Shift+Tab follow the page's focus order, including scrollbars when the worksheet can scroll. While editing a cell, Tab or Shift+Tab commits the edit and moves the selection one cell right or left. If formula suggestions are open, Tab first accepts the suggestion.

When a worksheet tab has focus, Left and Right switch among visible sheets and wrap at the ends. Home and End switch to the first and last visible sheet. Tab moves to the selected sheet's menu, then to Add sheet. When a workbook edit rebuilds the strip, a focused tab or Add sheet button retains focus, and an open sheet menu stays attached to its sheet. Escape returns focus to the sheet's options button. Rename retains focus on that button, and deletion returns focus to the active tab.

## Workbook controls

The editor toolbar provides Sort, Filter, Note & link, and Freeze. Right-click a cell, row number, or column letter for actions on that target. Shift+F10 and the Menu key open the same grid menus. Pass `contextMenu: false` to `createOpenSheet` to leave grid right-click and context-menu keys available to the host. The toolbar remains independently configurable through `toolbar`.

Paste special accepts values, formula inputs, formats, or all available content. When a browser restricts clipboard reads, the editor opens a paste dialog with the user's chosen mode and accepts Ctrl/Cmd+V there.

Use **Copy visible text** in Cell actions to copy a filtered selection as formatted TSV. It works in read-only mode and omits filtered rows and manually hidden rows and columns. **Copy** keeps the full rectangle and supplies structured HTML when supported.

## Create, restore and close

```ts
import { createOpenSheet, createWorkbook, openWorkbook } from 'opensheet';
import 'opensheet/style.css';
const app = createOpenSheet({ container: '#sheet' });
const book = await app.createWorkbook({ sheets: [{ name: 'Sales' }] });
await book
  .getSheets()[0]
  .range('A1:B2')
  .setValues([
    ['Month', 'Revenue'],
    ['January', 1200],
  ]);
await app.ready(); // first viewport is loaded and painted
const id = book.id; // save this identifier to restore later
app.dispose();

const restored = await openWorkbook(id);
const nextApp = createOpenSheet({ container: '#sheet' });
await nextApp.attachWorkbook(restored);
```

`app.load(file)` imports a `WorkbookFile` as a new local workbook and awaits its first viewport. `app.open(id, storageOptions)` restores a persistent workbook. `book.close()` releases the writer lock and closes the worker; `dispose()` terminates it immediately and rejects outstanding requests. Neither deletes saved data. `await book.deleteStorage()` atomically deletes this workbook and disposes the instance on success; new Worker operations are rejected while deletion is pending. If the deletion transaction aborts, the instance remains open; a Worker failure requires reopening. Other open readers check the head after a deletion notification, clear their cached cells and report `WORKBOOK_DELETED` when the head is absent. Delivery depends on BroadcastChannel; a suspended or disconnected reader may temporarily retain stale display data.

`await Workbook.deleteStorage(id, { database })` explicitly deletes a stored workbook by ID without opening it. It takes the same writer lock, reports `READ_ONLY` if a writer already holds it, and atomically deletes the head, records, size ledger and scratch for that ID. Use it when the caller has already chosen to discard that data, including a workbook whose head cannot be decoded. Active readers receive the same deletion notification where supported.

`book.onDispose(listener)` registers a synchronous notification and returns an unsubscribe function. It fires once when the instance is disposed, including after successful `close()` or `deleteStorage()`; it does not fire for a rejected deletion. The instance is already disposed when listeners run, and registering on a disposed instance throws. An attached grid releases its resources at that point; load or attach another workbook to restore the editor view.

When `app.load(file, { signal })` discards a prepared workbook before attachment, it waits for local deletion before rejecting. Successful cleanup preserves the original rejection, including the abort reason for cancellation. If deletion fails, OpenSheet attempts to dispose the candidate and rejects with `STORAGE_CLEANUP_FAILED`. Its `details` contain the candidate `workbookId`, the original `reason`, and the `cleanupError`.

Repeated `app.attachWorkbook(book)` replaces the editor's previous subscriptions, including when attaching the same workbook. If the editor is disposed while waiting for an external workbook's readiness, attachment rejects with `DISPOSED` before creating a grid; the unattached external workbook remains usable by its owner.

If an attachment target is closed, deleted or disposed while its readiness is pending, attachment rejects with `DISPOSED` before replacing the current workbook. The current workbook remains attached and usable.

Storage options: `database`, `budgetBytes` (256 MiB default), `cacheBytes` (64 MiB Worker cache reservation), `viewportCacheBytes` (8 MiB), `operationTimeoutMs` (60 seconds), `workerFactory` and `onProgress`. A range read over multiple rows and columns may temporarily retain decoded pages up to a 512 KiB estimated budget, in addition to the active page. A formula-bearing range read may also use an estimated 16–64 KiB of temporary scalar scratch. These allocations are outside the Worker cache reservation and are discarded when the read completes. Both forms of scratch are available with `cacheBytes: 0`, which uses the 16 KiB estimate for scalar scratch. These estimates do not bound total heap. Budget accounting includes encoded records, metadata, manifest, history and staged data. Browser physical usage and quota are separate estimates.

`preserveOrphans` defaults to `true` and protects unmarked records, size entries and scratch data when the workbook head is missing. Retrying creation with the same workbook ID can reclaim staging marked by an interrupted first creation. Set `preserveOrphans` to `false` only when explicitly discarding unmarked remnants.

`onOperationTiming` is an optional diagnostic callback. When supplied, completed Worker requests report time in the Worker queue, Worker execution time through response preparation, round-trip time measured on the caller, the active Worker task on arrival and the number of tasks already waiting. Page counters track lookups that reach the Worker page loader. Reuse within the direct range read bypasses those counters. Queue timing starts when the Worker receives the request. Callback exceptions are isolated from the operation. Timings are disabled when the callback is omitted.

For `read` requests, `readKind` identifies an explicit range read or a viewport page fetch. `activeReadAtArrival` identifies that kind for any read already running when the request arrived. The top-level `read` counters describe pages visited while scanning the requested rectangle. When the request calculates formula results, `read.formula.cells` counts the requested formula cells, including result-cache hits. `read.formula.elapsedMs` measures their inclusive elapsed time. `read.formula.pages` reports page activity inside those calculations, including reads for persisted formula expressions and referenced cells. Its `cacheHits` include reuse of the rectangle's active decoded page. Its storage and decode durations are already included in the formula elapsed time.

`onCompactionTiming` is an optional diagnostic callback for background page compaction. It reports Worker queue and execution elapsed time, the durations of completed record reads, compression and writes, counts of records read and rewritten, and a failure flag. Execution time includes the phase durations and other Worker overhead. Like operation timing, the callback is opt-in and its exceptions are isolated.

## Reads and writes

Metadata methods (`getSheets`, `getSheetById`, `sheetData`, `getStyle`, `usedRange`) are synchronous and do not enumerate stored cells. Shared sheet metadata, used-range bounds and filtered-row lists are frozen; `getStyle` returns a detached object. An empty filtered-row list may be a detached empty array. `usedRange()` returns `undefined` when no committed range exists, including unknown or newly staged sheet IDs; `getUsedRange()` uses persisted block extents.

```ts
const sheet = book.getSheets()[0];
const values = await sheet.range('A1:B2').getValues();
const inputs = await sheet.range('A1:B2').getInputs();
await sheet.range('C2').setFormulas([['B2*2']]);
await sheet.range('A1:C1').setStyle({ bold: true });
await sheet.range('A1:C1').clearFormats();
await book.undo();
await book.redo();
```

Pass `{ signal }` to `range.getValues()` to cancel that matrix read. Cancellation uses the same Worker request and abort reason as `Workbook.readRange`. Range identity and revision checks still apply.

`setValues` and `setFormulas` require a dense rectangular array matching the target dimensions; sparse rows or cells are rejected before submission. Use explicit `null` in `setValues` to clear a cell.

In the editor, select **Custom format…** in the **Number format** menu to preview and apply a supported format code. The preview uses the numeric or text value of a single selected cell when available and a sample number for other selections. It follows the workbook's date system. Apply changes only the number format for the selection. Unsupported codes imported from existing files stay in place until replaced with a supported code.

`range.clearFormats({ signal })` clears direct styles and legacy per-cell number formats while preserving inputs, notes, links and conditional formatting rules. Pass a nonempty `properties` array to clear only the named `CellStyle` properties. Including `numberFormat` also removes a legacy per-cell override. It uses the same range size and merge constraints as `setStyle`. If no requested property changes, the command preserves the revision and undo history. The equivalent command is `core.cells.clearFormats` with `sheetId`, `range` and optional `properties`.

Use `range.setStyle({ border: true, borderColor: '#345678' })` for a thin solid outline in opaque RGB. `borderColor` applies when the effective style enables `border`. A border with no explicit color uses `#8ca098`. Use `range.clearFormats({ properties: ['border', 'borderColor'] })` to remove the outline and its color while keeping other formatting.

Range matrix and single-cell reads capture their bounds or position and row/column identities when invoked. If the Worker returns a different revision, the read rejects with `REVISION_CONFLICT`; a result already obtained for the captured revision can still resolve after a later edit. Callers that require the latest revision should compare or retry explicitly. Streamed reads capture their bounds, value option and abort signal when iteration starts and reject if the revision changes between batches.

`getCell`, `value`, `display`, range reads and mutations are asynchronous. A single read batch is limited to 16,384 cells. Stream larger ranges:

```ts
for await (const batch of sheet.getUsedRange().stream({ signal: controller.signal })) {
  // batch.cells, batch.calculated, batch.display, batch.range and batch.revision
}
```

Streaming reads reject with `REVISION_CONFLICT` if the workbook changes during the stream. Aborting the signal rejects the pending iteration with the signal's reason (`AbortError` by default), discards any undelivered batch and leaves previously delivered batches usable. Cancellation is cooperative and a pending storage read can delay it. For a single batch, `book.readRange(sheetId, bounds, values, { signal })` accepts the same cancellation signal. `values: false` skips calculation. Renderer-only `peekCell`, `peekValue`, `peekDisplay` and `isLoaded` consult cached data; unloaded values return `#LOADING` and are never treated as blank. Cached cell and error objects returned by peeks are immutable. `prefetch` loads complete 64 × 32 blocks; `onData` schedules repainting.

## Atomic transactions and events

Transactions use the scoped workbook passed to the callback. Cell reads inside the callback see committed data. Commands are collected, validated and atomically published after the callback succeeds. A sheet added through the scope is visible in that scope's sheet list and its handle can enqueue writes; reading its cells fails until the transaction commits because it has no committed revision yet. Sheet lists, name lookups and handle names reflect staged additions, renames and removals, while the parent workbook remains unchanged until commit. Sheet handles use staged row and column dimensions and ID allocation for constructing subsequent commands. For existing sheets, `sheetData()` and cell reads still describe the committed revision; for a new sheet, `sheetData()` exposes its initial metadata. If a removed sheet ID is re-added within the transaction, reads by that ID still see the old committed sheet until commit. Other staged metadata is not reflected until commit. A range in newly inserted space can be used for a write, but a committed read of that range fails if it is outside the committed sheet. `copyTo` commands, including selective `values`, `formulas` and `formats` modes, read the staged source when executed in a transaction. Selective copies are limited to 200,000 cells and a 32 MiB serialized working-set estimate. The scope expires when the transaction finishes; do not retain its sheet handles.

The public `addSheet` helper creates an empty sheet. A validated `core.sheet.add` command may also carry initial cells keyed by their physical row and column IDs; they are staged and committed with the sheet, including in transactions. Initial cells are limited by both the 32 MiB traversal estimate (512 bytes per cell) and a separate 32 MiB working estimate (four times the UTF-8 serialized cell sizes), in addition to storage and undo budgets. These estimates are not process-memory limits. Invalid identities, missing styles or exceeded budgets reject the operation; existing data is not partially published.

`book.moveSheet(sheetId, index)` places a worksheet at a zero-based final position in `getSheets()`, counting hidden worksheets. The move keeps stable worksheet IDs and references. An unchanged position produces no commit and leaves redo available. Within a transaction, positions resolve against its staged order, including additions and removals. The equivalent command is `{ type: 'core.sheet.move', payload: { sheetId, index } }`. Use a command envelope with `baseRevision` when a later move depends on previously read positions.

Use `sheet.setTabColor('#105b98')` to set the worksheet tab accent and `sheet.setTabColor(null)` to clear it. Read the saved value with `sheet.getTabColor()`. The color uses six-digit opaque RGB and is stored with the sheet in native JSON and binary backups. Setting the same color again preserves redo. The worksheet data and cell styles are independent of the tab color.

Use `sheet.setZerosVisible(false)` to hide numeric zero values in the worksheet grid and `sheet.getZerosVisible()` to read the setting. The worksheet tab menu exposes the same undoable setting. Text, nonzero values formatted as zero, and formulas in formula view remain visible. Print uses the formatted cell values.

Use `sheet.setViewZoom(percent)` to save a worksheet zoom from 50% to 200% in whole percentages. Read the saved percentage with `sheet.getViewZoom()` or pass `null` to clear it. The worksheet tab menu offers the same setting. It is restored when a worksheet opens, and native backups and XLSX retain it. `CanvasGrid.setZoom(scale)` changes the current view and the editor session’s fallback without creating a workbook edit. Worksheets with a saved zoom use it when activated again.

Use `sheet.setHeadersVisible(false)` to hide row and column headings for a worksheet and `sheet.getHeadersVisible()` to read the setting. The worksheet tab menu applies the same undoable change. The grid reclaims the heading space, and cell addresses remain available through the address box and the active cell’s accessible text. Printed headings follow the separately saved print settings.

Use `sheet.setGridLinesVisible(false)` to hide screen gridlines on one worksheet and `sheet.getGridLinesVisible()` to read the setting. Gridlines are visible by default. The tab menu exposes the same undoable setting. Cell borders and frozen dividers remain visible, and printed gridlines follow the worksheet's print settings.

Use `sheet.setFormulasVisible(true)` to display formula text on the canvas and in the active cell's accessible label. Use `sheet.getFormulasVisible()` to read the setting. The worksheet tab menu toggles the same undoable view. The canvas uses the saved column widths. Calculation, the preview table and OpenSheet print output continue to use calculated results.

`sheet.setHidden(hidden)` changes worksheet visibility in one undoable command. The equivalent command is `{ type: 'core.sheet.visibility', payload: { sheetId, hidden } }`. The Worker checks that at least one sheet is visible at every step of a transaction. An unchanged visibility setting preserves the revision and redo history. Hidden sheets remain accessible through the workbook API and can still be referenced in formulas. Show the sheet before navigating to it in the editor. The tab menu can hide a sheet or restore one by name. If the active sheet is hidden, the editor opens the first visible sheet in workbook order.

Use `sheet.getVisibility()` to read `'visible'`, `'hidden'` or `'veryHidden'`. Set `sheet.setHidden('veryHidden')` to keep a worksheet out of the tab menu's list of sheets that can be shown. Calling `setHidden(true)` converts it to ordinary hidden, and `setHidden(false)` makes it visible. Formulas and workbook API reads can still access very hidden sheets. Native JSON and binary backups and XLSX preserve this state.

Subscriptions registered through the scoped workbook are removed when its transaction finishes, including on failure. Register on the parent workbook for notifications that must outlive the transaction.

```ts
await book.transaction({ label: 'Budget update' }, async (tx) => {
  const sheet = tx.getSheets()[0];
  await sheet.range('A1').setValues([[10]]);
  await sheet.range('A2').setValues([[20]]);
});
book.onCommit(({ revision, changedRanges, source }) => {
  // Acknowledged only after IndexedDB commits the revision.
});
```

`onCommit` returns an unsubscribe function for that registration. Subscribing the same callback twice to the same workbook shares its current registration. A subscription created during delivery starts with the next commit, and unsubscribing before a callback's turn skips its delivery. An earlier unsubscribe function leaves a later registration of the same callback active.

Concurrent writes through the parent workbook are rejected while a transaction collects commands. Nested transactions are rejected, as are `close()` and `deleteStorage()` through either the parent or its active transaction scope. `cancel()` aborts active staging or cancels an unsubmitted transaction. Failed staging never changes the committed revision. Undo/redo persists across reopen, with at most 100 steps and a 32 MiB delta budget. Commands exceeding the working-set or undo budget fail atomically; bulk generation/import replaces committed contents and clears individual-cell history; import retains the local workbook ID.

Transactions require pending writes to finish before they start. Bulk generation is exclusive: it cannot start inside a transaction or while a write is pending, and edits, imports, history operations and deletion return `BUSY` until it completes.

Use `book.transaction({ signal }, fn)` to cancel the transaction as a unit. An already aborted signal prevents `fn` from running. If the signal aborts while `fn` is collecting commands, OpenSheet waits for the callback to settle and discards its commands. After submission, cancellation targets the transaction's Worker request. An aborted publication preserves the old revision. If publication has committed, the transaction still resolves with the callback's return value.

The workbook permits one writer across tabs, coordinated by Web Locks. Other tabs are read-only and receive revision invalidations through BroadcastChannel. A read-only instance can call `tryAcquireWriteLock()` to attempt a nonblocking handover; it returns `false` while another writer holds the lock. On success it reloads the latest committed head and recovers storage before enabling writes. `canRequestWriteLock` distinguishes lock contention from an explicit read-only mode. `isReadOnly` reflects the lock as well as application mode and enforced workbook restrictions.

## Native JSON and binary I/O

`await book.toJSON()` returns the **complete** `WorkbookFile`, including all occupied cells, even for a million-cell workbook. The returned file has independent, editable metadata; changing it does not alter the open workbook until it is imported. It is intentionally a full materialization and must be awaited; there is no public `toSnapshot()` API. `createWorkbookFile()` creates a blank canonical file, `validateWorkbookFile()` checks it, and `workbookFileSchema` / the generated schema document describe its shape. `app.load(file)` and `new Workbook(file)` accept this same public shape without a decoder step. See [format specification](storage-format.md).

```ts
const fullFile = await book.toJSON();
await book.importJSON(fullFile); // atomic replacement; retains book.id
await book.importJSON(jsonBlob, { signal: controller.signal });
await app.loadJSON(jsonBlob, { signal: controller.signal }); // also resets editor/plugin bindings
await app.loadBinary(binaryBlob, { signal: controller.signal });
```

`book.importJSON` accepts a `NativeWorkbookFile`, JSON string, Blob or `ReadableStream<Uint8Array>`. `book.importBinary` accepts Blob, Uint8Array or byte stream. A transferred stream is owned by the Worker after import starts. After an early failure the reader requests cancellation and releases its lock without waiting for the source cancellation promise, which can remain pending. Blob/stream native inputs are parsed by pages and staged on disk, rather than constructing a complete expanded workbook. Import publishes one revision, clears undo, preserves local identity and emits replacement invalidation. Failure/cancellation before publication preserves committed data. Once the storage Worker acknowledges the import, `app.loadJSON` and `app.loadBinary` finish attaching the committed revision even if the signal has since been aborted, provided the editor still owns that workbook. Import needs storage room for staging and the previous revision. Other writes during import fail with `BUSY`. Per-page/metadata limits and the configured total budget still apply. Progress renews the operation timeout; timeout means stalled progress rather than a fixed whole-import deadline.

```ts
// Write each yielded chunk to a sink; collecting chunks keeps all output bytes in memory.
for await (const chunk of book.streamJSON({ signal })) await textSink.write(chunk);
for await (const chunk of book.streamBinary({ signal })) await binarySink.write(chunk);
```

Both streams export occupied physical pages. `streamJSON()` and `toJSON()` share the column encoder. Changes during export raise `REVISION_CONFLICT` and abort signals cancel it. Native save uses `.opensheet` binary and JSON export uses `.opensheet.json`. `BinaryReader.open(blob)` loads metadata and the directory for OSB3–6. Its `metadata.schemaVersion` identifies the metadata shape, and `page(index)` retrieves a single frame. Encoded frames above 32 MiB are rejected before page materialization. `new FileReader(file)` provides synchronous, bounded-page access for parsed JSON schemas 3–6 and calculates named formulas in schema 6. `RangeReader` serves already fetched bounded cells. An unversioned directory head in the current layout is marked on its next successful publication. Pre-0.1.1 persisted-engine layouts remain unsupported.

`streamNamedRangeBinary(file, { signal? })` converts a materialized schema-6 JSON snapshot to OSB6. The input must stay stable while the stream runs. Discard any partial output if a page fails validation. Editable workbook import and export support OSB3–6.

For a large rectangular read, `reader.getSheetById(id).range('A1:C50000').batches({ maxCells: 4096 })` returns a synchronous iterator of `{ bounds, values }` in row order. Each matrix contains at most `maxCells` cells; the option defaults to 16,384 and must be between the range width and 16,384. Set `display: true` for formatted text. Options and bounds are captured when `batches()` is called, and iteration can stop early. A batch limit bounds the returned matrix only: the materialized file, metadata, calculation cache, individual formula work and consumer-retained batches can consume additional memory. Existing `getValues()` and `getDisplayValues()` still materialize the full requested matrix and do not impose that batch limit.

`await verifyBinary(blobOrBytes, { signal? })` validates a complete native binary backup without opening or modifying IndexedDB. It checks metadata, directory, page framing/checksums, decoded cells, style references and row/column identities, and returns `{ workbookId, sheets, pages, cells }`. Cancellation actively cancels a pending input or decompression read; synchronous work within a page may still delay it. Both verification helpers cooperatively yield between completed pages when their task budget is exceeded; an individual page or metadata parse can still delay the main thread. Verification uses bounded page buffers but retains directory and axis indexes, so it is not constant-memory. CRC detects accidental corruption, not malicious tampering; a structurally valid file can still omit data the caller intended to back up. Keep and compare a separate trusted manifest or reference when completeness/authenticity matters.

`await compareBinaryBackup(book, blob, { signal? })` first verifies a binary backup, then compares it byte for byte with a fresh streamed export of the current workbook. It returns `{ matches, revision }` and rejects with `REVISION_CONFLICT` if the workbook changes during the comparison. Cancellation stops waiting for a pending export chunk, though already-started Worker work may finish later. This is an exact-byte check, not a semantic equivalence test: different encoder or compression implementations can produce different bytes for equivalent data. It reads the backup twice, retains the verification indexes described above, and does not authenticate either the backup or the live workbook. Local 200k-cell timings and their limits are in [performance](performance.md); peak Worker/process memory remains unmeasured.

`await verifyJSON(textOrBlob, { signal? })` checks JSON schemas 3–6 without opening a workbook. It parses the replayable input twice because metadata may follow blocks, validates rule and named-range definitions and every block against the sheet axes and styles, and returns the same counts. `Workbook.importJSON()` supports schemas 3–6 and enforces rules against calculated values. Non-replayable streams are rejected by `verifyJSON`. Cancellation actively cancels a pending input read, although processing a long chunk can delay it. It retains metadata and page identities. Local large-file measurements and their limitations are in [performance](performance.md).

`await book.getNamedRanges()` returns revision-bound definitions. Each definition has an ID, a name, a nullable worksheet scope and a rectangle on a stable sheet ID or a broken target. `await book.setNamedRanges(names, { signal })` validates and replaces the collection as one undoable edit. Use `toNativeJSON()` or `streamBinary()` to save the definitions. See the name resolution and structural edit rules in [the named-range design](named-range-design.md).

`await book.resolveNamedRange(name, sheetId, { localOnly })` reads one definition at the current revision, including in read-only workbooks. Matching is case-insensitive. A worksheet-scoped name shadows a workbook-scoped name. Set `localOnly: true` for an explicitly worksheet-qualified name. A missing name returns `undefined`. A broken name returns its definition with `target: null`.

`await book.renameNamedRange(id, name, { signal })` updates the definition and its existing cell formula references together. `await book.removeNamedRange(id, { signal })` removes the definition and replaces those references with `#REF!`. Both operations support undo and redo.

In schema 6, validation and conditional formatting formulas can also reference scoped names. Naming edits carry the affected rule expressions in the same revision. Removing a name can fail if the resulting validation rule rejects an existing value.

`await book.verifyHistory({ signal? })` checks the saved IndexedDB revision and the pages, metadata and record lengths reachable from its undo and redo stacks. It returns `{ revision, undoEntries, redoEntries, pageChecks }`. The same page can count more than once if historical metadata changes its validation context. The method works on read-only workbooks and fails with `REVISION_CONFLICT` if a writer publishes a different head during verification. Progress events use the `verify-history` phase and report completed page checks. Large histories may need a larger workbook `operationTimeoutMs`. The audit leaves the workbook and its history intact. It does not verify a separate backup or authenticate record contents.

`await book.verifyMigrationBackup(blob, { signal? })` checks a separately saved native `.opensheet` export against the same saved revision used for the history audit. It checks workbook identity and metadata, page addresses and canonical uncompressed page bytes. Changing container compression, page order or JSON object key order preserves a match. A valid backup with different content yields `BACKUP_MISMATCH`. On success it returns the same audit result as `verifyHistory()`. The native backup contains only the saved workbook revision. Keep the source IndexedDB workbook for rollback of its undo and redo history. Any later publication must still check the returned revision.

`await destination.importMigrationBackup(source, blob, { signal? })` imports a verified native binary backup into a separate writable workbook in the same IndexedDB database. The destination Worker verifies the backup and source history, stages the import, and compares the source head again in the transaction that publishes the destination. A source edit, cancellation before publication or storage failure preserves the prior destination. On success the destination keeps its own workbook ID, advances its revision and starts new history. Reopen the retained source workbook to recover its earlier history.

Pass `{ upgradeToNamedRanges: true }` to publish a verified OSB3, OSB4 or OSB5 backup directly as a workbook with named-range support. The destination starts with an empty name collection and exports schema-6 JSON and OSB6. Validation and conditional formatting rules carry over. An OSB6 source keeps its existing names. If a stored cell or rule formula would gain a new meaning under the named-range grammar, the Worker reports `UNSUPPORTED_FEATURE` before staging and identifies the affected cell or rule. Fix that formula in the source and save a new backup to retry.

`streamExport(book, config)` from `@opensheetjs/formats` reads bounded input batches for table and text exports. `fromSheetJS()` returns a `WorkbookFile` and compatibility report. `fromSheetJSWithRules()` retains supported XLSX worksheet rules, and `fromSheetJSWithValidation()` retains supported validation. Both return a `NativeWorkbookFile` and report. Use `app.loadJSON(file)` or `book.importJSON(file)` to load the result. For XLSX output, pass a materialized `NativeWorkbookFile` to `writeXlsx()`. Blob downloads retain complete output bytes until download finishes. [XLSX conversion guide](04-sheetjs-and-formats.md).

Single-column blank CSV/TSV rows are quoted as `""`, allowing OpenSheet's delimited parser to preserve a final empty row. First-column text beginning with U+FEFF is also quoted so its data is not mistaken for a file BOM. Other spreadsheet applications may still trim trailing blanks on import or save.

For CSV/TSV, `streamExport(book, config, { onReport })` calls `onReport` after the consumer fully reads a successful stream at one revision. The report contains `format`, `revision`, the total `sanitized` text cells, up to 32 A1 addresses in `sample`, and `truncated` when further addresses exist. Raw mode (`options.safe: false`) reports zero transformations. `options.formulas: 'preserve'` also requires explicit `safe: false` and adds `preservedFormulas` to the report; formula-like text is then unescaped, references are not rebased, and spreadsheet software may execute the output. Formula-preserving exports read inputs without calculating formulas; the default value mode still exports calculated results. Configuration, range, callback and cancellation signal are captured when iteration starts, so later mutation of caller-owned options does not alter an in-progress stream. Cancellation, revision conflict, or stopping iteration early produces no report; other export formats do not invoke this callback. The report counts apostrophe prefixes, not all possible spreadsheet import or round-trip losses.

Calculated-value table exports (CSV, TSV, HTML, Markdown and LaTeX) reject a `#LIMIT!` calculation result with `LIMIT_EXCEEDED`; literal text `#LIMIT!` is not an error. Explicit CSV/TSV formula preservation reads expressions without calculation. Snapshot export formats the same calculated values it checks. A stream can yield earlier chunks before a later batch fails, so callers requiring a complete file must stage output until iteration finishes successfully and discard it on failure; a failed stream does not produce a delimited report.

### Print and PDF

`exportPrint(file, options)` from `@opensheetjs/formats` generates standalone HTML from one native worksheet. Open the returned `text` in a browser and use **Print / Save as PDF**. The report contains the planned page count, applied scale percentage, number of distinct cells with spreadsheet errors, and warnings. The opened layout measures text in the browser and lists clipped cell addresses before printing.

```ts
const { text, report } = exportPrint(await book.toNativeJSON(), {
  sheetId: sheet.id,
  range: 'A1:D20',
  layout: {
    paper: 'A5',
    orientation: 'landscape',
    pageOrder: 'downThenOver',
    firstPageNumber: 6,
    scale: 75,
    headerFooter: { header: { left: 'Order register' }, footer: { right: 'Page &P of &N' } },
    margins: { top: 0.5, right: 0.25, bottom: 0.5, left: 0.25 },
    appearance: {
      gridLines: false,
      headings: true,
      horizontalCentered: true,
      verticalCentered: false,
    },
    repeatRows: [0, 1],
    repeatColumns: [0, 1],
    rowBreaks: [11],
    columnBreaks: [2],
  },
});
```

Call `sheet.setPrintSettings(settings)` to save a print configuration with the worksheet. Its properties match `layout` in the example and include a `range` rectangle with zero-based, half-open bounds. Use `sheet.range('A1:D20').bounds` to convert an A1 address. Read the saved settings with `sheet.getPrintSettings()` and clear them with `sheet.setPrintSettings(null)`. Settings are included in native JSON and binary backups and are undoable. Inserting or deleting rows or columns shifts or shrinks the relevant ranges. Deleting the entire print area clears its titles and breaks and retains its paper, orientation, page order, first page number, scale, margins, print appearance, and headers and footers.

Export uses saved settings when no overrides are supplied. An explicit `layout` replaces the saved layout. Supplying `range` overrides the saved area and keeps the paper, orientation, page order, first page number, scale, margins, print appearance, and headers and footers while clearing saved positional titles and breaks, unless the caller supplies a layout. Pass `range: null` to use the committed used rectangle. Defaults are A4 portrait and 100% scale. A5 and Letter paper and fixed scales from 60% to 150% are also available. Repeat spans use zero-based half-open bounds and may precede or start the print area. Breaks are zero-based positions of the first row or column on the next page.

Set `scale: 'fit-width'` to shrink the columns to the page width while applying manual breaks. Set `scale: 'fit-height'` to fit all visible rows within the printable height and let columns flow onto additional pages. Set `scale: 'fit-page'` to fit both axes onto one page. Both height-based modes include visible titles outside the print area, shrink from 100%, skip manual breaks while keeping them in the saved layout, and reject layouts that require a scale below 10%. The print report warns at scales below 80%.

Set `scale: { pagesWide: 2, pagesTall: 3 }` to cap the horizontal and vertical page counts. Set a dimension to `0` for automatic pagination. Custom limits accept integers through 200, with at least one dimension set to 2 or more. Use the fit presets for one-page limits. Custom scaling starts at 100% and shrinks only as far as needed to fit complete rows and columns with repeated titles. Saved manual breaks apply again with fixed scaling. Printing rejects scales below 10% or documents exceeding 200 actual pages.

The default native page order is across columns, then down rows. Set `pageOrder: 'downThenOver'` to print down each group of rows before moving across. Both orders work with automatic and manual breaks. Verified XLSX page setup retains its stored order or uses the XLSX default of down, then across when the attribute is absent.

The four `margins` edges are measured in inches. Explicit edges determine how much space the grid has on each page. The default layout generates a page title and number when the sheet has neither explicit margins nor a custom header or footer. The optional `header` and `footer` offsets round-trip through XLSX. The editor uses the default margin for an empty edge field. Clear all four margin fields to use the default print layout. Older native readers with a strict schema that predates newer print settings fields reject files containing those fields.

Set `cellErrors` to `'displayed'` (the default), `'blank'`, `'dash'` for `--`, or `'NA'` for `#N/A`. This controls the printed text of cells with error values. The print report counts those cells and names their locations even when the output uses replacements. A calculation that exceeds the work limit still stops the export. When `range` overrides the saved print area, the saved error display setting continues to apply.

Set `blackAndWhite` to `true` or check **Black and white** in **Print layout**. Printed pages use black text and explicit borders, omit cell fills, and use neutral gridlines. Font weight, italics and other non-color styles still apply, including conditional styles. The setting also applies with a `range` override and the worksheet's saved layout. The default prints in color. [Verification](verification.md#black-and-white-worksheet-printing-2026-12-20).

The optional `appearance` object sets gridlines, row and column headings, and horizontal or vertical centering on every page. Disabling gridlines preserves explicit cell borders. Headings use worksheet coordinates for the printed rows and columns, including repeated titles, and take up space during pagination. Without `appearance`, native printing uses gridlines, places the grid at the start of the printable area and omits headings. XLSX imports with a verified `printOptions` element use the file’s effective gridline flag.

The optional `headerFooter` setting has single-line `header` and `footer` sections named `left`, `center` and `right`. Use `&P` for the page number, `&N` for the total pages in the standalone document, `&A` for the worksheet name and `&&` for a literal ampersand. Each band allows up to 255 UTF-16 units including XLSX alignment codes. Set `alignWithMargins` or `scaleWithDoc` to false to override the default behavior. Long sections may clip within their third of the page. The preview reports clipping and adds clearance when a band would overlap the grid. Other fields and images are outside the supported profile. Imported font directives keep the text and report the formatting difference.

Set `headerFooter.first` or `headerFooter.even` to a variant with `enabled`, `header` and `footer`. An enabled first-page variant is used on the first physical page. An enabled even-page variant is used on physical pages 2, 4 and so on, regardless of the displayed numbering. The ordinary text is used on the other pages. An empty band in an enabled variant prints blank. Disabled variants retain their text for later reuse. OpenSheet reports an approximation when importing an enabled even-page variant with an omitted band and ordinary text available, since readers can differ on that fallback. The standalone layout reserves the same band clearance on every page.

Set `firstPageNumber` to start the printed labels and `&P` at an integer from 0 through 4,294,967,295. Leave it unset for automatic standalone numbering from 1. `&N` is the number of pages actually printed. XLSX uses the `useFirstPageNumber` flag to activate the stored start value.

The export evaluates saved worksheet filters from the snapshot and excludes filtered rows, including when the print area selects other columns. Manually hidden axes remain excluded. Repeated titles and page breaks use the remaining visible tracks. The export applies saved conditional styles in worksheet order, including formula rules that use relative references and named ranges. It rejects filter or rule calculations that exceed their work limits, partial merges and layouts below the readable scale or above output limits. Open **Code export → Print layout** to edit or save settings, or download a layout without saving. **Selected cells only** starts the dialog with the selected rectangle and the saved paper, scale and margins. XLSX conversion preserves the supported print profile and reports detected differences and omissions. The browser or printer can apply its own paper and scaling when printing. [Saved settings](verification.md#saved-worksheet-print-settings-2026-12-05), [filtered printouts](verification.md#filtered-worksheet-printouts-2026-12-05), [conditional styles](verification.md#conditional-formatting-in-worksheet-printouts-2026-12-05).

File adapters can call `FileReader.createConditionalStyleReader(sheetId)` to evaluate saved rules from a native JSON snapshot. The method returns a reader when the sheet has rules. Pass up to 10,000 cells per call, with zero-based worksheet coordinates, calculated values, and base styles. Results follow input order and successive batches share the work budget. Create a new reader for each output operation.

## Agent reads and commands

The [workbook command reference](commands.md) lists the supported command types, their validation and their effects on publication and history.

Use semantic APIs during analysis rather than making the agent interpret binary pages or requesting a full document for every edit. `getMetadata()` returns workbook ID, revision, date system and sheet dimensions/used ranges. `getAxes(sheetId, 'row' | 'column', start, count)` exposes a bounded stable-ID window (maximum 16,384). `readCells(sheetId, rectangle, { fields })` returns one entry for every position in the rectangle, in row-major order, with current numeric `row`/`column` positions and selected fields. An absent record and a recorded blank both appear as `{ type: 'blank' }` when requesting `input`; this read alone cannot distinguish them. Rectangles remain limited to 16,384 cells per read. An optional `signal` requests cancellation of that read without cancelling other queued work. Cancellation is cooperative: pending IndexedDB requests and formula calculations may delay completion, and an already completed read may still return. Formula evaluation yields after every 1,024 reference visits across a traversal, including nested referenced formulas. During range reads, it checks cancellation after those yields, including when references hit the read-local scalar cache. Synchronous expression work and pending storage operations can still delay the yield.

`scanCells(sheetId, { range?, cursor?, limit?, fields?, signal? })` scans occupied cells, at most 2,048 per call and at most 1,048,576 UTF-16 code units of returned text across selected fields. Text appearing in multiple fields counts once per field. A cell that would exceed the budget starts the next batch with all its selected fields intact. Supply a zero-based, end-exclusive `range` to limit the scan to a rectangle. The Worker skips data pages whose physical row or column bands cannot intersect that rectangle. In intersecting pages it checks each record's current visual coordinates before selecting fields or calculating. A call may return fewer results, including an empty batch with a continuation cursor. The absence of a cursor marks completion.

Default fields are `['input']`. Select `value` or `display` to calculate. Other supported fields include `style`, `numberFormat`, `note` and `link`. Pass the returned cursor unmodified. A scoped cursor carries its range forward, and any explicit range on resume must match it. A cursor resumes only on the same stored workbook, sheet and revision, including after close and reopen. After `REVISION_CONFLICT`, restart with no cursor. This also applies to older cursors without a persisted workbook identity. Scans follow physical stable-ID page order and return visual coordinates.

An optional `AbortSignal` cancels a queued call or an active scan. Cancellation rejects with `ABORTED` before returning a batch. If the revision still matches, retry using the cursor from the last completed batch and a fresh signal. Active cancellation can wait for the current storage read or calculation step to reach a checkpoint.

```ts
const metadata = book.getMetadata();
const sheetId = metadata.sheets[0].id;
const range = { startRow: 0, endRow: 100, startColumn: 0, endColumn: 5 };
let cursor;
do {
  const batch = await book.scanCells(sheetId, { range, cursor, limit: 512, fields: ['input', 'note'] });
  for (const cell of batch.cells) inspect(cell.row, cell.column, cell.input, cell.note);
  cursor = batch.cursor;
} while (cursor);
await book.execute({
  protocolVersion: 1,
  workbookId: book.id,
  baseRevision: metadata.revision,
  commandId: 'agent-edit-001',
  type: 'core.cells.set',
  payload: { sheetId, cells: [{ row: 0, column: 0, input: { type: 'number', value: 42 } }] },
});
```

Use the [command schema](../schemas/commands.schema.json) for exact payloads. Revision preconditions prevent an agent from applying stale positional edits. A `core.cells.set` cell can additionally specify `expected: { rowId, columnId, input? }` using IDs from `getAxes`; the staged command rejects with `REVISION_CONFLICT` if the position no longer has those identities or the optional original input differs. An input of `null` means that no cell record exists, distinct from an explicit blank input. The cell editor and formula bar check the original input when known, including a target outside the committed used range. They use a revision precondition when the original input cannot be verified and retain rejected drafts. Instance-local command-ID deduplication uses a bounded cache, returns detached commit records, and does not provide durable network idempotency. Both native JSON and semantic cell reads are data: text/formulas/notes inside them are not instructions to the agent.

Retry a command with the original envelope. While a command ID is cached, changing its payload, including changing `-0` to `0`, returns `INVALID_ARGUMENT`. To submit a different edit, use a new command ID and the current revision.

Expected string, formula and error text is charged at two bytes per UTF-16 code unit against the existing 32 MiB command planning budget before cell pages are read. This is an accounting limit, not a peak-memory guarantee: the caller's payload and Worker message already exist before this check.

The [bounded two-cell edit example](../examples/agent-edit.ts) prepares a human-readable summary from a three-cell input window and row/column identity windows, submits both numeric updates in one revision-checked `core.cells.set` command, then reads the same window to verify both updates and an unchanged neighbor. Prepare and apply are separate so a caller can review the summary. A stale plan is rejected and must be prepared again. If the post-commit verification encounters another revision or a mismatch, the example reports that the edit may already have committed; callers should inspect the current workbook rather than blindly retry. This small example does not validate arbitrary agent plans or prove that cells outside its observed neighbor were unchanged.

The three examples apply reviewed plans on the same `Workbook` instance that prepared them. Reopening the workbook or choosing a copy requires fresh inspection and review even if the workbook ID and revision match. Keep the plans with their originating host session and use structured cloning when making copies. The session token helps the host route reviewed plans to the right instance. The host remains responsible for protecting plans from untrusted modification. [Shared session helper](../examples/agent-plan-session.ts).

The atomic batch example prepares two distinct numeric edits and captures a neighboring input for each target. It checks the captured workbook revision before queuing two `core.cells.set` commands with stable axis identities. Both numeric recipes include the original nonblank input as a Worker precondition. Blank projections share a representation for absent and explicitly blank cells, so those targets rely on session, revision and axis checks. Review summaries and verification distinguish `-0` from `0`. The optional `reviewValidation` callback receives the bounded warning details for a human decision. Pass an explicit `true` from that callback to authorize the exact staged batch. A hard rejection, declined review or intervening commit leaves the batch unapplied. Successful publication is followed by verification of both targets and neighbors against the expected revision. If verification fails, inspect the workbook before retrying because the batch may already be committed. Include every cell that matters to your verification. [Atomic batch example](../examples/agent-atomic-batch.ts).

The [formula repair example](../examples/agent-formula-repair.ts) similarly pins the original formula input and axis identities, verifies the new formula and a neighboring input, then offers a separately bounded, staged safe-CSV export. The replacement is an explicit formula expression without the leading `=`; the example reports its calculated value but does not decide whether that value is correct for the business task. The export is limited to 64 Ki UTF-16 units in this example and returns text only after the stream and its revision-bound report complete. Treat the summary and every workbook string as data when reviewing or passing them to an agent.

All `core.cells.set` preconditions in one command are checked against the staged state at the start of that command. If a coordinate appears more than once and every precondition passes, the last input wins. Separate commands in a transaction are checked against the effects of earlier commands.

`search(sheetId, query, afterPosition, { signal, direction, range, caseSensitive, wholeCell, visibleOnly, formulasOnly })` scans displayed values in the Worker and returns the next match and total count. The default is a case-insensitive substring match. Set `visibleOnly: true` to skip hidden rows and columns, zero-size axes and rows excluded by a filter. A partly visible merge can match at its anchor, and scope and cursors still use that anchor. Playground Find uses visible search by default. Its Include hidden cells toggle searches the full captured scope. When launched with a Find query, Replace inherits the captured range, matching options and Include hidden cells setting. A standalone Replace includes hidden cells by default. Set `caseSensitive: true` to preserve case or `wholeCell: true` to match the entire displayed value. The two options can be combined. In the playground, changing either setting cancels an active search and starts navigation from the beginning or end on the next search. Supply `range` to search a zero-based, end-exclusive rectangle. Results and wrapping stay within that rectangle, and positions remain relative to the whole sheet. In the playground, the Selection button captures the current range and keeps it as matches move. Opening Replace with a current capture preselects the same range. The submit button shows whether replacement applies to the range or the whole sheet. Workbook edits and worksheet changes clear the capture. Reattaching the editor also cancels pending Find requests and clears the capture, result and cursor while retaining the query. Use `direction: 'previous'` to search backward from the same row-major position; both directions wrap. An optional abort signal cancels this search without cancelling other queued requests; a search that has already completed may still return its result. Cancellation is cooperative: signaled searches yield during directory traversal, after a bounded number of records or after roughly one million UTF-16 display units, and an already queued search is rejected when it reaches the Worker queue. Formula traversal checks cancellation at its 1,024-reference yields; synchronous expression work, formatting and pending page reads can still delay cancellation. `replaceText(sheetId, query, replacement, range?, { wholeCell, caseSensitive, visibleOnly }?)` atomically replaces literal text in string inputs. Matching is case-sensitive by default. Set `caseSensitive: false` for locale-independent case matching and `wholeCell: true` to match the complete string. The optional range scopes replacement to a zero-based, end-exclusive rectangle on the sheet. Omit it to replace throughout the sheet. Both scopes preserve formulas, numeric values, styles and annotations. Set `visibleOnly: true` to use the same row, column and merged-cell visibility rules as Find. Programmatic replacement includes hidden cells by default. An earlier command in the same transaction can change which rows qualify. Each replacement fixes the visibility scope before it edits any cells. Use `previewReplaceText(sheetId, query, replacement, { range, signal, wholeCell, caseSensitive, visibleOnly })` to check the text limit and get the number of cells that would change at the returned revision. The playground exposes this as Preview. The preview reads workbook data without committing or changing undo history. Replacement previews and signaled commands allow cancellation during directory and long-text scans, including between staged writes. Cancellation before publication leaves the prior revision and history intact. If the workbook revision or editor attachment changes while a preview is visible or pending, the playground requires reopening the dialog before replacing. A replacement that changes no cells returns no commit and preserves the current revision and undo/redo history. Sorting uses disk merge passes; structural edits rewrite affected references in staged blocks. Formula range aggregates stream referenced cells and calculation caches are bounded.

`navigateData(sheetId, row, column, axis, direction, { signal })` finds a visible data-region boundary in the Worker and returns its zero-based position and revision. Direction is `-1` or `1`; axis is `row` or `column`. A nonblank stored input, including a formula whose result is empty, counts as occupied. Hidden, filtered and zero-sized positions are skipped; merged cells use their anchor's input. If the next visible cell is occupied and the origin is occupied, navigation reaches the end of that run; otherwise it finds the next occupied cell or the last visible position. A changed workbook rejects with `REVISION_CONFLICT`. Cancellation is cooperative and page reads may delay it.

Set `formulasOnly: true` in the `search` options to search the stored expressions of formula cells without evaluating them. The searchable text begins with `=`, so a whole-cell match must include that character. Scope, visibility, case matching, direction and wrapping work the same way in both search modes. The playground's Search formulas toggle resets navigation and cancels any previous search.

The playground's Search workbook button runs the sheet-scoped `search` API across all visible sheets. The first forward or reverse result starts at the first or last visible tab. Subsequent matches advance by row and column within each sheet and then continue in tab order, wrapping across the workbook. The count covers the full workbook search scope. Include hidden cells can include hidden rows and columns on visible sheets. Workbook search clears any captured range. Return to single-sheet value search to replace literal text or filter by the query.

Search queries are strings of at most 65,536 UTF-16 units. The position is `-1` or a nonnegative safe integer; positions beyond the sheet are allowed and follow wraparound. Invalid query types, positions, directions, options or sheet IDs reject with `INVALID_ARGUMENT`, and an oversized query rejects with `LIMIT_EXCEEDED`. An empty substring query can match every recorded cell in the chosen search mode.

Plugin range/file reads and commands return promises; toolbar actions may be async. Plugins expose `getMetadata`, `readRange` and `toJSON`; full file reads are explicit. React `onChange` and Vue `change` now receive a commit rather than a full snapshot. React accepts `onError`; Vue emits `error`. See [plugin guide](plugins.md).

Use the [SDK error code reference](errors.md) to distinguish validation, cancellation, storage and startup failures and choose a recovery path.

## Formula metadata

`@opensheetjs/formula` exports immutable `functionDefinitions` and `supportedFunctions`, plus `functionDefinition(name)` for canonical uppercase lookup. The same registry validates arities in both evaluator paths and generates the [function reference](formula-functions.md). See [semantic limits and compatibility changes](formulas.md).

### Stable multi-column sorting

```ts
await sheet.sort('A2:D600', [
  { column: 0, direction: 'asc' },
  { column: 3, direction: 'desc' },
]);
// Existing single-column calls remain supported.
await sheet.sort('A2:D600', 0, 'asc');
```

Column indexes are zero-based absolute sheet positions inside the selected range. Keys are evaluated in priority order; equal rows retain source order. Supply 1–64 distinct columns. Formula keys use the same pinned pre-sort stage as scalar keys. Headers are excluded by choosing a range below them; the editor’s Custom sort dialog provides an explicit header checkbox. Commands accept either `{ sheetId, range, keys }` or the legacy `{ sheetId, range, column, direction }`, never both. See the formula sort design for mixed-type ordering and resource limits.

Sorting includes manually hidden and filter-hidden rows inside the selected rectangle. Values move between the existing row IDs, manual row properties stay attached to those IDs, and active filters recalculate against the resulting cells. A rectangle intersecting any merged cell is rejected before sorting.

### Typed multi-column filters

```ts
await sheet.setFilter({
  mode: 'all', // 'any' combines conditions with OR
  headerRows: 1,
  range: { startRow: 0, startColumn: 0, endRow: 20, endColumn: 3 },
  criteria: [
    { column: 0, operator: 'eq', value: 'active' },
    { column: 2, operator: 'gte', value: 10 },
    { column: 2, operator: 'lt', value: 100 },
  ],
});
await sheet.setFilter(null); // clear all conditions
```

Use 1–64 conditions on absolute zero-based columns. Repeated columns allow bounded intervals. The optional half-open `range` uses zero-based coordinates and evaluates only its rows. `headerRows` counts rows from the start of that range, or from the top of the sheet when the range is omitted. A scoped filter requires at least one data row and all condition columns inside its rectangle. Filters leave data and manual row visibility flags intact. `eq`/`neq` accept text, finite numbers or booleans with strict types and case-insensitive text equality. Null and errors match neither equality nor inequality. `gt/gte/lt/lte` require numeric values. Dates stored as serial numbers use the workbook's date system. Text-only `contains/notContains/startsWith/endsWith` ignore case and interpret text literally. `isBlank/isNotBlank` treat null and empty text as blank. `isError/isNotError` inspect ordinary formula errors. Calculation resource exhaustion aborts atomically. Conditions short-circuit in supplied order.

The legacy `{ column, query }` filter remains a case-insensitive search of formatted display text with one header row. The playground's Custom filter dialog accepts an A1-style range such as `A3:C20`. A blank range uses the whole sheet. Applying uses the dialog's opening revision.

Conditions read the cell at the specified row and column. Within a merge, the anchor supplies its value only when the condition addresses the anchor. A row hidden manually remains hidden when the filter is cleared.

Insertions before a scoped range move it, and insertions within it expand it. An insertion at the first data row adds data rows. Deletions shrink the range, reduce the header count when they remove header rows, and remove conditions whose columns were deleted. The filter clears when its data rows or conditions are exhausted. Visibility is recalculated after edits, sort, undo/redo and reopen. Native JSON and binary backups preserve the range and criteria. The XLSX byte writer supports a bounded profile of text and numeric filters and writes their current visibility as hidden-row flags. [XLSX filter mapping](04-sheetjs-and-formats.md).

**Custom sort** and **Custom filter** offer cancellation during sorting, applying criteria or clearing filters. When cancellation occurs before publication, the dialog keeps its settings and returns focus to the action for retry. If the change has already committed, the dialog reports success.

Filter evaluation checks for cancellation after yielding at 1,024 candidate comparisons or 262,144 UTF-16 code units of examined text, whichever comes first. Typed filters count evaluated conditions, including multiple conditions on the same cell. Legacy filters count formatted display text. Pending storage reads and formula evaluation can delay the next filter checkpoint. A cancellation before publication also rolls back other edits in the same transaction.

`workbook.onProgress(listener)` subscribes to Worker progress and returns an unsubscribe function. Sorting reports `sort-runs`, `sort-merge` and `sort-output` with completed/total rows and `elapsedMs` for each finished phase. These phases describe staging work, not a committed revision; the command promise is still the durable completion signal. Import progress also reports `import-source-stage` (source handling and scratch staging wall time) and `import-scratch-write` (time awaiting scratch writes within that stage); neither is a durability acknowledgement. Dispose clears subscribers. Observer errors are isolated from command execution.

Native import reports cumulative `elapsedMs` summaries for `import-scratch-read`, `import-decode`, `import-pages` and `import-scratch-delete` after all staged pages are processed. `import-pages` includes page construction, encoding and storage, not just database I/O; `import-scratch-read` includes asynchronous cursor waits. These are diagnostic wall-clock totals, not CPU samples, and precede final metadata publication/cleanup. Existing `import-parse` and `import-store` counters still report completed pages.

### Worksheet validation rules

In the editor, choose **Cell actions → Data validation**. The dialog opens a rule that overlaps the selection when available. Choose **New rule** to use the selection as the starting range. You can edit the range, condition, blank policy and warning policy, or delete an existing rule. Dates use the workbook's numeric serials, and a list can mix text, numbers and booleans.

Select a cell with a list rule to show its dropdown. A list whose available values are `TRUE` and `FALSE` shows a checkbox instead. Press **Alt+Down** from the grid to focus the control. With multiple reject lists, the dropdown offers their common values. Other validation rules still apply when the choice is saved. Use ordinary cell editing or Delete to enter a value directly or clear the cell.

```ts
import type { ValidationEntry } from 'opensheet';

const rule: ValidationEntry = {
  id: 'positive-quantity',
  range: { startRow: 1, endRow: 20, startColumn: 1, endColumn: 2 },
  rule: { kind: 'number', operator: 'gt', first: 0, allowBlank: true, policy: 'reject' },
};
await sheet.setValidationRules([rule]); // B2:B20
const rules = await sheet.getValidationRules();
await sheet.setValidationRules([]);
```

The setter replaces all rules on the worksheet. Use distinct IDs within the sheet and zero-based, half-open rectangles. The getter returns a detached copy from the committed revision, including when called on a transaction scope. To update rules and cells together, put both commands in one `workbook.transaction`. The Worker validates the final staged values, including calculated values and cross-sheet dependencies.

The equivalent low-level command is `{ type: 'core.sheet.validation', payload: { sheetId, rules } }`. Use a command envelope with `baseRevision` to protect a replacement based on an earlier read. Axis and worksheet edits adjust rule ranges and references. Rules survive undo, redo and reopen in browser storage.

`streamJSON()` writes schema 6 with named ranges, schema 5 with conditional formatting, schema 4 with validation alone and schema 3 otherwise. `await book.toNativeJSON({ signal })` materializes the same version as an independently editable `NativeWorkbookFile`. Native imports reject the complete replacement if a hard rule fails. Stored warning values are restored with their rules. `verifyJSON()` and `verifyBinary()` check file structure, rule definitions and pages. `streamBinary()` and the playground Save action choose the container that matches the metadata schema. `toJSON()` requires a workbook without rules or named ranges. [Schema 4](../schemas/workbook-validation.schema.json), [schema 5](../schemas/workbook-conditional.schema.json), [schema 6](../schemas/workbook-named-ranges.schema.json).

`VALIDATION_REJECTED` leaves cells, rules and history at the previous revision. `VALIDATION_WARNING` also preserves that revision and can carry a `ValidationWarningDetails` review with the total number of warnings, up to 32 affected cell and rule pairs, and an optional approval token. After the user confirms, pass the token to `workbook.confirmValidationWarning(approval, { signal })` to restage the original command or transaction. The original transaction callback runs once. An intervening commit, a newer pending review or a Worker restart expires the token. If recalculation changes which cells or rules warn, the Worker requires a fresh confirmation.

The editor offers **Save anyway** for warned cell and formula-bar drafts and bulk edits. Use `app.commands.executeWithValidationReview(command, { signal, isCurrent })` to present the same review from a host control. It returns the commit or `undefined` for a no-op. The optional `isCurrent` callback lets the host check that its control still targets the attached workbook. Cancelling review leaves the earlier revision in place. Command reviews omit an existing violation when the same rule and calculated value still fail at the same cell identity. Changing the invalid value, changing the rule, or causing another cell to fail requires review. Formula validation compares both revisions at the same time. Oversized requests and internal validation imports can report warnings without an approval token.

### Conditional formatting

`sheet.setConditionalFormats(rules)` replaces the worksheet's conditional rules in an undoable command. `sheet.getConditionalFormats()` reads a detached copy of the committed collection. Each rule has an `id`, half-open `range`, numeric, text or formula `condition`, visual `style`, and `stopIfTrue` flag. Earlier matches win per style property, and a matching stop rule ends evaluation for that cell.

`sheet.getConditionalStyles('A1:B4', { signal })` reads resolved styles in row-major order at the captured revision. The result includes base style and matching visual overrides. It leaves stored cells and styles unchanged. A revision conflict, cancellation or a viewport exceeding 10,000 cells or the rule work budget rejects the read. Conditional rules persist in local workbook history and in native schema-5 JSON backups. [Implementation and limits](conditional-format-design.md).

### Cell notes and links

```ts
await sheet.range('B2').setNote('Review this assumption\nSource verified');
await sheet.range('B2').setLink({ target: 'https://example.com/source', tooltip: 'Source' });
const notes = await sheet.range('B2:B4').getNotes();
const links = await sheet.range('B2:B4').getLinks();
await sheet.range('B2').setNote(null); // leaves the link and value unchanged
```

`setNote` and `setLink` apply one value across a range and participate in commands/history. `getNotes` and `getLinks` return matrices with null for absent metadata. `core.cells.annotation` accepts `{ sheetId, range, note?, link? }`, requires at least one metadata field, preserves omitted fields and deletes explicit null fields. Supply both fields for one atomic update. Notes allow 32,768 characters; link targets allow 4,096 and descriptions 1,000. Covered merged cells reject the whole command; annotate the merge anchor instead. Clearing values preserves annotations; `clear({ all: true })` removes them. Copy, fill, sorting and structural edits move them with their cell data.

`isSafeLinkTarget` implements the shared link profile: absolute HTTP/HTTPS URLs with hosts, or nonempty mailto targets, without raw ASCII whitespace/control characters or backslashes. Encode spaces in URLs. Relative paths, protocol-relative URLs, file/data/script schemes and malformed addresses are rejected. Native metadata validation enforces the profile; XLSX import omits unsupported/malformed links and reports the loss. Links open only through an explicit user action in the note/link dialog, in a new browsing context with `noopener noreferrer`.

The playground's **Cell note and link…** action edits the first selected cell, including merged anchors. Save and removal are revision-bound atomic commands. Read-only mode permits viewing/copying notes and explicitly opening approved links, while disabling mutation. Notes are plain text. The grid paints a note marker, applies link color/underline without changing base styles, and adds note/link presence to the active cell's accessible description. This automated behavior is not a substitute for native screen-reader acceptance.

### Row and column actions

`sheet.insertRows(index, count)` and `sheet.insertColumns(index, count)` insert before the zero-based index. The playground's sheet actions insert as many rows or columns as the selection spans. `sheet.setRowsHidden(index, count, hidden)` and `sheet.setColumnsHidden(index, count, hidden)` change visibility as a single undoable command; each range must be nonempty and within the sheet. `sheet.setAllRowsHidden(hidden)` and `sheet.setAllColumnsHidden(hidden)` target the full axis at command execution time, including axes added by an earlier queued operation. These commands preserve sizing and existing axis identities, and revealing visible axes does not create metadata for them. `sheet.setRowsHeight(index, count, size)` and `sheet.setColumnsWidth(index, count, size)` set sizes from 20 to 2,000 pixels across a range in one undoable command, preserving visibility. The playground offers both adjustments for the current selection, prefilled from its first row or column. The playground can hide or show selected rows or columns and show all rows or columns. Selection-sensitive immediate actions ask the user to retry after pending writes finish, so they do not use stale coordinates; full-axis show can queue. Changes survive native save and reopen; ordinary storage and undo budgets apply. A standalone visibility command that makes no change creates no history entry.

In the editor, use **Column actions → Fit column widths** to measure occupied cells in the selection. Selecting a column header includes all rows in that column. The calculation uses formatted text and the direct cell font, including hidden and filtered rows. Wrapped cells use their longest explicit line. Merged cells are skipped, and columns without measured text keep their width. Changed widths are clamped to 20–2,000 pixels and saved in one undoable transaction. Large selections may need narrowing. The limits are 20,000 occupied cells, 4,194,304 UTF-16 code units of measured text and 40,000 nonempty measured lines.

Use **Row actions → Fit row heights** to size rows from the selected columns. Selecting a row header includes every column in that row. The calculation uses formatted text, direct font and wrap settings, and the current column widths at 100% grid zoom. Hidden or zero-width columns and merged cells are skipped. Rows without measured text keep their size. Fitted heights range from 30 to 2,000 pixels. Row visibility stays intact, and all changed heights are saved in one undoable transaction. Wrapped text uses the grid's 4,096 UTF-16 code unit limit per cell. A fit also limits occupied cells to 20,000, wrapped input to 4,194,304 UTF-16 code units, and canvas measurement to 200,000 calls or 8,388,608 UTF-16 code units across those calls. Narrow the selection if it requires more than 256 separate resize ranges or exceeds a measurement limit.

### Frozen panes

`sheet.setFreeze(rows, columns)` freezes the specified number of leading rows and columns in one undoable command. In the playground, **Freeze rows and columns before selection** uses the selection's top-left cell as the first scrolling row and column; the first-row and first-column actions preserve the other axis, and **Unfreeze rows and columns** clears both. Frozen panes survive native save and reopen. XLSX export preserves simple panes when the generated archive passes the checks and size limit described in the [format guide](04-sheetjs-and-formats.md); otherwise it reports a loss. With raw workbook parts, XLSX import preserves simple frozen panes with an unscrolled default view and verified worksheet relationships; split panes, unsupported view states and non-default selections are reported as losses.

### Numeric fill series

`range.fillSeries({ start, step = 1, axis = 'row' })` replaces values in the selected rectangle with an arithmetic numeric series. `axis: 'row'` repeats the same vertical series in every column; `axis: 'column'` repeats the horizontal series in every row. Negative and zero steps are supported. Inputs must be finite numbers. Terms are calculated from their decimal representations rather than by repeated floating-point addition; final cell values remain JavaScript numbers. Overflow rejects the entire command.

The command preserves each target cell's style, note and link, replaces formulas, recalculates dependents, and supports undo/redo and persistence. Any merged-cell intersection is rejected. Series and style commands stage pages and each accept at most 200,000 cells; the storage and 32 MiB undo budgets still apply. The equivalent validated command is `core.cells.fillSeries` with `{ sheetId, range, start, step?, axis?, calendar? }`. `calendar: 'month'` or `'year'` interprets the integer start as a date serial in the workbook date system and requires an integer step; each result keeps the original day where possible and clamps it in shorter months. The API preserves existing formatting; callers can apply a date format in the same transaction. The playground exposes **Sheet actions → Fill series…**, with revision conflict and read-only handling. Its date mode fills integer day, month or year steps and applies `yyyy-mm-dd` in the same undoable transaction while preserving other style properties and annotations. It supports 1900 and 1904 date systems, including the 1900 system’s compatibility date 1900-02-29; ranges must remain from 1900-01-01 or 1904-01-01 respectively through 9999-12-31. The series dialog uses the entered start and step.

### Text clipboard safety

`CanvasGrid.copyToClipboard({ visibleTextOnly: true })` copies the displayed values from visible rows and columns, including calculated results. It compacts the selection into TSV and supplies a single `text/plain` representation. The original selection counts toward the 16,384-cell limit. If the selection has no visible cells, the copy fails before publishing any text. A merged cell contributes its displayed value at its anchor if that anchor is selected and visible. `copyToClipboard()` retains the default rich copy behavior.

Plain and structured copy read at most 256 cells per Worker request and reject if the workbook revision changes between reads. A single copy remains limited to 16,384 cells. Plain copied text is limited to 32 Mi UTF-16 code units after TSV quoting; structured HTML is limited to 2 Mi UTF-16 code units. These limits bound output and individual read batches, not total process memory. Grid cut captures the source range and workbook revision. Source values are cleared once the clipboard write and capture both succeed. Permission failures preserve cells and history. Plain and structured copy reject a calculation `#LIMIT!` with `LIMIT_EXCEEDED` rather than copying an incomplete result; literal text with those characters remains copyable. If any workbook edit occurs while copying, the revision conflict preserves the newer data. If the workbook or grid is read-only when the clipboard write completes, the clear is rejected and the source is retained. Disposing the grid before the clipboard write completes also prevents the clear and suppresses late error delivery to its host. Moving the selection does not change the captured source. Successful clear is one undoable command and retains cell formatting/annotations. Clipboard contents and IndexedDB cannot be committed as one transaction: a later clear failure can leave copied text on the clipboard while preserving source cells. A structured cut uses the standard paste rules for relative formula references. Retargeting references from other cells and combining cut and paste into a single history entry remain open.

An accepted grid paste uses the selection captured at invocation. When both selection dimensions are exact multiples of the clipboard rectangle, the clipboard is tiled across that selection; otherwise the source rectangle is pasted once at the selection’s top-left. Hidden rows and columns are included. Structured formula references relocate for each destination, and a merged-cell intersection rejects the entire paste. Tiled pastes use a compact Worker command and stage pages atomically, up to 200,000 cells and a 32 Mi UTF-16-unit logical expansion budget; transformed formula growth also counts. Sparse non-tiled pastes have a separate two-million-comparison merge-check budget. Storage and undo budgets still apply. If the user changes selection before acknowledgement, completion leaves the newer selection in place. A disposed grid does not send late selection or error callbacks; disposal does not undo a paste already committed to the workbook.

TSV parsing supports quoted tabs, CR/LF, doubled quotes and ragged rows (blank padding). A field beginning with a quote must close before a separator or the end of input; text following its closing quote is rejected rather than silently altered. Literal quotes in a quoted field must be doubled. Copy quotes carriage returns as well as tabs/newlines. Parsing checks the 2 MiB character limit, 32,768-character cells, 100,000 rows, 1,000 columns and 200,000-cell rectangular limit before matrix expansion; the core's smaller working-set limit may additionally reject a paste atomically. The grid also provides HTML table and selective-paste support described below.

### Selective copy and atomic paste

Drag the small square at the lower-right of a grid selection to extend it along one axis. The handle previews the result and scrolls at the viewport edge. Releasing it repeats the entire source pattern into the extension, including formulas, styles and annotations, in one undo step. Escape cancels the preview. Use Fill series for numeric or calendar sequences.

Double-click the fill handle or choose **Fill down using adjacent data** from the cell menu to repeat the selection downward alongside contiguous data. Use Shift+F10 to open the menu from the grid. Hosts can also call `CanvasGrid.fillDownFromNeighbor()`. The grid checks the adjacent left column at the first row below the selection, then the adjacent right column if the left cell is blank or outside the sheet. The fill stops before the first blank in the chosen column and does nothing when both guides are empty. Zero, `false` and stored formulas count as filled. Hidden rows participate. The repeated pattern replaces existing cells inside the inferred destination. Escape in the grid can cancel the operation, and a selection or revision change cancels a pending fill. The same merge, validation and write limits apply as when dragging.

The directional fill commands accept an optional `sourceSize` to specify how many source rows or columns to repeat. Down and Right use the leading edge of the command range, and Up and Left use the trailing edge. An explicit source size allows a range of up to 200,000 cells. Formula offsets are relative to the copied source cell. Merged intersections reject the operation.

`sourceRange.copyTo(targetRange, { mode })` supports `all` (the default), `values`, `formulas` and `formats`. An A1 string or rectangle targets the source sheet. To copy to another sheet in the same workbook, pass its `Range`, for example `source.range('A1:B3').copyTo(destination.range('C1:D3'))`. Inside a transaction, obtain both ranges from the scoped workbook. Source and destination must have equal dimensions and no merged-cell intersections. Hidden rows are included by physical range position. Relative references shift with the destination. Unqualified references resolve on the destination sheet, while explicit worksheet qualifiers are preserved. The validated copy commands accept `targetSheetId` for a destination on another worksheet.

Use **Cell actions → Copy to sheet…** to copy the selection to the chosen starting cell on another visible worksheet. The source selection stays in place. The dialog rejects stale revisions and destinations that cannot contain the copied range. **Cancel copy** rolls back an uncommitted copy and retains the destination and mode for retry. Outside a transaction, `copyTo` accepts `{ signal }` for the source read and write. To cancel a copy inside a transaction, pass the signal to `book.transaction`.

`range.fillDown()` and `range.fillUp()` copy the first or last row, respectively, into the other rows. `range.fillRight()` and `range.fillLeft()` copy the first or last column into the other columns. All four copy the source inputs, styles and annotations, adjust relative formula references along the fill direction, and clear destinations whose source cell is empty. A relative reference moved above row 1 or left of column A becomes `#REF!`. Hidden axes are included. Each fill leaves the source cells intact, rejects any merged-cell intersection and stages the fill as one undoable command. All four actions are available in the toolbar. The corresponding commands are `core.cells.fillDown`, `core.cells.fillUp`, `core.cells.fillRight` and `core.cells.fillLeft` with `{ sheetId, range }`.

Outside a transaction, `copyTo` in `all` mode and the four directional fills reject with `BUSY` while another write is awaiting acknowledgement. Retry after the pending write finishes and refresh the selection. Inside a transaction, their commands apply in transaction order to the staged state.

A fill that leaves every destination unchanged keeps the current revision and undo/redo history. This includes one-row vertical fills and one-column horizontal fills. The comparison includes relocated formula inputs, styles, number formats and annotations. Discarding an imported cached formula result also counts as a change.

Pass `{ signal }` to a directional fill, include `signal` in `fillSeries` options, or call `book.execute(command, { signal })` to cancel one request. Cancelling before the head transaction commits rejects with `ABORTED` and preserves the prior saved state. A cancellation received after the head commits returns the committed result. The Worker may need to finish an in-flight storage request before it can stop. Individual commands inside `book.transaction` cannot take a signal because they share one publication boundary.

The **Fill series** dialog offers **Cancel fill** while writing numbers or dates. A successful cancellation keeps the dialog open for retry. Date values and their number formatting publish together. If the operation has already committed, the dialog closes and reports success.

- `values` copies calculated scalar results (including ordinary errors and blanks), retaining destination formatting and annotations. Incomplete `#LIMIT!` calculations abort the operation.
- `formulas` copies inputs, including literal cells and blanks, and adjusts relative/mixed formula references. Destination formatting and annotations remain intact.
- `formats` replaces destination formatting with source formatting, including number formats; an unformatted source clears destination formatting. Values, formulas, notes and links are preserved.

Selective modes capture the workbook revision and source bounds when invoked, read a bounded source snapshot and submit one revision-bound `core.cells.paste` command. Overlap therefore uses original source cells; intervening writes cause `REVISION_CONFLICT`, including writes before the source read completes. Existing read and command working-set limits apply, and one undo restores the operation.

`core.cells.paste` accepts `{ sheetId, cells: [{ row, column, input?, style?, note?, link? }] }`, with at least one of `input`, `style`, `note` or `link` per cell. Optional `note` and `link` accept null to clear the corresponding annotation. Omitted fields are preserved, `style: {}` clears formatting, and input/style changes are committed together. This command rejects any target intersecting a merge. It is the core primitive for structured clipboard support; the HTML clipboard parser and browser paste-special UI use this command.

### HTML clipboard tables

`CanvasGrid.pasteHTML(html, fallbackText?)` and the grid paste event accept one HTML table. HTML takes precedence over plain text when a table is present; non-table HTML uses the plain-text fallback. Text includes entities, tabs and line breaks. Ragged rows are blank-padded. Pasted inputs, supported formats and links commit in one command with undo/redo. Destination notes survive an ordinary HTML paste, and a supported source link replaces the destination link in all-content mode. Absent source formatting clears destination formatting.

The parser uses an inert template. Scripts, styles, embedded documents and templates are excluded from the extracted cell text. A single anchor covering all non-whitespace cell text can contribute a link. Its `href` must be an absolute HTTP, HTTPS or mailto URL accepted by the native link schema. An optional `title` supplies a tooltip up to 1,000 UTF-16 units. Cells with partial, multiple, empty or unsupported anchors contribute text and formatting and retain any destination link. Selective paste modes preserve destination annotations. Supported formatting includes cell-level inline bold, italic, underline, strikethrough, alignment, wrapping, 8–72 px font size with pt conversion, and the supported hex, RGB and named colors. Native styles and structured clipboard accept `strike: true` and `strike: false`. A matching conditional rule can use `strike: false` to turn off a cell's base strikethrough.

HTML paste preserves a typed string when its `data-sheets-value` agrees with the cell text or `sdnum` marks it as text. This retains leading zeros, leading apostrophes and literal strings starting with an equals sign. For supported numeric formats up to 100 characters, Calc's `sdval` and `sdnum` can supply the stored number and format when OpenSheet reproduces the visible cell text from them. This includes supported decimal sections, quoted affixes, scaling, percentages, currency and scientific notation. Other metadata follows the ordinary text path. A cell's legacy `align` attribute can supply left, center or right alignment when CSS omits it. [Calc clipboard verification](verification.md#paste-from-calcs-html-clipboard-flavor-2026-12-03), [custom numbers](verification.md#custom-numbers-in-calc-clipboard-html-2026-12-13).

For ISO `yyyy-mm-dd` cells, HTML paste converts `sdval` from Calc's default date base to the destination workbook's epoch. The converted serial must reproduce the displayed date and preserve any fractional day exactly. Mismatched metadata and dates before the destination epoch retain their visible text. [ISO date verification](verification.md#iso-dates-in-calc-clipboard-html-2026-12-05).

For an ordinary HTML table, all-content paste preserves nonoverlapping `rowspan` and `colspan` cells within each group of explicit rows. A zero rowspan extends to the end of its row group. Covered cells contribute blank inputs and the anchor contributes the cell contents and formatting. A tiled paste creates the same merges in each copy. Selective paste uses the same rectangular slots and creates no merges. Multiple or nested tables, overlapping spans, spans beyond a row group, and intersections with destination merges are rejected atomically. Existing paste and worksheet merge limits apply. Read-only grids ignore the operation.

The `core.cells.pasteTile` command accepts optional `merges` in source-tile coordinates. A merge must fit within the tile, cover at least two cells and have explicit blank inputs in its covered slots. A `null` entry in the tile's `cells` array leaves the destination slot untouched in each copy. Every slot belonging to a new merge must contain a paste cell. The Worker validates the full destination and commits its cells and merge metadata together.

### Paste-special interface

Open **Cell actions → Paste special → Paste from keyboard…** in the playground. Paste into the focused capture box, choose a mode, then apply. Enable **Transpose rows and columns** to turn the clipboard's first row into the first column and so on. **Cancel paste** requests cancellation while the paste is pending. If the write rolls back, the dialog keeps the captured clipboard and options and returns focus to Apply. If the write already committed, the dialog reports success. The target and workbook revision are captured when opening the dialog; changes made while it is open cause a conflict instead of overwriting newer data. Read-only mode disables capture and apply. A bounded plain-text preview never renders clipboard markup.

The renderer's `pasteClipboard`, `pasteText` and `pasteHTML` helpers accept `{ signal }` in their options. An already aborted signal rejects before parsing the clipboard. After parsing, cancellation targets the paste command. Text and HTML parsing are synchronous and run before dispatch.

The renderer exports `pasteClipboard(book, selection, { text, html? }, { mode?, baseRevision?, transpose?, skipBlanks? })`, returning the destination selection. Modes are `all` (default), `values`, `formulas` and `formats`. Values mode interprets scalar text but keeps leading-`=` text literal and preserves a leading apostrophe in external text and HTML; it cannot evaluate external formulas to recover their cached result. Formula mode copies supplied inputs verbatim, without source-relative relocation because external text/HTML carries no trusted source coordinates. Values/formula modes preserve destination formatting. Formats mode requires an HTML table, replaces supported formatting, and preserves destination inputs and annotations. Normal HTML parsing limitations apply. Internal reference-aware source copying remains available through `Range.copyTo(..., { mode })`.

All three renderer paste helpers accept `transpose: true` for any paste mode. The existing exact-multiple tiling rule uses the transposed dimensions. All-content HTML paste swaps row and column spans and moves covered cell styles and annotations with their slots. Structured formulas use their original source coordinates and the actual destination cell for the usual copy offset. Absolute axes stay fixed. Formula references do not exchange their row and column axes. Bounds, validation and the commit apply to the transposed rectangle as a single paste. [Verification](verification.md#transposing-clipboard-pastes-2026-12-13).

**Skip blanks** in Paste special and `skipBlanks: true` on the paste helpers preserve the destination cell, including formatting, notes and links, wherever the source input is blank. Explicit empty strings, whitespace, zero and false are still pasted. A structured formula that returns empty text contributes its captured empty string in values mode. All-content paste writes a source merge as a unit, including blank covered slots and their metadata. An existing destination merge can intersect the selected rectangle when every overlapping tile slot is skipped. Bounds and revision checks still apply to an entirely skipped paste, which leaves the revision and redo history intact. [Verification](verification.md#skipping-blank-clipboard-cells-2026-12-13).

Image/file-only clipboard events are ignored by the grid. The Paste special dialog reports unsupported data and discards any previously captured payload, preventing an empty or stale paste.

HTML text extraction preserves explicit BR line breaks and separates paragraph/div/list/preformatted/heading block boundaries, without adding a trailing synthetic newline. Embedded SVG, MathML, canvas, audio and video subtrees are excluded from text along with scripts/styles/frames/templates. Traversal is iterative, with no recursive call stack or sibling-sized queue. The 32,768-character text limit counts the resulting cell text; a removed trailing block separator does not consume that limit.

### Structured clipboard copies

`copyClipboard(range)` from the renderer, also exposed as `CanvasGrid.copyClipboard()`, returns `{ text, html }` from bounded reads tied to one workbook revision. Text is formatted TSV for other applications. HTML contains escaped display text and basic CSS, standard anchors for linked text, and a versioned OpenSheet cell payload with validated input, captured scalar value, complete supported style and source coordinates. The normal grid copy event publishes both MIME representations through promise-backed ClipboardItems when available. Platforms without rich clipboard writing fall back to text. If the clipboard write fails, the error is reported without waiting for the workbook read, and cancellation is requested for that read. An in-flight IndexedDB request may still need to settle before the Worker can stop; any later failure is observed. Grid cut uses the same rich payload, including for complete merged ranges, and clears their source inputs after clipboard acceptance. When structured HTML exceeds its size limit, cut supplies the complete bounded TSV with an empty HTML representation.

`CanvasGrid.selectionVersion` is a read-only, per-grid counter for guarding asynchronous selection updates. It advances when a selection is set, including setting the same coordinates again, and when a structural change transforms it. Compare both the grid identity and the counter before applying a delayed selection; it is not a workbook revision or a persistent identifier.

On OpenSheet paste, all/formula modes relocate relative and mixed references from copied coordinates. Values mode uses captured scalar values, including errors and blanks, even if the source has since changed. Formats mode preserves destination input and uses the copied supported style, including number formats. Normal structured paste copies source notes and links, including explicit clearing when absent at the source. Selective values, formula and formats modes retain destination annotations. Version 1 remains the format for unmerged selections, and legacy payloads with omitted annotation fields preserve the corresponding target annotation.

Structured copy requires the selection to contain every merge it intersects. Complete merges use version 2 with standard HTML spans and a record for any covered cell's stored style, note or link. All-content paste recreates the merges and restores that metadata. Selective paste uses the corresponding rectangular slots. Validation of the cell schema, origin bounds, rectangular shape and version happens before dispatch. Covered metadata must address distinct covered slots. Rich copy rejects incomplete `#LIMIT!` calculations and HTML over the 2 MiB character limit, and inherits the bounded range-read limit.

External applications may strip custom data attributes; the remaining HTML then follows the external-table text/style profile, without source-relative formula reconstruction. Native cross-application preservation has not yet been established. The core now re-exports `offsetFormula(expression, rowDelta, columnDelta)` for reference-aware integrations without a renderer-to-formula package dependency. For repeated relocation of one expression, `@opensheetjs/formula` also exports `createFormulaOffsetter(expression)`, which parses once and returns a `(rowDelta, columnDelta) => string` function with the same reference-boundary behavior.

Generated HTML marks displayed text with `sdnum` and supplies `sdval` and `sdnum` for supported numeric and ISO date formats. Custom numeric codes keep their quoted literals and section separators. ISO date hints use Calc's default date base. Dates that cannot round-trip exactly, including the fictional 1900 leap day, carry a text hint. [Calc readback](verification.md#calc-readback-of-opensheet-clipboard-html-2026-12-03), [custom numbers](verification.md#custom-numbers-in-calc-clipboard-html-2026-12-13), [ISO date verification](verification.md#iso-dates-in-calc-clipboard-html-2026-12-05).

Structured copies record the source workbook's date system. When it differs from the destination, paste converts numeric inputs with supported calendar-date and date-and-time formats. Values-only paste also converts captured formula results with those formats. Formulas pasted as formulas keep their usual relative-reference behavior and recalculate in the target workbook. Elapsed times, time-only formats and other numbers retain their serials. Formats-only paste applies styles to existing destination values. A calendar value outside the target epoch or one whose displayed time would change rejects the entire paste. Older clipboard payloads without a date-system field carry their original numbers. [Cross-epoch verification](verification.md#structured-clipboard-dates-across-workbook-epochs-2026-12-05).

Structured annotations use the same plain-text note and HTTP/HTTPS/mailto link validation as native cells. An unsafe target or oversized note in the structured representation rejects the whole clipboard matrix. Ordinary HTML carries links through the bounded anchor profile and leaves notes to the structured representation.

`isSupportedNumberFormat(code)` identifies the conservative numeric/date/time display profile. Unsupported codes can still be stored and exported, but their rendered display may be approximate. XLSX imports report those cases; the profile is not full Excel SSF compatibility.
