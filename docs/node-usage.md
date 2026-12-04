# Node and headless use

The pure file and formula utilities can run in Node without a DOM, browser Worker or IndexedDB. A full editable `Workbook` is different: its default implementation uses a browser module Worker, IndexedDB, Web Locks and BroadcastChannel. Node does not provide that complete browser environment by default, and OpenSheet does not currently provide or support a Node persistence adapter. Importing the package in Node does not imply that `createWorkbook()` will work there.

| Task | Entry point | Runtime requirements |
| --- | --- | --- |
| Evaluate supported formulas or read native JSON | Formula package or core `FileReader` | Node 22+ or a browser. JSON must already be parsed for `FileReader`. |
| Inspect or verify a native binary backup | Core `BinaryReader` or `verifyBinary` | `Blob` and support for the backup's compression. The file-backed example uses Node 22.17+. |
| Edit and save an asynchronous workbook without a grid | Core `createWorkbook` and `openWorkbook` | A browser host with BroadcastChannel and a module Worker with IndexedDB and Web Locks. Use a supported origin such as HTTPS or localhost. |

With `@opensheetjs/core` installed in a Node 22 or newer project, copy [node-file-reader.mjs](../examples/node-file-reader.mjs) into that project and run:

```sh
node node-file-reader.mjs ./workbook.json 'Sheet1' 'A1:C10'
```

The input is an OpenSheet native **JSON** workbook in schema 3–6. The example validates the file, selects a sheet by name, evaluates the requested range and prints JSON. It rejects ranges over 10,000 cells as an example-specific limit. Formula results follow OpenSheet's supported formula semantics and may contain error objects. `FileReader` is read-only and `dispose()` clears its calculation and page caches.

This example reads and parses the entire JSON file before validation. The reader's bounded page cache is not a bound on the input object, metadata, formula work or process memory. Use only files appropriate for the available memory and separately bound untrusted inputs. For native binary metadata and page access, see `BinaryReader`; do not pass binary files to this JSON example.

For larger rectangles, use the synchronous `range.batches({ maxCells: 4096 })` iterator and consume each batch before requesting the next. Each batch is at most the configured cell count, but formula caches, the already materialized JSON and batches retained by the caller remain outside that limit. See the [API guide](api.md) for bounds and display options.

## Inspect or verify a binary backup

Copy [node-binary-backup.mjs](../examples/node-binary-backup.mjs) into the project. On Node 22.17 or newer it uses the stable `fs.openAsBlob()` API to keep the backup on disk while reading it. Keep the file unchanged throughout the operation. [Node file-backed Blob documentation](https://nodejs.org/docs/latest-v22.x/api/fs.html#fsopenasblobpath-options).

```sh
node node-binary-backup.mjs ./backup.opensheet
node node-binary-backup.mjs ./backup.opensheet 0
```

The first command runs `verifyBinary` and prints the workbook ID and counts of sheets, pages and cells after every page passes. The second validates the metadata and directory, then reads only the requested zero-based page, checks its framing and checksum, and prints its location and decoded size. A successful page read leaves the other pages uninspected. Verification retains metadata, directory and index data in memory, and a page read allocates the requested page. The checks detect structural corruption. Use a trusted digest or manifest when you need to establish provenance or completeness. [Binary API and limits](api.md#native-json-and-binary-io).

## Run an editable workbook without an editor

Copy [headless.ts](../examples/headless.ts) into a browser project with `@opensheetjs/core` installed. Bundle it from a browser module such as `main.ts` and use that module from an HTML page. The example returns the calculated total, workbook ID, database, and revision before and after reopening. Each call creates a new saved workbook in the example database.

```ts
import { runHeadlessExample } from './headless';

const workerUrl = new URL('./workers/revenue-engine.js', import.meta.url);
console.log(await runHeadlessExample(workerUrl));
```

Serve the separately bundled engine Worker at that URL relative to the emitted `main.js`. Bundle it from the same installed core version as the host. The following esbuild commands produce both files.

```sh
esbuild main.ts --bundle --format=esm --platform=browser --target=es2022 --outfile=dist/main.js
esbuild node_modules/@opensheetjs/core/dist/engine.worker.js --bundle --format=esm --platform=browser --target=es2022 --outfile=dist/workers/revenue-engine.js
```

Use `workerFactory` with both creation and reopening. It returns a fresh module Worker for each workbook instance. `close()` releases that instance's Worker and writer lock while keeping saved data available under the same workbook ID and `database`. The factory configures the Worker URL. The stock Worker still uses browser IndexedDB and Web Locks, and the caller still needs a working global BroadcastChannel. The editable API has no public storage or channel factory. Server-side code can import the example, with execution deferred until the browser starts. [Runtime and restricted-context evidence](runtime-capabilities.md).

## Verify installed packages

The [isolated consumer check](../scripts/node-consumer-acceptance.mjs) packs core and formula, installs them in a temporary project, and reinstalls offline with a frozen consumer lock. It exercises both examples, JSON formula results and batched reads, a schema-6 named formula, an OSB6 backup with gzip pages, and rejection of a corrupted page and a corrupted full backup. It also checks package resolution, the absent browser globals and the missing editable runtime error. Reproduce after `pnpm build` with `node scripts/node-consumer-acceptance.mjs benchmarks/NEW-REPORT.json`. This defaults to a cached first install. Pass `--online` to resolve the first install from the registry, as the Node 22 CI job does. CI retains the report and lockfile. [Clean-cache run](../benchmarks/node-consumer-cold-cache-2026-12-03.json), [Node 22.19 run](../benchmarks/node-consumer-binary-2026-12-03.json), [Node 24.22 run](../benchmarks/node-consumer-binary-2026-12-03-node24.json).

The installed browser fixture bundles `headless.ts` and the engine Worker separately. Chromium, Firefox and WebKit each open the workbook with the custom Worker URL, save the calculation and reopen it as a writer. Run `node scripts/esbuild-consumer-acceptance.mjs NEW_REPORT.json` after `pnpm build` and the Playwright browser install. The fixture uses the documented Zod jitless shim for strict CSP on its page and Worker responses. [Verification and raw report](verification.md#installed-headless-workbook-and-node-file-utilities-2026-12-04).
