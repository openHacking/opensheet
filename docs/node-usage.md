# Node and headless use

The pure file and formula utilities can run in Node without a DOM, browser Worker or IndexedDB. A full editable `Workbook` is different: its default implementation uses a browser module Worker, IndexedDB, Web Locks and BroadcastChannel. Node does not provide that complete browser environment by default, and OpenSheet does not currently provide or support a Node persistence adapter. Importing the package in Node does not imply that `createWorkbook()` will work there.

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

[headless.ts](../examples/headless.ts) demonstrates the editable asynchronous workbook API with a browser runtime. The stock engine runs in a module Worker and uses IndexedDB and Web Locks, with BroadcastChannel available to the workbook host. A browser host can supply `workerFactory` to locate an engine Worker emitted at a custom URL. The injected Worker must support the workbook protocol and have access to the engine's required browser facilities. [Bundling and storage options](api.md).

The [isolated consumer check](../scripts/node-consumer-acceptance.mjs) packs core and formula, installs them in a temporary project, and reinstalls offline with a frozen consumer lock. It exercises both examples, JSON formula results and batched reads, a schema-6 named formula, an OSB6 backup with gzip pages, and rejection of a corrupted page and a corrupted full backup. It also checks package resolution, the absent browser globals and the missing editable runtime error. Reproduce after `pnpm build` with `node scripts/node-consumer-acceptance.mjs benchmarks/NEW-REPORT.json`. This defaults to a cached first install. Pass `--online` to resolve the first install from the registry, as the Node 22 CI job does. CI retains the report and lockfile. [Clean-cache run](../benchmarks/node-consumer-cold-cache-2026-12-03.json), [Node 22.19 run](../benchmarks/node-consumer-binary-2026-12-03.json), [Node 24.22 run](../benchmarks/node-consumer-binary-2026-12-03-node24.json).
