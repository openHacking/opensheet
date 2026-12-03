import { chromium, firefox, webkit } from '@playwright/test';
import { createWorkbookFile } from '../packages/core/dist/index.js';
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { cpus, totalmem, release } from 'node:os';
import { localBuildFingerprint, sourceFingerprint } from './benchmark-fingerprint.mjs';

const [output, engine = 'chromium', url = 'http://127.0.0.1:5186/'] = process.argv.slice(2);
const browsers = { chromium, firefox, webkit };
if (!output || !Object.hasOwn(browsers, engine))
  throw new Error(
    'Usage: node scripts/production-read-workloads.mjs NEW_REPORT [BROWSER] [PREVIEW_URL]',
  );
const target = new URL(url);
target.hash = 'budget';
const dist = 'apps/playground/dist';

async function verifyAssets() {
  const hash = (bytes) => createHash('sha256').update(bytes).digest('hex');
  const files = [
    'index.html',
    ...readdirSync(dist + '/assets')
      .sort()
      .map((file) => 'assets/' + file),
  ];
  return Promise.all(
    files.map(async (file) => {
      const response = await fetch(new URL(file, target), { signal: AbortSignal.timeout(10_000) });
      if (!response.ok) throw new Error('Missing served file ' + file);
      const sha256 = hash(new Uint8Array(await response.arrayBuffer()));
      if (sha256 !== hash(readFileSync(dist + '/' + file)))
        throw new Error('Served build mismatch for ' + file);
      return { file, sha256 };
    }),
  );
}

const cases = ['dense', 'sparse', 'strings', 'strings-with-row-metadata'];
const rounds = 3;
const rows = 512;
const columns = 32;
const sheetRows = 16_384;
const report = {
  startedAt: new Date().toISOString(),
  engine,
  url: target.href,
  commit: execFileSync('git', ['rev-parse', 'HEAD'], { encoding: 'utf8' }).trim(),
  source: sourceFingerprint(),
  build: localBuildFingerprint(),
  host: {
    node: process.version,
    cpu: cpus()[0]?.model,
    memoryBytes: totalmem(),
    platform: process.platform,
    arch: process.arch,
    release: release(),
  },
  scope:
    'Headless local production preview with opt-in Worker timing. Fresh context per fixture; fixture order rotates by round. Reopen includes closing and attaching the editor to an empty landing sheet. Cold and repeat reads cover the other sheet and verify every cell. Timings exclude result verification and are not paint, heap or physical disk measurements.',
  rows,
  columns,
  sheetRows,
  cases,
  samples: [],
};
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');

let browser;
try {
  report.assets = await verifyAssets();
  browser = await browsers[engine].launch();
  report.browser = browser.version();
  for (let round = 0; round < rounds; round++)
    for (const workload of cases.slice(round).concat(cases.slice(0, round))) {
      const context = await browser.newContext();
      try {
        const input = createWorkbookFile({
          sheets: [
            { name: 'Landing', rows: 64, columns },
            { name: 'Data', rows: sheetRows, columns },
          ],
        });
        if (workload === 'strings-with-row-metadata')
          input.sheets[1].rows.meta = Object.fromEntries(
            Array.from({ length: sheetRows }, (_, i) => [
              String(i),
              { size: 24 + (i % 7), hidden: i % 13 === 0 },
            ]),
          );
        const page = await context.newPage();
        await page.goto(target.href);
        await page.waitForFunction(() => !!window.opensheet?.selection.get());
        const sample = await page.evaluate(
          async ({ input, rows, columns, sheetRows, workload }) => {
            const app = window.opensheet;
            await app.load(input);
            const [, sheet] = app.getWorkbook().getSheets();
            const range = { startRow: 0, endRow: rows, startColumn: 0, endColumn: columns };
            const sparse = workload === 'sparse';
            const strings = workload.startsWith('strings');
            const hasMetadata = workload === 'strings-with-row-metadata';
            const expectedAt = (row, column) => {
              const index = row * columns + column;
              if (sparse && row % 128 >= 16) return null;
              if (strings)
                return (
                  '条目-' +
                  index.toString(36).padStart(6, '0') +
                  '-' +
                  String.fromCharCode(65 + (index % 26)).repeat(96)
                );
              return index * 2 + 1;
            };
            await sheet
              .range(range)
              .setValues(
                Array.from({ length: rows }, (_, row) =>
                  Array.from({ length: columns }, (_, column) => expectedAt(row, column)),
                ),
              );
            const id = app.getWorkbook().id;
            const timings = [];
            const start = performance.now();
            await app.open(id, {
              onOperationTiming: (timing) => {
                if (timing.method === 'read') timings.push(timing);
              },
            });
            const reopenMs = performance.now() - start;
            const book = app.getWorkbook();
            const data = book.getSheets()[1];
            const rowMetadata = book.metadata.sheets.find(({ id }) => id === data.id).rows;
            const metadataEntries = Object.keys(rowMetadata).length;
            if (metadataEntries !== (hasMetadata ? sheetRows : 0))
              throw new Error('Unexpected row metadata count: ' + metadataEntries);
            if (hasMetadata)
              for (let row = 0; row < sheetRows; row++) {
                const meta = rowMetadata[row];
                if (meta.size !== 24 + (row % 7) || !!meta.hidden !== (row % 13 === 0))
                  throw new Error('Wrong row metadata at ' + row);
              }

            const pageCount = rows / 64;
            const storedPages = sparse ? pageCount / 2 : pageCount;
            const read = async (cold) => {
              timings.length = 0;
              const started = performance.now();
              const values = await data.range(range).getValues();
              const elapsedMs = performance.now() - started;
              const matches = timings.filter(
                ({ read }) =>
                  read && read.cacheHits + read.cacheMisses + read.absentPages === pageCount,
              );
              if (matches.length !== 1)
                throw new Error('Expected a single range RPC, got ' + matches.length);
              const [timing] = matches;
              const trace = timing.read;
              if (
                trace.cacheMisses !== (cold ? storedPages : 0) ||
                trace.cacheHits !== (cold ? 0 : storedPages) ||
                trace.absentPages !== pageCount - storedPages ||
                trace.formula
              )
                throw new Error(
                  'Unexpected page trace for ' + workload + ': ' + JSON.stringify(trace),
                );

              if (values.length !== rows) throw new Error('Wrong row count');
              for (let row = 0; row < rows; row++) {
                if (values[row].length !== columns) throw new Error('Wrong column count at ' + row);
                for (let column = 0; column < columns; column++)
                  if (values[row][column] !== expectedAt(row, column))
                    throw new Error('Wrong cell at ' + row + ', ' + column);
              }
              return { elapsedMs, timing };
            };
            const cold = await read(true);
            const repeat = await read(false);
            return {
              reopenMs,
              verifiedCells: rows * columns * 2,
              populatedCells: sparse ? (rows / 128) * 16 * columns : rows * columns,
              metadataEntries,
              cold,
              repeat,
            };
          },
          { input, rows, columns, sheetRows, workload },
        );
        report.samples.push({ round: round + 1, workload, ...sample });
      } catch (error) {
        report.samples.push({ round: round + 1, workload, error: String(error) });
        throw error;
      } finally {
        await context.close();
        save();
      }
    }
  if (
    JSON.stringify(await verifyAssets()) !== JSON.stringify(report.assets) ||
    JSON.stringify(localBuildFingerprint()) !== JSON.stringify(report.build)
  )
    throw new Error('Production build changed during the run');
  report.completed = true;
} catch (error) {
  report.error = String(error);
  throw error;
} finally {
  await browser?.close();
  save();
}
