import { chromium, firefox, webkit } from '@playwright/test';
import { createWorkbookFile } from '../packages/core/dist/index.js';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { arch, platform, cpus, totalmem, release } from 'node:os';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { sourceFingerprint, localBuildFingerprint } from './benchmark-fingerprint.mjs';

const option = (name, fallback) =>
  process.argv.find((arg) => arg.startsWith(`--${name}=`))?.slice(name.length + 3) ?? fallback;
const rows = Number(option('rows', '10000'));
const rounds = Number(option('rounds', '3'));
const formulaOnly = option('formula-only', 'false') === 'true';
const crossSheet = option('cross-sheet', 'false') === 'true';
const browserName = option('browser', 'chromium');
const browsers = new Map(Object.entries({ chromium, firefox, webkit }));
const browserType = browsers.get(browserName);
if (!browserType) throw new Error('Use --browser=chromium, firefox or webkit');
if (
  !Number.isSafeInteger(rows) ||
  rows < 100 ||
  rows > 50000 ||
  !Number.isSafeInteger(rounds) ||
  rounds < 1 ||
  rounds > 10
)
  throw new Error('Use 100–50000 rows and 1–10 rounds');
const output = resolve(option('output', 'benchmarks/data-operations.json'));
const dist = option('build-directory', 'apps/playground/dist');
const report = {
  startedAt: new Date().toISOString(),
  rows,
  columns: 4,
  rounds,
  formulaOnly,
  crossSheet,
  browser: browserName,
  url: option('url', 'http://127.0.0.1:5186/'),
  sourceCommit: execFileSync('git', ['rev-parse', 'HEAD'], { encoding: 'utf8' }).trim(),
  sourceDirty: Boolean(execFileSync('git', ['status', '--porcelain'], { encoding: 'utf8' }).trim()),
  sourceFingerprint: sourceFingerprint(),
  localBuildFingerprint: localBuildFingerprint(dist),
  platform: platform(),
  arch: arch(),
  osRelease: release(),
  node: process.version,
  hardware: { cpu: cpus()[0]?.model, logicalCores: cpus().length, memoryBytes: totalmem() },
  powerMode: option('power-mode', 'unrecorded'),
  headless: true,
  limitations:
    'Formula key wall time is included in sort-runs and includes awaited page reads. Main-document frame/heap samples exclude Worker memory. No performance threshold is applied.',
  results: [],
};
mkdirSync(dirname(output), { recursive: true });
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');
let browser;
try {
  const assets = readdirSync(join(dist, 'assets'));
  const workers = assets.filter((file) => /^engine\.worker-.*\.js$/.test(file));
  const entries = assets.filter((file) => /^index-.*\.js$/.test(file));
  if (workers.length !== 1 || entries.length !== 1)
    throw new Error('Expected a single built application entry and engine Worker');
  const verifiedAssets = ['index.html', `assets/${entries[0]}`, `assets/${workers[0]}`];
  const assetDigests = {};
  for (const file of verifiedAssets) {
    const bytes = readFileSync(join(dist, file));
    const response = await fetch(new URL(file, report.url), {
      signal: AbortSignal.timeout(10_000),
    });
    if (!response.ok || !bytes.equals(Buffer.from(await response.arrayBuffer())))
      throw new Error(`Production asset mismatch: ${file}`);
    assetDigests[file] = createHash('sha256').update(bytes).digest('hex');
  }
  report.verifiedAssets = verifiedAssets;
  report.assetDigests = assetDigests;
  browser = await browserType.launch();
  report.browserVersion = browser.version();
  for (let round = 1; round <= rounds; round++) {
    const context = await browser.newContext({ viewport: { width: 1280, height: 800 } });
    try {
      const page = await context.newPage();
      await page.goto(report.url);
      await page.waitForFunction(
        () => !!window.opensheet && !document.querySelector('#scene-select').disabled,
      );
      const result = await page.evaluate(
        async ({ rows, file, formulaOnly, crossSheet }) => {
          const app = window.opensheet;
          await app.load(file);
          let book = app.getWorkbook(),
            sheet = book.getSheets()[0];
          const sortPhases = [];
          book.onProgress((progress) => {
            if (progress.phase.startsWith('sort-') && progress.elapsedMs !== undefined)
              sortPhases.push(progress);
          });
          const timings = {},
            frames = [];
          let previous = performance.now(),
            active = true,
            frameId;
          const tick = (now) => {
            frames.push(now - previous);
            previous = now;
            if (active) frameId = requestAnimationFrame(tick);
          };
          frameId = requestAnimationFrame(tick);
          const timed = async (name, action) => {
            const start = performance.now();
            const result = await action();
            timings[name] = performance.now() - start;
            return result;
          };
          const assert = (condition, message) => {
            if (!condition) throw new Error(message);
          };
          const source = Array.from({ length: rows }, (_, i) => [i % 11, (i * 17) % 97, i]);
          const expected = source.map((row) => [...row, row[1] * 2]);
          const sorted = expected
            .map(([key, value, id, formula]) => [key, value, id, crossSheet ? -formula : formula])
            .sort((a, b) => a[0] - b[0] || b[3] - a[3] || a[2] - b[2]);
          const rowIds = [...book.sheetData(sheet.id).rowOrder];
          const sortRange = `A1:D${rows}`;
          const keys = [
            { column: 0, direction: 'asc' },
            { column: 3, direction: 'desc' },
          ];
          const filter = {
            mode: 'all',
            headerRows: 0,
            criteria: [
              ...(!formulaOnly ? [{ column: 0, operator: 'eq', value: 3 }] : []),
              { column: 3, operator: 'gte', value: 100 },
            ],
          };
          const sortedFilter = crossSheet
            ? {
                ...filter,
                criteria: [
                  ...filter.criteria.slice(0, -1),
                  { column: 3, operator: 'lte', value: -100 },
                ],
              }
            : filter;
          const hidden = (data) =>
            data.flatMap((row, i) =>
              (formulaOnly || row[0] === 3) && Math.abs(row[3]) >= 100 ? [] : [i],
            );
          try {
            await timed('populateMs', async () => {
              await sheet.range(`A1:C${rows}`).setValues(source);
              if (crossSheet)
                await book
                  .getSheets()[1]
                  .range('A1')
                  .setValues([[2]]);
              await sheet
                .range(`D1:D${rows}`)
                .setFormulas(
                  source.map((_, i) => [`B${i + 1}*${crossSheet ? 'Rates!$A$1' : '2'}`]),
                );
            });
            await timed('filterMs', () => sheet.setFilter(filter));
            assert(
              JSON.stringify(book.filteredRows(sheet.id)) === JSON.stringify(hidden(expected)),
              'Initial filter mismatch',
            );
            await timed('clearFilterMs', () => sheet.setFilter(null));
            const revision = book.revision;
            await timed('formulaMultiSortMs', () =>
              crossSheet
                ? book.transaction({ label: 'Cross-sheet sort' }, async (tx) => {
                    await tx
                      .getSheets()[1]
                      .range('A1')
                      .setValues([[-2]]);
                    await tx.getSheets()[0].sort(sortRange, keys);
                  })
                : sheet.sort(sortRange, keys),
            );
            assert(book.revision === revision + 1, 'Sort did not publish exactly one revision');
            assert(
              sortPhases.map(({ phase }) => phase).join(',') ===
                'sort-runs,sort-merge,sort-output' &&
                sortPhases.every(
                  ({ completed, total, elapsedMs }) =>
                    completed === rows &&
                    total === rows &&
                    Number.isFinite(elapsedMs) &&
                    elapsedMs >= 0,
                ) &&
                sortPhases[0].sortKeyCalculation?.count === rows &&
                Number.isFinite(sortPhases[0].sortKeyCalculation.elapsedMs) &&
                sortPhases[0].sortKeyCalculation.elapsedMs >= 0 &&
                sortPhases[0].sortKeyCalculation.elapsedMs <= sortPhases[0].elapsedMs,
              'Incomplete sort phase timing or formula key count',
            );
            const verify = async (data) => {
              assert(
                JSON.stringify(book.sheetData(sheet.id).rowOrder) === JSON.stringify(rowIds),
                'Sort changed row identities',
              );
              for (let start = 0; start < rows; start += 4096) {
                const end = Math.min(start + 4096, rows);
                const actual = await sheet
                  .range({ startRow: start, endRow: end, startColumn: 0, endColumn: 4 })
                  .getValues();
                assert(
                  JSON.stringify(actual) === JSON.stringify(data.slice(start, end)),
                  `Full-cell verification mismatch at row ${start}`,
                );
              }
            };
            await timed('sortedVerificationMs', () => verify(sorted));
            await timed('sortedFilterMs', () => sheet.setFilter(sortedFilter));
            assert(
              JSON.stringify(book.filteredRows(sheet.id)) === JSON.stringify(hidden(sorted)),
              'Sorted filter mismatch',
            );
            await timed('undoMs', async () => {
              await book.undo();
              await book.undo();
            });
            await verify(expected);
            assert(book.filteredRows(sheet.id).length === 0, 'Undo filter mismatch');
            if (crossSheet)
              assert(
                (await book.getSheets()[1].range('A1').getValues())[0][0] === 2,
                'Undo rate mismatch',
              );
            await timed('redoMs', async () => {
              await book.redo();
              await book.redo();
            });
            await verify(sorted);
            const id = book.id;
            await timed('reopenMs', () => app.open(id));
            book = app.getWorkbook();
            sheet = book.getSheets()[0];
            await timed('reopenedVerificationMs', () => verify(sorted));
            if (crossSheet)
              assert(
                (await book.getSheets()[1].range('A1').getValues())[0][0] === -2,
                'Reopen rate mismatch',
              );
            assert(
              JSON.stringify(book.filteredRows(sheet.id)) === JSON.stringify(hidden(sorted)),
              'Reopened filter mismatch',
            );
            const stats = await book.storageStats();
            assert(stats.bytes <= stats.budgetBytes, 'Storage budget exceeded');
            const orderedFrames = [...frames].sort((a, b) => a - b);
            return {
              timings,
              sortPhases,
              verifiedCells: rows * 4,
              verification: 'passed',
              storage: stats,
              frameSamples: frames,
              frameP95Ms: orderedFrames[Math.floor(orderedFrames.length * 0.95)] ?? null,
              sampledMainHeapBytes: performance.memory?.usedJSHeapSize ?? null,
            };
          } finally {
            active = false;
            cancelAnimationFrame(frameId);
          }
        },
        {
          rows,
          formulaOnly,
          crossSheet,
          file: createWorkbookFile({
            sheets: [
              { name: 'Data operations', rows, columns: 4 },
              ...(crossSheet ? [{ name: 'Rates', rows: 1, columns: 1 }] : []),
            ],
          }),
        },
      );
      report.results.push({ round, ...result });
      save();
      process.stdout.write(
        JSON.stringify({ round, timings: result.timings, verification: result.verification }) +
          '\n',
      );
    } finally {
      await context.close();
    }
  }
  report.finishedAt = new Date().toISOString();
  save();
} catch (error) {
  report.error = String(error);
  save();
  throw error;
} finally {
  await browser?.close();
}
