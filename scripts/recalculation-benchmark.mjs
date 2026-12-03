import { chromium, firefox, webkit } from '@playwright/test';
import { createWorkbookFile } from '../packages/core/dist/index.js';
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { cpus, totalmem, platform, arch, release } from 'node:os';
import { sourceFingerprint, localBuildFingerprint } from './benchmark-fingerprint.mjs';

const [output, engine = 'chromium', url = 'http://127.0.0.1:5173/', size = '128'] = process.argv
  .slice(2)
  .filter((argument) => argument !== '--verify-build');
const verifyBuild = process.argv.includes('--verify-build');
const rows = Number(size);
const chainDepth = 128;
if (
  !output ||
  !['chromium', 'firefox', 'webkit'].includes(engine) ||
  !Number.isSafeInteger(rows) ||
  rows < chainDepth ||
  rows > 2048 ||
  rows % chainDepth
)
  throw new Error(
    'Usage: node scripts/recalculation-benchmark.mjs NEW_REPORT [chromium|firefox|webkit] [URL] [ROWS as a multiple of 128, up to 2048] [--verify-build]',
  );
const target = new URL(url);
target.hash = 'budget';
const chains = rows / chainDepth;
const lastColumn = String.fromCharCode(64 + chains);
const distribution = 'apps/playground/dist';
async function verifyServedBuild() {
  const hash = (bytes) => createHash('sha256').update(bytes).digest('hex');
  const files = [
    'index.html',
    ...readdirSync(`${distribution}/assets`)
      .sort()
      .map((name) => `assets/${name}`),
  ];
  return Promise.all(
    files.map(async (file) => {
      const response = await fetch(new URL(file, target), { signal: AbortSignal.timeout(10_000) });
      if (!response.ok) throw new Error(`Cannot fetch built asset: ${file}`);
      const sha256 = hash(new Uint8Array(await response.arrayBuffer()));
      if (sha256 !== hash(readFileSync(`${distribution}/${file}`)))
        throw new Error(`Served asset differs from local build: ${file}`);
      return { file, sha256 };
    }),
  );
}
const report = {
  protocol: 2,
  startedAt: new Date().toISOString(),
  engine,
  rows,
  chains,
  chainDepth,
  sourceFingerprint: sourceFingerprint(),
  localBuildFingerprint: localBuildFingerprint(),
  node: process.version,
  hardware: { cpu: cpus()[0]?.model, logicalCores: cpus().length, memoryBytes: totalmem() },
  platform: { platform: platform(), arch: arch(), release: release() },
  powerMode: 'unrecorded',
  url: target.href,
  scope:
    'Headless browser, served application; acknowledged edits and full output reads are separate. No Worker memory, internal phase attribution or cross-device acceptance.',
  servedArtifacts: null,
  rounds: [],
};
const save = (options) => writeFileSync(output, JSON.stringify(report, null, 2) + '\n', options);
save({ flag: 'wx' });
let browser;
try {
  if (verifyBuild) report.servedArtifacts = await verifyServedBuild();
  browser = await { chromium, firefox, webkit }[engine].launch();
  report.browser = browser.version();
  for (let round = 0; round < 3; round++) {
    const context = await browser.newContext();
    try {
      const page = await context.newPage();
      await page.goto(target.href);
      await page.waitForFunction(() => !!window.opensheet?.selection.get());
      const result = await page.evaluate(
        async ({ file, rows, chains, chainDepth, lastColumn }) => {
          const app = window.opensheet;
          await app.load(file);
          const book = app.getWorkbook();
          const [source, fan, chain, overlap] = book.getSheets();
          await source.range('A1:A64').setValues(Array.from({ length: 64 }, () => [1]));
          await fan
            .range(`A1:B${rows}`)
            .setFormulas(Array.from({ length: rows }, (_, i) => [`Source!$A$1+${i}`, `${i}+1000`]));
          await chain
            .range(`A1:${lastColumn}${chainDepth}`)
            .setFormulas(
              Array.from({ length: chainDepth }, (_, row) =>
                Array.from({ length: chains }, (_, column) =>
                  row
                    ? `${String.fromCharCode(65 + column)}${row}+1`
                    : `Source!$A$1+${column * 10000}`,
                ),
              ),
            );
          await overlap.range(`A1:A${rows}`).setFormulas(
            Array.from({ length: rows }, (_, i) => {
              const offset = i % 32;
              return [`SUM(Source!$A$${offset + 1}:$A$${offset + 32})+${i}`];
            }),
          );
          const sourceValues = Array(64).fill(1);
          const verify = async ([fanSheet, chainSheet, overlapSheet] = [fan, chain, overlap]) => {
            const outputs = [];
            const root = sourceValues[0];
            const rangeSums = Array.from({ length: 32 }, (_, offset) =>
              sourceValues.slice(offset, offset + 32).reduce((sum, value) => sum + value, 0),
            );
            for (const [name, sheet, range, height, width, expectedAt] of [
              ['fanout', fanSheet, `A1:A${rows}`, rows, 1, (row) => root + row],
              [
                'chain',
                chainSheet,
                `A1:${lastColumn}${chainDepth}`,
                chainDepth,
                chains,
                (row, column) => root + row + column * 10000,
              ],
              ['overlap', overlapSheet, `A1:A${rows}`, rows, 1, (row) => rangeSums[row % 32] + row],
              ['unaffected', fanSheet, `B1:B${rows}`, rows, 1, (row) => row + 1000],
            ]) {
              const start = performance.now();
              const values = await sheet.range(range).getValues();
              outputs.push({ name, readMs: performance.now() - start });
              if (values.length !== height)
                throw new Error(`${name}: ${values.length} rows, expected ${height}`);
              for (let row = 0; row < height; row++) {
                if (values[row].length !== width)
                  throw new Error(`${name} row ${row + 1}: wrong column count`);
                for (let column = 0; column < width; column++) {
                  const expected = expectedAt(row, column);
                  if (values[row][column] === expected) continue;
                  throw new Error(
                    `${name} row ${row + 1} column ${column + 1}: ${JSON.stringify(values[row][column])}, expected ${expected}`,
                  );
                }
              }
            }
            return outputs;
          };
          const firstRead = await verify();
          const secondRead = await verify();
          const samples = [];
          for (const [row, value] of [
            [1, 2],
            [32, 3],
            [1, 4],
            [32, 5],
            [1, 6],
          ]) {
            const start = performance.now();
            await source.range(`A${row}`).setValues([[value]]);
            const editMs = performance.now() - start;
            sourceValues[row - 1] = value;
            samples.push({ sourceRow: row, value, editMs, outputs: await verify() });
          }
          if (!(await book.undo()))
            throw new Error('Expected undo to restore the last source edit');
          sourceValues[0] = 4;
          const afterUndo = await verify();
          if (!(await book.redo()))
            throw new Error('Expected redo to restore the latest source edit');
          sourceValues[0] = 6;
          const afterRedo = await verify();
          const id = book.id;
          await app.open(id);
          const reopened = app.getWorkbook();
          const afterReopen = await verify(reopened.getSheets().slice(1));
          return {
            firstRead,
            secondRead,
            samples,
            afterUndo,
            afterRedo,
            afterReopen,
            verifiedOutputsPerSample: rows * 4,
            undoRedo: true,
            reopenedSamples: rows * 4,
          };
        },
        {
          rows,
          chains,
          chainDepth,
          lastColumn,
          file: createWorkbookFile({
            sheets: [
              { name: 'Source', rows: 64, columns: 1 },
              { name: 'Fan', rows, columns: 2 },
              { name: 'Chain', rows: chainDepth, columns: chains },
              { name: 'Overlap', rows, columns: 1 },
            ],
          }),
        },
      );
      report.rounds.push({ round: round + 1, ...result });
    } catch (error) {
      report.rounds.push({ round: round + 1, error: String(error) });
      throw error;
    } finally {
      await context.close();
      save();
    }
  }
  if (
    verifyBuild &&
    (JSON.stringify(await verifyServedBuild()) !== JSON.stringify(report.servedArtifacts) ||
      JSON.stringify(localBuildFingerprint()) !== JSON.stringify(report.localBuildFingerprint))
  )
    throw new Error('Build changed during recalculation run');
  report.completed = true;
} catch (error) {
  report.error = String(error);
  throw error;
} finally {
  save();
  await browser?.close();
}
