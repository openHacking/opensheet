import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { chromium } from '@playwright/test';
import { fixtureValue } from '../packages/core/dist/index.js';
import { localBuildFingerprint, sourceFingerprint } from './benchmark-fingerprint.mjs';
import { startProcessMemorySampler } from './process-memory-sampler.mjs';

const [endpoint, output] = process.argv.slice(2);
if (!endpoint || !output)
  throw new Error(
    'Usage: node scripts/xlsx-playground-roundtrip.mjs PRODUCTION_URL NEW_REPORT.json',
  );
const url = new URL(endpoint);
url.hash = 'budget';
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const limit = 20 * 1024 * 1024;
const timeout = 120_000;
const report = {
  startedAt: new Date().toISOString(),
  source: sourceFingerprint(),
  build: localBuildFingerprint(),
  url: url.href,
  limitBytes: limit,
  scope:
    'Production playground in fresh headless Chromium processes. RSS samples aggregate browser descendants and can count shared pages multiple times. The phase intervals include browser UI and sampling overhead. Worker heap and short process peaks are not isolated.',
  results: [],
};
const save = () => writeFileSync(output, JSON.stringify(report, null, 2) + '\n');
writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag: 'wx' });

async function verifyBuild() {
  const files = [
    'index.html',
    ...readdirSync('apps/playground/dist/assets')
      .sort()
      .map((file) => `assets/${file}`),
  ];
  return Promise.all(
    files.map(async (file) => {
      const response = await fetch(new URL(file, url), { signal: AbortSignal.timeout(10_000) });
      assert.ok(response.ok, `Missing served artifact: ${file}`);
      const hash = sha256(new Uint8Array(await response.arrayBuffer()));
      assert.equal(hash, sha256(readFileSync(`apps/playground/dist/${file}`)), file);
      return { file, sha256: hash };
    }),
  );
}

async function verifyValues(page, count) {
  const rows = count / 100;
  let verified = 0;
  assert.deepEqual(
    await page.evaluate(() => {
      const [sheet] = window.opensheet.getWorkbook().getSheets();
      return [sheet.rowCount, sheet.columnCount];
    }),
    [rows, 100],
  );
  for (let startRow = 0; startRow < rows; startRow += 128) {
    const values = await page.evaluate(
      async ({ startRow, endRow }) => {
        const [sheet] = window.opensheet.getWorkbook().getSheets();
        return sheet.range({ startRow, endRow, startColumn: 0, endColumn: 100 }).getValues();
      },
      { startRow, endRow: Math.min(startRow + 128, rows) },
    );
    assert.equal(values.length, Math.min(128, rows - startRow));
    for (const row of values) {
      assert.equal(row.length, 100);
      for (const value of row) {
        assert.equal(value, fixtureValue(verified), `Cell index ${verified}`);
        verified++;
      }
    }
  }
  assert.equal(verified, count);
  return verified;
}

async function measure(count, expected) {
  const browser = await chromium.launch();
  let sampler;
  const result = { cells: count, expected, browser: browser.version(), phases: [] };
  report.results.push(result);
  try {
    const page = await browser.newPage();
    const fileWorkers = [];
    const pageErrors = [];
    page.on('pageerror', (error) => pageErrors.push(String(error)));
    page.on('worker', (worker) => {
      if (/\/file\.worker-.*\.js$/.test(worker.url())) fileWorkers.push(worker.url());
    });
    const ready = async () => {
      await page
        .locator('#scene-title')
        .filter({ hasText: 'Budget Simulator' })
        .waitFor({ timeout });
      await page.waitForFunction(() => !document.querySelector('#scene-select').disabled);
    };
    const identity = () =>
      page.evaluate(() => {
        const book = window.opensheet.getWorkbook();
        return { id: book.id, revision: book.revision };
      });
    await page.goto(url.href);
    await ready();
    await page.evaluate(async (cells) => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      await book.generate(cells, undefined, { sheetName: 'Capacity' });
      await app.attachWorkbook(book);
      await app.getGrid().ready();
    }, count);
    const original = await identity();

    sampler = startProcessMemorySampler();
    await sampler.take();
    const phase = async (name, action) => {
      const startSample = sampler.snapshot().samples.length;
      const start = performance.now();
      const value = await action();
      const elapsedMs = performance.now() - start;
      await sampler.take();
      result.phases.push({
        name,
        elapsedMs,
        startSample,
        endSample: sampler.snapshot().samples.length,
      });
      save();
      return value;
    };
    const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
    await phase('export preview', async () => {
      await page.locator('#export-xlsx').click();
      await dialog.getByRole('button', { name: 'Download converted XLSX' }).waitFor({ timeout });
    });
    const warning = dialog.getByText('exceeds the 20 MiB import limit', { exact: false });
    assert.equal(await warning.isVisible(), expected === 'reject');
    const download = await phase('download', async () => {
      const pending = page.waitForEvent('download', { timeout });
      await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
      const exported = await pending;
      const bytes = readFileSync(await exported.path());
      result.xlsx = { bytes: bytes.length, sha256: sha256(bytes) };
      assert.equal(bytes.length > limit, expected === 'reject');
      return bytes;
    });
    const file = {
      name: `capacity-${count}.xlsx`,
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer: download,
    };
    if (expected === 'accept') {
      await phase('import preview', async () => {
        await page.locator('#file').setInputFiles(file);
        await dialog
          .getByRole('button', { name: 'Import converted workbook' })
          .waitFor({ timeout });
      });
      assert.deepEqual(await identity(), original);
      await phase('publish imported workbook', async () => {
        await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
        await page
          .locator('#save-state')
          .filter({ hasText: 'Imported locally · Saved' })
          .waitFor({ timeout });
      });
      const imported = await identity();
      assert.notEqual(imported.id, original.id);
      result.beforeReload = await phase('verify imported values', () => verifyValues(page, count));
      await phase('reopen', async () => {
        await page.reload();
        await ready();
      });
      assert.deepEqual(await identity(), imported);
      assert.equal(fileWorkers.length, 1);
    } else {
      await phase('reject over-limit file', async () => {
        await page.locator('#file').setInputFiles(file);
        await page.locator('#notice').filter({ hasText: '20 MiB' }).waitFor({ timeout });
      });
      assert.deepEqual(await identity(), original);
      assert.equal(fileWorkers.length, 0);
      await phase('reopen', async () => {
        await page.reload();
        await ready();
      });
      assert.deepEqual(await identity(), original);
    }
    result.afterReload = await phase('verify reopened values', () => verifyValues(page, count));
    result.fileWorkerStarts = fileWorkers;
    assert.deepEqual(pageErrors, []);
    result.status = 'passed';
  } catch (error) {
    result.error = String(error);
    throw error;
  } finally {
    try {
      if (sampler) {
        await sampler.stop();
        result.processMemory = sampler.snapshot();
      }
      save();
    } finally {
      await browser.close();
    }
  }
}

report.artifacts = await verifyBuild();
await measure(700_000, 'accept');
await measure(1_000_000, 'reject');
assert.deepEqual(await verifyBuild(), report.artifacts);
assert.deepEqual(localBuildFingerprint(), report.build);
report.finishedAt = new Date().toISOString();
save();
