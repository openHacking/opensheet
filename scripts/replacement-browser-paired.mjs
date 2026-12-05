import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { cpus, release } from 'node:os';
import { resolve } from 'node:path';
import { build } from 'esbuild';
import { chromium, firefox, webkit } from '@playwright/test';
import { sourceFingerprint } from './benchmark-fingerprint.mjs';
import { startProcessMemorySampler } from './process-memory-sampler.mjs';

const [output, baseline = '96c570c', browserName = 'chromium', mode = 'timing'] =
  process.argv.slice(2);
const browsers = { chromium, firefox, webkit };
if (
  !output ||
  !Object.hasOwn(browsers, browserName) ||
  !['timing', 'memory'].includes(mode) ||
  (mode === 'memory' && browserName !== 'chromium')
)
  throw new Error(
    'Usage: node scripts/replacement-browser-paired.mjs NEW_REPORT BASE_COMMIT [BROWSER] [timing|memory]',
  );
const baselineCommit = execFileSync('git', ['rev-parse', '--verify', baseline + '^{commit}'], {
  encoding: 'utf8',
}).trim();
const paths = ['engine.ts', 'replace-text.ts', 'block-codec.ts'];
const fixture = { rows: 320, repeatedUnits: 16_380, samplesPerProcess: 5, pairs: 3 };
const hash = (bytes) => createHash('sha256').update(bytes).digest('hex');
const report = {
  startedAt: new Date().toISOString(),
  baselineCommit,
  candidateCommit: execFileSync('git', ['rev-parse', 'HEAD'], { encoding: 'utf8' }).trim(),
  source: sourceFingerprint(),
  browserName,
  mode,
  host: { cpu: cpus()[0]?.model, platform: `${process.platform}/${process.arch}/${release()}` },
  fixture,
  bundles: {},
  samples: [],
};
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');

function workload(Engine, createSnapshot, Database, { rows, repeatedUnits }) {
  const snapshot = createSnapshot({ sheets: [{ name: 'Data', rows, columns: 1 }] });
  const [sheet] = snapshot.sheets;
  const suffix = 'Z'.repeat(repeatedUnits);
  const query = 'i\u0307';
  const prefix = (row) => (row >= rows - 64 || row % 3 === 1 ? query : row % 3 === 0 ? 'İ' : 'x');
  const expected = (row, changed) =>
    (changed && prefix(row) === 'İ' ? query : prefix(row)) + suffix + ':' + row;
  const expectedChanges = Array.from({ length: rows }, (_, row) => prefix(row)).filter(
    (x) => x === 'İ',
  ).length;
  const payload = { sheetId: sheet.id, query, replacement: query, caseSensitive: false };
  const database = 'replacement-paired-' + crypto.randomUUID();
  let engine;
  for (let row = 0; row < rows; row++) {
    sheet.cells[row + ':0'] = {
      rowId: row,
      columnId: 0,
      input: { type: 'string', value: expected(row, false) },
    };
  }
  const open = async (initial) => {
    engine = new Engine(await Database.open(database), snapshot.workbookId, 0);
    await engine.open(initial);
  };
  const verify = async (changed) => {
    for (let start = 0; start < rows; start += 32) {
      const { cells } = await engine.readCells(
        sheet.id,
        {
          startRow: start,
          endRow: Math.min(start + 32, rows),
          startColumn: 0,
          endColumn: 1,
        },
        ['input'],
      );
      if (cells.length !== Math.min(32, rows - start)) throw new Error('Incomplete rectangle');
      for (const [index, cell] of cells.entries()) {
        if (
          cell.row !== start + index ||
          cell.column !== 0 ||
          cell.input?.type !== 'string' ||
          cell.input.value !== expected(start + index, changed)
        )
          throw new Error('Unexpected cell at row ' + (start + index));
      }
    }
    return rows;
  };
  const operations = {
    async init() {
      await open(snapshot);
      const originalRevision = engine.view().revision;
      return { verified: await verify(false), originalRevision, expectedChanges };
    },
    async preview() {
      engine.begin();
      const revision = engine.view().revision;
      const start = performance.now();
      const result = await engine.previewReplaceText(payload, revision);
      const elapsedMs = performance.now() - start;
      if (
        result.cells !== expectedChanges ||
        result.revision !== revision ||
        engine.view().revision !== revision
      )
        throw new Error('Unexpected preview result or revision');
      return elapsedMs;
    },
    async replace() {
      engine.begin();
      const revision = engine.view().revision;
      const start = performance.now();
      const result = await engine.execute([{ type: 'core.cells.replace', payload }]);
      const elapsedMs = performance.now() - start;
      if (!result.commit || engine.view().revision !== revision + 1)
        throw new Error('Missing replacement commit');
      return elapsedMs;
    },
    async undo() {
      if (!(await engine.history(false)).commit) throw new Error('Missing undo commit');
      return await verify(false);
    },
    async verifyChanged() {
      return await verify(true);
    },
    async reopen() {
      await engine.close();
      await open();
      return await verify(true);
    },
    async close() {
      await engine.close();
    },
  };
  self.onmessage = async ({ data }) => {
    try {
      self.postMessage({ result: await operations[data]() });
    } catch (error) {
      self.postMessage({ error: String(error) });
    }
  };
}

async function bundle(variant) {
  const resolved = new Map(
    paths.map((file) => {
      const path = 'packages/core/src/' + file;
      const bytes =
        variant === 'baseline'
          ? execFileSync('git', ['show', baselineCommit + ':' + path])
          : readFileSync(path);
      return [resolve(path), bytes];
    }),
  );
  const result = await build({
    stdin: {
      contents: `import {Engine} from './packages/core/src/engine.ts';
import {createSnapshot} from './packages/core/src/model.ts';
import {Database} from './packages/core/src/storage.ts';
(${workload.toString()})(Engine,createSnapshot,Database,${JSON.stringify(fixture)});`,
      resolveDir: process.cwd(),
    },
    bundle: true,
    format: 'esm',
    platform: 'browser',
    write: false,
    minify: true,
    plugins: [
      {
        name: 'replacement-variant',
        setup(builder) {
          builder.onLoad(
            { filter: /\/core\/src\/(?:engine|replace-text|block-codec)\.ts$/ },
            ({ path }) => ({
              contents: resolved.get(path).toString(),
              loader: 'ts',
              resolveDir: resolve('packages/core/src'),
            }),
          );
        },
      },
    ],
  });
  const bytes = Buffer.from(result.outputFiles[0].contents);
  report.bundles[variant] = {
    sha256: hash(bytes),
    modules: Object.fromEntries(
      paths.map((file) => [file, hash(resolved.get(resolve('packages/core/src', file)))]),
    ),
  };
  return bytes;
}

async function measure(pair, variant, bytes) {
  const browser = await browsers[browserName].launch();
  try {
    report.browser = browser.version();
    const page = await browser.newPage();
    const origin = 'http://127.0.0.1:5173';
    await page.route(origin + '/replacement-paired.html', (route) =>
      route.fulfill({ contentType: 'text/html', body: '<title>Replacement Worker probe</title>' }),
    );
    await page.route(origin + '/replacement-paired.js', (route) =>
      route.fulfill({ contentType: 'text/javascript', body: bytes }),
    );
    await page.goto(origin + '/replacement-paired.html');
    await page.evaluate(() => {
      const worker = new Worker('/replacement-paired.js', { type: 'module' });
      globalThis.callReplacementProbe = (operation) =>
        new Promise((resolve, reject) => {
          const timer = setTimeout(() => reject(new Error('Worker timeout: ' + operation)), 30_000);
          worker.onerror = (event) => {
            clearTimeout(timer);
            reject(new Error(event.message));
          };
          worker.onmessage = ({ data }) => {
            clearTimeout(timer);
            if (data.error) reject(new Error(data.error));
            else resolve(data.result);
          };
          worker.postMessage(operation);
        });
    });
    const call = (operation) =>
      page.evaluate((name) => globalThis.callReplacementProbe(name), operation);
    const sample = { pair, variant, before: await call('init'), phases: [] };
    assert.equal(sample.before.verified, fixture.rows);
    // Warm both paths identically before recording samples.
    await call('preview');
    await call('replace');
    assert.equal(await call('undo'), fixture.rows);
    const time = async (name) => {
      if (mode === 'timing') return { name, elapsedMs: await call(name) };
      const sampler = startProcessMemorySampler({ intervalMs: 50 });
      let elapsedMs;
      try {
        await sampler.take();
        elapsedMs = await call(name);
      } finally {
        await sampler.stop();
      }
      const memory = sampler.snapshot();
      assert.equal(memory.errors.length, 0, 'RSS sampling failed');
      assert.ok(
        memory.samples.length >= 2 &&
          memory.samples.every(({ totalRssBytes }) => totalRssBytes > 0),
        'Missing Chromium process RSS',
      );
      return { name, elapsedMs, memory };
    };
    for (let index = 0; index < fixture.samplesPerProcess; index++) {
      sample.phases.push({ sample: index, ...(await time('preview')) });
      sample.phases.push({ sample: index, ...(await time('replace')) });
      assert.equal(await call('verifyChanged'), fixture.rows);
      if (index < fixture.samplesPerProcess - 1) assert.equal(await call('undo'), fixture.rows);
    }
    sample.reopened = await call('reopen');
    sample.undoneAfterReopen = await call('undo');
    assert.equal(sample.reopened, fixture.rows);
    assert.equal(sample.undoneAfterReopen, fixture.rows);
    await call('close');
    return sample;
  } finally {
    await browser.close();
  }
}

try {
  const bundles = { baseline: await bundle('baseline'), candidate: await bundle('candidate') };
  for (let pair = 0; pair < fixture.pairs; pair++) {
    for (const variant of pair % 2 === 0 ? ['baseline', 'candidate'] : ['candidate', 'baseline']) {
      report.samples.push(await measure(pair, variant, bundles[variant]));
      console.log(`${browserName} ${mode} pair ${pair + 1} ${variant} verified`);
      save();
    }
  }
} catch (error) {
  report.error = String(error);
  save();
  throw error;
}
