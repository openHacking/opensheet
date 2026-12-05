import { build } from 'esbuild';
import { chromium, firefox, webkit } from '@playwright/test';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { writeFileSync } from 'node:fs';
import { cpus, release } from 'node:os';
import { resolve } from 'node:path';
import { sourceFingerprint } from './benchmark-fingerprint.mjs';

const [output, baseline, browserName = 'chromium', candidate = 'HEAD'] = process.argv.slice(2);
const browsers = { chromium, firefox, webkit };
if (!output || !baseline || !Object.hasOwn(browsers, browserName))
  throw new Error(
    'Usage: node scripts/scan-cells-browser-paired.mjs NEW_REPORT BASE_COMMIT [BROWSER] [CANDIDATE_COMMIT]',
  );
const git = (...args) => execFileSync('git', args, { encoding: 'utf8' }).trim();
const commits = {
  baseline: git('rev-parse', '--verify', `${baseline}^{commit}`),
  candidate: git('rev-parse', '--verify', `${candidate}^{commit}`),
};
const modules = ['engine.ts', 'block-codec.ts'];
const hash = (bytes) => createHash('sha256').update(bytes).digest('hex');
const fixture = { rows: 64, columns: 32, cursorReads: 64, passes: 5, pairs: 3 };
const report = {
  startedAt: new Date().toISOString(),
  commits,
  source: sourceFingerprint(),
  browserName,
  node: process.version,
  host: { cpu: cpus()[0]?.model, platform: `${process.platform}/${process.arch}/${release()}` },
  fixture,
  bundles: {},
  samples: [],
};
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');

async function workload(Engine, createSnapshot, Database, { rows, columns, cursorReads, passes }) {
  const snapshot = createSnapshot({ sheets: [{ name: 'Scan', rows, columns }] });
  const [sheet] = snapshot.sheets;
  const expectedValue = (index) => (index % 2 ? `text-${index}` : index);
  for (let row = 0; row < rows; row++) {
    for (let column = 0; column < columns; column++) {
      const value = expectedValue(row * columns + column);
      sheet.cells[`${row}:${column}`] = {
        rowId: row,
        columnId: column,
        input: { type: typeof value, value },
      };
    }
  }
  const database = `scan-paired-${crypto.randomUUID()}`;
  const open = async (cacheBytes, initial) => {
    const engine = new Engine(await Database.open(database), snapshot.workbookId, cacheBytes);
    try {
      const { revision } = await engine.open(initial);
      return { engine, revision };
    } catch (error) {
      await engine.close();
      throw error;
    }
  };
  const warm = await open(undefined, snapshot);
  const fields = ['input', 'value', 'display'];
  const elapsedMs = { cachedCursor: [], zeroCacheCursor: [], fullPage: [] };
  const verifiedCells = { cachedCursor: 0, zeroCacheCursor: 0, fullPage: 0 };
  const verify = (cell, index) => {
    const value = expectedValue(index);
    if (
      cell?.row !== Math.floor(index / columns) ||
      cell?.column !== index % columns ||
      cell?.input?.type !== typeof value ||
      cell.input.value !== value ||
      cell.value !== value ||
      cell.display !== String(value)
    )
      throw new Error(`Unexpected result at slot ${index}`);
  };
  const cursorPass = async ({ engine, revision }, scenario, timed) => {
    const pages = [];
    let cursor;
    const start = performance.now();
    for (let i = 0; i < cursorReads; i++) {
      const page = await engine.scanCells(sheet.id, { cursor, fields, limit: 1 });
      pages.push(page);
      cursor = page.cursor;
    }
    const elapsed = performance.now() - start;
    for (const [index, page] of pages.entries()) {
      if (
        page.revision !== revision ||
        page.cursor?.offset !== index + 1 ||
        page.cells.length !== 1
      )
        throw new Error(`Invalid continuation at slot ${index}`);
      verify(page.cells[0], index);
    }
    if (timed) elapsedMs[scenario].push(elapsed);
    verifiedCells[scenario] += pages.length;
  };
  const fullPass = async (timed) => {
    const start = performance.now();
    const page = await warm.engine.scanCells(sheet.id, { fields, limit: rows * columns });
    const elapsed = performance.now() - start;
    if (page.revision !== warm.revision || page.cursor || page.cells.length !== rows * columns)
      throw new Error('Incomplete full-page scan');
    page.cells.forEach(verify);
    if (timed) elapsedMs.fullPage.push(elapsed);
    verifiedCells.fullPage += page.cells.length;
  };

  try {
    await fullPass(false);
    await cursorPass(warm, 'cachedCursor', false);
    for (let i = 0; i < passes; i++) {
      if (i % 2) await fullPass(true);
      await cursorPass(warm, 'cachedCursor', true);
      if (!(i % 2)) await fullPass(true);
    }
    if (warm.engine.view().revision !== warm.revision || warm.engine.view().cacheBytes <= 0)
      throw new Error('Cached scan changed the revision or failed to retain the page');
  } finally {
    await warm.engine.close();
  }
  const cold = await open(0);
  try {
    if (cold.revision !== warm.revision) throw new Error('Fixture revision changed on reopen');
    await cursorPass(cold, 'zeroCacheCursor', false);
    for (let i = 0; i < passes; i++) await cursorPass(cold, 'zeroCacheCursor', true);
    const view = cold.engine.view();
    if (view.cacheBytes !== 0 || view.revision !== warm.revision)
      throw new Error('Zero-cache scan retained a page or changed the revision');
    return { revision: view.revision, elapsedMs, verifiedCells };
  } finally {
    await cold.engine.close();
  }
}

let browser;
try {
  const bundles = {};
  for (const [variant, commit] of Object.entries(commits)) {
    const sources = new Map(
      modules.map((name) => [
        resolve('packages/core/src', name),
        execFileSync('git', ['show', `${commit}:packages/core/src/${name}`]),
      ]),
    );
    const result = await build({
      stdin: {
        contents: `import { Engine } from './packages/core/src/engine.ts';
import { createSnapshot } from './packages/core/src/model.ts';
import { Database } from './packages/core/src/storage.ts';
(${workload.toString()})(Engine, createSnapshot, Database, ${JSON.stringify(fixture)}).then(
  result => postMessage(result), error => postMessage({ error: String(error) }));`,
        resolveDir: process.cwd(),
      },
      bundle: true,
      platform: 'browser',
      format: 'esm',
      write: false,
      minify: true,
      plugins: [
        {
          name: 'scan-variant',
          setup(builder) {
            builder.onLoad({ filter: /\/core\/src\/(?:engine|block-codec)\.ts$/ }, ({ path }) => ({
              contents: sources.get(path).toString(),
              loader: 'ts',
              resolveDir: resolve('packages/core/src'),
            }));
          },
        },
      ],
    });
    const bytes = Buffer.from(result.outputFiles[0].contents);
    bundles[variant] = bytes;
    report.bundles[variant] = {
      sha256: hash(bytes),
      modules: Object.fromEntries(
        modules.map((name) => [name, hash(sources.get(resolve('packages/core/src', name)))]),
      ),
    };
  }
  browser = await browsers[browserName].launch();
  report.browser = browser.version();
  const origin = 'http://127.0.0.1:5173';
  for (let pair = 0; pair < fixture.pairs; pair++) {
    for (const variant of pair % 2 ? ['candidate', 'baseline'] : ['baseline', 'candidate']) {
      const context = await browser.newContext();
      try {
        const page = await context.newPage();
        await page.route(`${origin}/scan-paired.html`, (route) =>
          route.fulfill({ contentType: 'text/html', body: '<title>Occupied-cell scan</title>' }),
        );
        await page.route(`${origin}/scan-paired.worker.js`, (route) =>
          route.fulfill({ contentType: 'text/javascript', body: bundles[variant] }),
        );
        await page.goto(`${origin}/scan-paired.html`);
        const result = await page.evaluate(
          () =>
            new Promise((resolve, reject) => {
              const worker = new Worker('/scan-paired.worker.js', { type: 'module' });
              const finish = (error, data) => {
                clearTimeout(timer);
                worker.terminate();
                if (error) reject(error);
                else resolve(data);
              };
              const timer = setTimeout(() => finish(new Error('Scan Worker timed out')), 60_000);
              worker.onerror = (event) => finish(new Error(event.message));
              worker.onmessage = ({ data }) => finish(undefined, data);
            }),
        );
        if (result.error) throw new Error(result.error);
        report.samples.push({ pair, variant, ...result });
        save();
        console.log(`${browserName} pair ${pair + 1} ${variant} verified`);
      } finally {
        await context.close();
      }
    }
  }
} catch (error) {
  report.error = String(error);
  save();
  throw error;
} finally {
  await browser?.close();
}
