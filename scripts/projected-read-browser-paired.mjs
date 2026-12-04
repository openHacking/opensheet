import { build } from 'esbuild';
import { chromium, firefox, webkit } from '@playwright/test';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { cpus, release } from 'node:os';
import { resolve } from 'node:path';
import { sourceFingerprint } from './benchmark-fingerprint.mjs';

const [output, baseline = 'HEAD', browserName = 'chromium'] = process.argv.slice(2);
const browsers = { chromium, firefox, webkit };
if (!output || !Object.hasOwn(browsers, browserName))
  throw new Error(
    'Usage: node scripts/projected-read-browser-paired.mjs NEW_REPORT BASE_COMMIT [BROWSER]',
  );
const sourcePath = 'packages/core/src/engine.ts';
const baselineCommit = execFileSync('git', ['rev-parse', '--verify', `${baseline}^{commit}`], {
  encoding: 'utf8',
}).trim();
const versions = {
  baseline: execFileSync('git', ['show', `${baselineCommit}:${sourcePath}`], { encoding: 'utf8' }),
  current: readFileSync(sourcePath, 'utf8'),
};
const hash = (bytes) => createHash('sha256').update(bytes).digest('hex');

async function workload(Engine, createSnapshot, Database) {
  const rows = 128;
  const columns = 64;
  const rect = { startRow: 0, endRow: rows, startColumn: 0, endColumn: columns };
  const fields = ['input', 'value', 'display'];
  const snapshot = createSnapshot({ sheets: [{ name: 'Data', rows, columns }] });
  const sheet = snapshot.sheets[0];
  const db = await Database.open('projected-read-' + crypto.randomUUID());
  const engine = new Engine(db, snapshot.workbookId);
  const expected = (index) => (index % 2 === 0 ? index : `text-${index}`);
  await engine.open(snapshot);
  try {
    await engine.execute([
      {
        type: 'core.cells.set',
        payload: {
          sheetId: sheet.id,
          cells: Array.from({ length: rows * columns }, (_, index) => ({
            row: Math.floor(index / columns),
            column: index % columns,
            input: { type: index % 2 === 0 ? 'number' : 'string', value: expected(index) },
          })),
        },
      },
    ]);
    let intermediateEntries = 0;
    const read = engine.read.bind(engine);
    engine.read = async (...args) => {
      const result = await read(...args);
      intermediateEntries +=
        Object.keys(result.cells).length +
        Object.keys(result.calculated).length +
        Object.keys(result.display).length;
      return result;
    };
    let verifiedCells = 0;
    const verify = async () => {
      const { cells } = await engine.readCells(sheet.id, rect, fields);
      if (cells.length !== rows * columns) throw new Error('Incomplete rectangle');
      for (const [index, cell] of cells.entries()) {
        const value = expected(index);
        if (
          cell.row !== Math.floor(index / columns) ||
          cell.column !== index % columns ||
          cell.input?.type !== typeof value ||
          cell.input.value !== value ||
          cell.value !== value ||
          cell.display !== String(value)
        )
          throw new Error('Unexpected cell at ' + index);
      }
      verifiedCells += cells.length;
    };
    await verify();
    const structuralEntries = intermediateEntries;
    engine.read = read;
    const elapsedMs = [];
    for (let sample = 0; sample < 5; sample++) {
      const start = performance.now();
      const result = await engine.readCells(sheet.id, rect, fields);
      elapsedMs.push(performance.now() - start);
      if (result.cells.length !== rows * columns) throw new Error('Incomplete timed read');
    }
    await verify();
    return { intermediateEntries: structuralEntries, verifiedCells, elapsedMs };
  } finally {
    engine.close();
  }
}

const report = {
  baselineCommit,
  source: sourceFingerprint(),
  browserName,
  cpu: cpus()[0]?.model,
  platform: `${process.platform}/${process.arch}/${release()}`,
  bundles: {},
  samples: [],
  scope:
    'Three alternating fresh-context pairs. Each Worker opens IndexedDB and reads 8,192 mixed numeric and text cells with input, value and display fields. The untimed probe counts entries in the intermediate full-range maps. Five timed Worker reads exclude transport, assertions and fixture creation. This does not measure process memory or production UI latency.',
};
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');
let browser;
try {
  const bundles = {};
  for (const [variant, contents] of Object.entries(versions)) {
    const bundle = await build({
      stdin: {
        contents: `import {Engine} from './packages/core/src/engine.ts';
import {createSnapshot} from './packages/core/src/model.ts';
import {Database} from './packages/core/src/storage.ts';
(${workload.toString()})(Engine,createSnapshot,Database).then(
  result=>postMessage(result),error=>postMessage({error:String(error)}));`,
        resolveDir: process.cwd(),
      },
      bundle: true,
      platform: 'browser',
      format: 'esm',
      write: false,
      minify: true,
      plugins: [
        {
          name: 'engine-variant',
          setup(builder) {
            builder.onLoad({ filter: /core\/src\/engine\.ts$/ }, () => ({
              contents,
              loader: 'ts',
              resolveDir: resolve('packages/core/src'),
            }));
          },
        },
      ],
    });
    bundles[variant] = Buffer.from(bundle.outputFiles[0].contents);
    report.bundles[variant] = hash(bundles[variant]);
  }
  browser = await browsers[browserName].launch();
  report.browser = browser.version();
  for (let pair = 0; pair < 3; pair++)
    for (const variant of pair % 2 ? ['current', 'baseline'] : ['baseline', 'current']) {
      const page = await browser.newPage();
      try {
        const origin = 'http://127.0.0.1:5173';
        await page.route(`${origin}/projected-read.html`, (route) =>
          route.fulfill({ contentType: 'text/html', body: '<title>Projected read</title>' }),
        );
        await page.route(`${origin}/projected-read.worker.js`, (route) =>
          route.fulfill({ contentType: 'text/javascript', body: bundles[variant] }),
        );
        await page.goto(`${origin}/projected-read.html`);
        const result = await page.evaluate(
          () =>
            new Promise((resolve, reject) => {
              const worker = new Worker('/projected-read.worker.js', { type: 'module' });
              const timer = setTimeout(() => {
                worker.terminate();
                reject(new Error('Projected read Worker timeout'));
              }, 30000);
              worker.onerror = (event) => {
                clearTimeout(timer);
                worker.terminate();
                reject(new Error(event.message));
              };
              worker.onmessage = ({ data }) => {
                clearTimeout(timer);
                worker.terminate();
                resolve(data);
              };
            }),
        );
        if (result.error) throw new Error(result.error);
        if (result.intermediateEntries !== (variant === 'baseline' ? 24_576 : 0))
          throw new Error('Unexpected intermediate map count');
        report.samples.push({ pair, variant, ...result });
        save();
      } finally {
        await page.close();
      }
    }
} catch (error) {
  report.error = String(error);
  save();
  throw error;
} finally {
  await browser?.close();
}
