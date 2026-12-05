import { chromium, firefox, webkit } from '@playwright/test';
import { build } from 'esbuild';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { writeFileSync } from 'node:fs';
import { cpus, release } from 'node:os';
import { resolve } from 'node:path';
import { sourceFingerprint } from './benchmark-fingerprint.mjs';

const [
  output,
  engine = 'firefox',
  base = 'HEAD',
  url = 'http://127.0.0.1:5188/',
  profile = 'standard',
] = process.argv.slice(2);
const browsers = { chromium, firefox, webkit };
if (
  !output ||
  !Object.hasOwn(browsers, engine) ||
  !['standard', 'wide', 'history'].includes(profile)
)
  throw new Error(
    'Usage: node scripts/recalculation-range-resolution-paired.mjs NEW_REPORT [BROWSER] [BASE_COMMIT] [URL] [standard|wide|history]',
  );
const precedingSheets = profile === 'wide' ? 18 : 0;
const history = profile === 'history';
const baseCommit = execFileSync('git', ['rev-parse', '--verify', base + '^{commit}'], {
  encoding: 'utf8',
}).trim();
const baselineSource = execFileSync(
  'git',
  ['show', baseCommit + ':packages/core/src/async-calculation.ts'],
  { encoding: 'utf8' },
);
const core = resolve('packages/core/src');
const variants = new Map();
const report = {
  startedAt: new Date().toISOString(),
  engine,
  precedingSheets,
  ...(history && { profile }),
  baseCommit,
  source: sourceFingerprint(),
  hardware: {
    cpu: cpus()[0]?.model,
    platform: process.platform,
    arch: process.arch,
    release: release(),
  },
  scope: history
    ? 'Real Worker Engine and IndexedDB in three alternating fresh-context pairs. Only the calculator module varies. Each context edits a source cell and freezes a row in one commit, then undoes and redoes twice. Clear timing excludes publication and readback. Internal counters add overhead.'
    : 'Headless real Engine and IndexedDB in a Worker; three alternating fresh-context pairs and four invalidated reads per context. Only the calculator module varies. Edit invalidation timings cover the calculator invalidation call, excluding durable publication. Internal counters add overhead. IndexedDB requests count Database.get calls for records during a read; timings are not production UI or CPU measurements.',
  bundles: {},
  samples: [],
};
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');

async function measure(Engine, Database, createSnapshot, precedingSheets, history) {
  const rows = 1024;
  const snapshot = createSnapshot({
    sheets: [
      ...Array.from({ length: precedingSheets }, (_, i) => ({
        name: `Unreferenced ${i + 1}`,
        rows: 1,
        columns: 1,
      })),
      { name: 'Source', rows: 64, columns: 1 },
      { name: 'Output', rows, columns: 1 },
    ],
  });
  const [source, output] = snapshot.sheets.slice(-2);
  for (let row = 0; row < 64; row++)
    source.cells[row + ':0'] = { rowId: row, columnId: 0, input: { type: 'number', value: 1 } };
  for (let row = 0; row < rows; row++) {
    const start = (row % 32) + 1;
    output.cells[row + ':0'] = {
      rowId: row,
      columnId: 0,
      input: {
        type: 'formula',
        expression: 'SUM(Source!$A$' + start + ':$A$' + (start + 31) + ')+' + row,
      },
    };
  }
  const db = await Database.open('recalculation-range-resolution-' + crypto.randomUUID());
  const engine = new Engine(db, snapshot.workbookId);
  try {
    await engine.open(snapshot);
    let counters;
    const get = db.get.bind(db);
    db.get = (store, key) => {
      if (counters && store === 'records') counters.recordRequests++;
      return get(store, key);
    };
    const cell = engine.cell.bind(engine);
    engine.cell = (sheet, row, column) => {
      if (counters) {
        if (sheet === source.id) counters.sourceCells++;
        if (sheet === output.id) counters.outputCells++;
      }
      return cell(sheet, row, column);
    };
    const find = engine.calculator.find;
    engine.calculator.find = (name) => {
      if (counters) counters.sheetLookups++;
      return find(name);
    };
    const invalidations = [];
    let dependencyQueries = 0;
    const query = engine.calculator.dependencies.query.bind(engine.calculator.dependencies);
    engine.calculator.dependencies.query = (...args) => {
      dependencyQueries++;
      return query(...args);
    };
    const invalidate = engine.calculator.invalidate.bind(engine.calculator);
    engine.calculator.invalidate = (ranges) => {
      dependencyQueries = 0;
      const start = performance.now();
      invalidate(ranges);
      invalidations.push({ elapsedMs: performance.now() - start, dependencyQueries });
    };
    const rectangle = { startRow: 0, endRow: rows, startColumn: 0, endColumn: 1 };
    const read = async (value) => {
      counters = { recordRequests: 0, sourceCells: 0, outputCells: 0, sheetLookups: 0 };
      const start = performance.now();
      const data = await engine.read(output.id, rectangle, true, false);
      const elapsedMs = performance.now() - start;
      const sample = { elapsedMs, ...counters };
      counters = undefined;
      for (let row = 0; row < rows; row++)
        if (data.calculated[row + ':0'] !== row + 31 + value)
          throw new Error('Wrong output at row ' + row);
      return sample;
    };
    await read(1);
    const warm = await read(1);
    const setSource = (value) => ({
      type: 'core.cells.set',
      payload: {
        sheetId: source.id,
        cells: [{ row: 31, column: 0, input: { type: 'number', value } }],
      },
    });
    if (history) {
      const clears = [];
      const transitions = [];
      const clear = engine.calculator.clear.bind(engine.calculator);
      engine.calculator.clear = () => {
        const previousQueries = dependencyQueries;
        const previousBytes = engine.calculator.cacheBytes;
        const start = performance.now();
        clear();
        clears.push({
          elapsedMs: performance.now() - start,
          dependencyQueries: dependencyQueries - previousQueries,
          previousBytes,
          remainingBytes: engine.calculator.cacheBytes,
        });
      };
      const checkTransition = async (kind, frozenRows, value) => {
        const frozen = engine.view().snapshot.sheets.find(({ id }) => id === output.id).freeze;
        if ((frozen?.rows ?? 0) !== frozenRows) throw new Error('Incorrect frozen row count');
        transitions.push({ kind, ...(await read(value)) });
      };
      await engine.execute([
        setSource(2),
        {
          type: 'core.sheet.freeze',
          payload: { sheetId: output.id, rows: 1, columns: 0 },
        },
      ]);
      await checkTransition('commit', 1, 2);
      for (const redo of [false, true, false, true]) {
        if (!(await engine.history(redo)).commit) throw new Error('History command did not commit');
        await checkTransition(redo ? 'redo' : 'undo', redo ? 1 : 0, redo ? 2 : 1);
      }
      if (
        clears.length !== transitions.length ||
        clears.some(
          ({ previousBytes, remainingBytes }) => previousBytes === 0 || remainingBytes !== 0,
        )
      )
        throw new Error('Expected one populated calculator cache reset per transition');
      return { warm, transitions, clears, verifiedOutputs: rows * (2 + transitions.length) };
    }
    const edits = [];
    for (let value = 2; value <= 5; value++) {
      await engine.execute([setSource(value)]);
      edits.push(await read(value));
    }
    if (invalidations.length !== edits.length)
      throw new Error('Expected one calculator invalidation per edit');
    return { warm, edits, invalidations, verifiedOutputs: rows * 6 };
  } finally {
    engine.close();
  }
}

let browser;
try {
  for (const version of ['baseline', 'current']) {
    const result = await build({
      stdin: {
        contents:
          "export { Engine } from './engine.ts'; export { Database } from './storage.ts'; export { createSnapshot } from './model.ts';",
        resolveDir: core,
        loader: 'ts',
      },
      plugins:
        version === 'baseline'
          ? [
              {
                name: 'baseline-calculator',
                setup(builder) {
                  builder.onLoad({ filter: /\/async-calculation\.ts$/ }, () => ({
                    contents: baselineSource,
                    loader: 'ts',
                    resolveDir: core,
                  }));
                },
              },
            ]
          : [],
      bundle: true,
      format: 'esm',
      platform: 'browser',
      minify: true,
      write: false,
    });
    const bytes = result.outputFiles[0].contents;
    variants.set(version, Buffer.from(bytes));
    report.bundles[version] = createHash('sha256').update(bytes).digest('hex');
  }
  browser = await browsers[engine].launch();
  report.browser = browser.version();
  for (let round = 1; round <= 3; round++)
    for (const version of round % 2 ? ['baseline', 'current'] : ['current', 'baseline']) {
      const context = await browser.newContext();
      try {
        const page = await context.newPage();
        await page.route('**/range-resolution-engine.mjs', (route) =>
          route.fulfill({
            contentType: 'text/javascript',
            body: variants.get(version),
          }),
        );
        await page.route('**/range-resolution.worker.js', (route) =>
          route.fulfill({
            contentType: 'text/javascript',
            body: [
              "import { Engine, Database, createSnapshot } from '/range-resolution-engine.mjs';",
              `(${measure.toString()})(Engine, Database, createSnapshot, ${precedingSheets}, ${history})`,
              '.then(result => postMessage({result}), error => postMessage({error: String(error)}));',
            ].join('\n'),
          }),
        );
        await page.goto(url);
        const measured = await page.evaluate(
          () =>
            new Promise((resolveResult, reject) => {
              const worker = new Worker('/range-resolution.worker.js', { type: 'module' });
              const timeout = setTimeout(() => {
                worker.terminate();
                reject(new Error('Worker timing probe exceeded its timeout'));
              }, 30000);
              const finish = (complete, value) => {
                clearTimeout(timeout);
                worker.terminate();
                complete(value);
              };
              worker.onerror = (event) => finish(reject, new Error(event.message));
              worker.onmessage = ({ data }) =>
                data.error
                  ? finish(reject, new Error(data.error))
                  : finish(resolveResult, data.result);
            }),
        );
        report.samples.push({ round, version, ...measured });
        save();
      } finally {
        await context.close();
      }
    }
  report.completed = true;
} catch (error) {
  report.error = String(error);
  throw error;
} finally {
  await browser?.close();
  save();
}
