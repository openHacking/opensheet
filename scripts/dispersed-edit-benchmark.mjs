import { build } from 'esbuild';
import { chromium, firefox, webkit } from '@playwright/test';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { cpus, release } from 'node:os';
import { resolve } from 'node:path';
import { sourceFingerprint } from './benchmark-fingerprint.mjs';

const output = process.argv[2];
if (!output) throw new Error('Usage: node scripts/dispersed-edit-benchmark.mjs NEW_REPORT.json');
const root = resolve('packages/core/src');
const enginePath = resolve(root, 'engine.ts');
const source = readFileSync(enginePath, 'utf8');
const charge = 'bytes += block.editPlanningBytes() * 4;';
if (source.split(charge).length !== 2) throw new Error('Cannot reconstruct the planning control');
const variants = {
  control: source.replace(charge, 'bytes += encodedBytes(block) * 4;'),
  current: source,
};
const report = {
  startedAt: new Date().toISOString(),
  source: sourceFingerprint(),
  node: process.version,
  host: {
    cpu: cpus()[0]?.model,
    platform: process.platform,
    arch: process.arch,
    release: release(),
  },
  scope:
    'Three alternating fresh-context pairs per browser. Direct Engine calls in a bundled browser Worker with IndexedDB and a zero page-cache budget. Each sample writes 32 single-cell edits to distinct pages in a 65,536-cell generated mixed workbook. Control restores only full JSON edit-budget sizing. Timing covers execute through durable publication. No renderer, main-thread RPC, background compaction or peak memory measurement.',
  bundles: {},
  browsers: [],
};
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');

async function probe({ Engine, fixtureValue, Database, createSnapshot }) {
  const count = 65536;
  const width = 100;
  const database = `dispersed-edit-${crypto.randomUUID()}`;
  const snapshot = createSnapshot();
  const workbookId = snapshot.workbookId;
  const open = async (initial) => {
    const engine = new Engine(await Database.open(database), workbookId, 0);
    await engine.open(initial);
    return engine;
  };
  let engine = await open(snapshot);
  try {
    await engine.generate(count, 256 * 1024 * 1024);
    const sheetId = engine.view().snapshot.sheets[0].id;
    const edits = Array.from({ length: 32 }, (_, i) => {
      const page = (i * 13) % 32;
      return { row: Math.floor(page / 4) * 64, column: (page % 4) * 32, value: -i - 1 };
    });
    const changed = new Map(edits.map(({ row, column, value }) => [`${row}:${column}`, value]));
    const editsMs = [];
    for (const { row, column, value } of edits) {
      const start = performance.now();
      await engine.execute([
        {
          type: 'core.cells.set',
          payload: { sheetId, cells: [{ row, column, input: { type: 'number', value } }] },
        },
      ]);
      editsMs.push(performance.now() - start);
    }
    const verify = async (full, edited) => {
      const expected = (row, column) =>
        (edited ? changed.get(`${row}:${column}`) : undefined) ??
        fixtureValue(row * width + column);
      const read = (startRow, startColumn, endRow, endColumn) =>
        engine.read(sheetId, { startRow, startColumn, endRow, endColumn }, true, false);
      if (full) {
        for (let start = 0; start * width < count; start += 64) {
          const end = Math.min(start + 64, Math.ceil(count / width));
          const { calculated } = await read(start, 0, end, width);
          for (let n = start * width; n < Math.min(count, end * width); n++) {
            const row = Math.floor(n / width);
            const column = n % width;
            if (!Object.is(calculated[`${row}:${column}`], expected(row, column)))
              throw new Error(`Incorrect fixture value at ${row}:${column}`);
          }
        }
      } else {
        for (const { row, column } of edits) {
          const { calculated } = await read(row, column, row + 1, column + 1);
          if (!Object.is(calculated[`${row}:${column}`], expected(row, column)))
            throw new Error(`Incorrect history value at ${row}:${column}`);
        }
      }
    };
    await verify(true, true);
    for (const redo of [false, true]) {
      for (let i = 0; i < edits.length; i++)
        if (!(await engine.history(redo)).commit) throw new Error('Missing history step');
      await verify(false, redo);
    }
    await engine.close();
    engine = await open();
    await verify(true, true);
    return { editsMs, cellsVerifiedPerFullRead: count, persistedBytes: engine.view().bytes };
  } finally {
    await engine.close();
  }
}

const workers = new Map();
for (const [variant, contents] of Object.entries(variants)) {
  const bundle = await build({
    stdin: {
      contents: `
        import { Engine, fixtureValue } from ${JSON.stringify(enginePath)};
        import { Database } from ${JSON.stringify(resolve(root, 'storage.ts'))};
        import { createSnapshot } from ${JSON.stringify(resolve(root, 'model.ts'))};
        (${probe.toString()})({ Engine, fixtureValue, Database, createSnapshot }).then(
          (result) => postMessage(result),
          (error) => postMessage({ error: error.stack ?? String(error) }),
        );
      `,
      resolveDir: process.cwd(),
    },
    plugins: [
      {
        name: 'edit-planning-variant',
        setup: (builder) =>
          builder.onLoad({ filter: /core\/src\/engine\.ts$/ }, () => ({
            contents,
            loader: 'ts',
            resolveDir: root,
          })),
      },
    ],
    bundle: true,
    platform: 'browser',
    format: 'esm',
    write: false,
    minify: true,
  });
  const script = bundle.outputFiles[0];
  report.bundles[variant] = createHash('sha256').update(script.contents).digest('hex');
  workers.set(variant, script.text);
}

const host = createServer((_, response) =>
  response.end('<!doctype html><title>Dispersed edits</title>'),
);
await new Promise((done) => host.listen(0, '127.0.0.1', done));
try {
  for (const [engine, launcher] of Object.entries({ chromium, firefox, webkit })) {
    const browser = await launcher.launch();
    const result = { engine, version: browser.version(), samples: [] };
    report.browsers.push(result);
    try {
      for (let pair = 1; pair <= 3; pair++) {
        for (const variant of pair % 2 ? ['control', 'current'] : ['current', 'control']) {
          const context = await browser.newContext();
          try {
            const page = await context.newPage();
            await page.route('**/dispersed.worker.js', (route) =>
              route.fulfill({ contentType: 'text/javascript', body: workers.get(variant) }),
            );
            await page.goto(`http://127.0.0.1:${host.address().port}/`);
            const sample = await page.evaluate(
              () =>
                new Promise((done, reject) => {
                  const worker = new Worker('/dispersed.worker.js', { type: 'module' });
                  const alarm = setTimeout(() => {
                    worker.terminate();
                    reject(new Error('Worker timed out'));
                  }, 90000);
                  worker.onerror = (event) => {
                    clearTimeout(alarm);
                    worker.terminate();
                    reject(new Error(event.message));
                  };
                  worker.onmessage = ({ data }) => {
                    clearTimeout(alarm);
                    worker.terminate();
                    done(data);
                  };
                }),
            );
            if (sample.error) throw new Error(sample.error);
            result.samples.push({ pair, variant, ...sample });
            save();
            console.log(
              engine,
              pair,
              variant,
              sample.editsMs.reduce((sum, ms) => sum + ms, 0),
            );
          } finally {
            await context.close();
          }
        }
      }
    } finally {
      await browser.close();
    }
  }
} catch (error) {
  report.error = String(error);
  throw error;
} finally {
  host.close();
  report.finishedAt = new Date().toISOString();
  save();
}
