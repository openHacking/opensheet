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
    'Usage: node scripts/navigation-worker-paired.mjs NEW_REPORT BASE_COMMIT [BROWSER] [CANDIDATE_COMMIT]',
  );
const git = (...args) => execFileSync('git', args, { encoding: 'utf8' }).trim();
const commits = {
  baseline: git('rev-parse', '--verify', `${baseline}^{commit}`),
  candidate: git('rev-parse', '--verify', `${candidate}^{commit}`),
};
const pairs = 3;
const samplesPerWorkload = 7;
const report = {
  startedAt: new Date().toISOString(),
  commits,
  source: sourceFingerprint(),
  browserName,
  node: process.version,
  host: { cpu: cpus()[0]?.model, platform: `${process.platform}/${process.arch}/${release()}` },
  pairs,
  samplesPerWorkload,
  bundles: {},
  samples: [],
};
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');

async function workload(Engine, createSnapshot, Database, samplesPerWorkload) {
  const fixtures = [
    {
      name: 'maskedVertical',
      rows: 4096,
      columns: 32,
      start: [0, 31],
      end: [4095, 31],
      axis: 'row',
      background: Array.from({ length: 64 }, (_, i) => [i * 64, 30]),
    },
    {
      name: 'maskedHorizontal',
      rows: 64,
      columns: 288,
      start: [63, 0],
      end: [63, 287],
      axis: 'column',
      background: Array.from({ length: 9 }, (_, i) => [31, i * 32]),
    },
    {
      name: 'emptyGap',
      rows: 100_000,
      columns: 1,
      start: [15_000, 0],
      end: [99_999, 0],
      axis: 'row',
      background: [],
    },
    {
      name: 'dense',
      rows: 10_001,
      columns: 1,
      start: [0, 0],
      end: [9999, 0],
      axis: 'row',
      background: Array.from({ length: 9998 }, (_, i) => [i + 1, 0]),
    },
  ];
  const snapshot = createSnapshot({
    sheets: fixtures.map(({ name, rows, columns }) => ({ name, rows, columns })),
  });
  const scenarios = fixtures.map((fixture, i) => {
    const sheet = snapshot.sheets[i];
    const positions = [fixture.start, fixture.end, ...fixture.background];
    const expected = new Map(
      positions.map(([row, column], index) => [`${row}:${column}`, index + 1]),
    );
    for (const [row, column] of positions) {
      const key = `${row}:${column}`;
      sheet.cells[key] = {
        rowId: row,
        columnId: column,
        input: { type: 'number', value: expected.get(key) },
      };
    }
    return { ...fixture, sheetId: sheet.id, expected };
  });
  const database = 'navigation-paired-' + crypto.randomUUID();
  const writer = new Engine(await Database.open(database), snapshot.workbookId, 0);
  try {
    await writer.open(snapshot);
  } finally {
    writer.close();
  }
  const db = await Database.open(database);
  const engine = new Engine(db, snapshot.workbookId, 0);
  try {
    const { revision } = await engine.open();
    const verifiedCells = {};
    for (const { name, sheetId, expected } of scenarios) {
      const verified = new Set();
      let cursor;
      do {
        const page = await engine.scanCells(sheetId, { cursor, limit: 1024, fields: ['input'] });
        for (const { row, column, input } of page.cells) {
          const key = `${row}:${column}`;
          if (
            verified.has(key) ||
            !expected.has(key) ||
            input?.type !== 'number' ||
            input.value !== expected.get(key)
          )
            throw new Error(`Wrong stored cell in ${name} at ${key}`);
          verified.add(key);
        }
        cursor = page.cursor;
      } while (cursor);
      if (verified.size !== expected.size) throw new Error(`Incomplete stored cells in ${name}`);
      verifiedCells[name] = verified.size;
    }
    const navigate = async ({ name, sheetId, start, end, axis }) => {
      engine.begin();
      const at = performance.now();
      const target = await engine.navigateData(sheetId, start[0], start[1], axis, 1);
      const elapsed = performance.now() - at;
      if (target.row !== end[0] || target.column !== end[1] || target.revision !== revision)
        throw new Error(`Wrong ${name} destination: ${JSON.stringify(target)}`);
      return elapsed;
    };
    const pagesRead = {};
    let reads = 0;
    const read = db.get;
    db.get = function (store, ...args) {
      if (store === 'records') reads++;
      return read.call(this, store, ...args);
    };
    try {
      for (const scenario of scenarios) {
        reads = 0;
        await navigate(scenario);
        pagesRead[scenario.name] = reads;
      }
    } finally {
      db.get = read;
    }
    const elapsedMs = Object.fromEntries(scenarios.map(({ name }) => [name, []]));
    for (let sample = 0; sample < samplesPerWorkload; sample++) {
      const offset = sample % scenarios.length;
      for (const scenario of [...scenarios.slice(offset), ...scenarios.slice(0, offset)])
        elapsedMs[scenario.name].push(await navigate(scenario));
    }
    if (engine.view().revision !== revision) throw new Error('Navigation changed the revision');
    return { revision, verifiedCells, pagesRead, elapsedMs };
  } finally {
    engine.close();
  }
}

let browser;
try {
  const bundles = {};
  for (const [variant, commit] of Object.entries(commits)) {
    const contents = git('show', `${commit}:packages/core/src/engine.ts`);
    const bundle = await build({
      stdin: {
        contents: `import { Engine } from './packages/core/src/engine.ts';
import { createSnapshot } from './packages/core/src/model.ts';
import { Database } from './packages/core/src/storage.ts';
(${workload.toString()})(Engine, createSnapshot, Database, ${samplesPerWorkload}).then(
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
          name: 'navigation-engine-variant',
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
    report.bundles[variant] = createHash('sha256').update(bundles[variant]).digest('hex');
  }
  browser = await browsers[browserName].launch();
  report.browser = browser.version();
  const origin = 'http://127.0.0.1:5173';
  for (let pair = 0; pair < pairs; pair++) {
    for (const variant of pair % 2 ? ['candidate', 'baseline'] : ['baseline', 'candidate']) {
      const context = await browser.newContext();
      try {
        const page = await context.newPage();
        await page.route(`${origin}/navigation-paired.html`, (route) =>
          route.fulfill({ contentType: 'text/html', body: '<title>Navigation Worker</title>' }),
        );
        await page.route(`${origin}/navigation-paired.worker.js`, (route) =>
          route.fulfill({ contentType: 'text/javascript', body: bundles[variant] }),
        );
        await page.goto(`${origin}/navigation-paired.html`);
        const result = await page.evaluate(
          () =>
            new Promise((resolve, reject) => {
              const worker = new Worker('/navigation-paired.worker.js', { type: 'module' });
              const timer = setTimeout(() => {
                worker.terminate();
                reject(new Error('Navigation Worker timed out'));
              }, 60_000);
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
        report.samples.push({ pair, variant, ...result });
        save();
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
