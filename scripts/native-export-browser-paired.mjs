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
    'Usage: node scripts/native-export-browser-paired.mjs NEW_REPORT BASE_COMMIT [BROWSER] [CANDIDATE_COMMIT]',
  );
const git = (...args) => execFileSync('git', args, { encoding: 'utf8' }).trim();
const commits = {
  baseline: git('rev-parse', '--verify', `${baseline}^{commit}`),
  candidate: git('rev-parse', '--verify', `${candidate}^{commit}`),
};
const hash = (bytes) => createHash('sha256').update(bytes).digest('hex');
const sourcePath = 'packages/core/src/block-codec.ts';
const fixture = { pages: 32, rowsPerPage: 64, columns: 32, passes: 3, pairs: 3 };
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

async function workload(Workbook, createWorkbookFile, BinaryReader, decodeBlock, fixture) {
  const { pages, rowsPerPage, columns, passes } = fixture;
  const cellsPerPage = rowsPerPage * columns;
  const file = createWorkbookFile({
    sheets: [{ name: 'Export', rows: pages * rowsPerPage, columns }],
  });
  file.styles = [{ italic: true }, { bold: true }];
  const styled = (page) => page % 2 === 1;
  const cached = (page) => page % 4 >= 2;
  const scalar = (page, slot, edited) => {
    const index = page * cellsPerPage + slot;
    if (edited && index === 0) return -41;
    return slot % 2 ? `Product ${index % 97}, lot ${index % 37}, payload ${index % 1024}` : index;
  };
  file.sheets[0].blocks = Array.from({ length: pages }, (_, row) => {
    const numbers = { positions: [], values: [] };
    const strings = { positions: [], values: [] };
    for (let slot = cached(row) ? 1 : 0; slot < cellsPerPage; slot++) {
      const value = scalar(row, slot, false);
      const column = typeof value === 'number' ? numbers : strings;
      column.positions.push(slot);
      column.values.push(value);
    }
    return {
      row,
      column: 0,
      data: {
        numbers,
        strings,
        ...(styled(row)
          ? { styles: [[1, 1, 1]], notes: { positions: [1], values: ['Verified note'] } }
          : {}),
        ...(cached(row)
          ? {
              formulas: { positions: [0], values: ['TYPE(1)'] },
              cached: { positions: [0], values: [{ type: 'number', value: 0 }] },
              cachedNegativeZero: [0],
            }
          : {}),
      },
    };
  });
  const book = new Workbook(file, {
    database: `native-export-paired-${crypto.randomUUID()}`,
    workerFactory: () => new Worker('/native-export.worker.js', { type: 'module' }),
  });
  const elapsedMs = { importedRevision: [], editedRevision: [] };
  const fileBytes = { importedRevision: [], editedRevision: [] };
  const verifiedCells = { importedRevision: 0, editedRevision: 0 };
  const verify = async (blob, revision, edited) => {
    const reader = await BinaryReader.open(blob);
    if (
      reader.directory.length !== pages ||
      reader.metadata.revision !== revision ||
      reader.metadata.styles.length !== 1 ||
      reader.metadata.styles[0].bold !== true
    )
      throw new Error('Wrong backup metadata');
    for (const [index, entry] of reader.directory.entries()) {
      const page = decodeBlock(await reader.page(index));
      const records = page.scanOffsets();
      if (
        entry.sheet !== 0 ||
        entry.row !== index ||
        entry.column !== 0 ||
        page.row !== entry.row ||
        page.column !== entry.column ||
        records.length !== cellsPerPage
      )
        throw new Error(`Wrong page ${index}`);
      for (let slot = 0; slot < cellsPerPage; slot++) {
        const cell = page.cell(slot);
        const hasStyle = styled(index) && slot === 1;
        const hasFormula = cached(index) && slot === 0;
        const value = scalar(index, slot, edited);
        if (
          records[slot] !== slot ||
          (hasFormula
            ? cell.input.type !== 'formula' || cell.input.expression !== 'TYPE(1)'
            : cell.input.type !== typeof value || cell.input.value !== value) ||
          cell.styleId !== (hasStyle ? 's0' : undefined) ||
          cell.note !== (hasStyle ? 'Verified note' : undefined) ||
          (hasFormula && !edited
            ? cell.cached?.type !== 'number' || !Object.is(cell.cached.value, -0)
            : cell.cached !== undefined)
        )
          throw new Error(`Wrong cell in exported page ${index} at slot ${slot}`);
      }
    }
    return reader.directory.length * cellsPerPage;
  };
  try {
    await book.ready();
    for (const edited of [false, true]) {
      if (edited)
        await book
          .getSheets()[0]
          .range('A1')
          .setValues([[-41]]);
      // Drain scheduled compression before timing this revision.
      await book.rpc('compact', [pages * 4 + 32]);
      const revision = book.revision;
      const phase = edited ? 'editedRevision' : 'importedRevision';
      for (let pass = 0; pass <= passes; pass++) {
        const chunks = [];
        const start = performance.now();
        for await (const chunk of book.streamBinary()) chunks.push(chunk);
        const elapsed = performance.now() - start;
        const blob = new Blob(chunks);
        verifiedCells[phase] += await verify(blob, revision, edited);
        if (book.revision !== revision) throw new Error('Workbook changed during export');
        if (pass) {
          elapsedMs[phase].push(elapsed);
          fileBytes[phase].push(blob.size);
        }
      }
    }
    return { elapsedMs, fileBytes, verifiedCells };
  } finally {
    await book.close();
  }
}

let browser;
try {
  const bundles = {};
  for (const [variant, commit] of Object.entries(commits)) {
    const source = execFileSync('git', ['show', `${commit}:${sourcePath}`]);
    const options = {
      bundle: true,
      format: 'esm',
      platform: 'browser',
      write: false,
      minify: true,
      plugins: [
        {
          name: 'native-export-variant',
          setup(builder) {
            builder.onLoad({ filter: /\/core\/src\/block-codec\.ts$/ }, () => ({
              contents: source.toString(),
              loader: 'ts',
              resolveDir: resolve('packages/core/src'),
            }));
          },
        },
      ],
    };
    const client = await build({
      ...options,
      stdin: {
        contents: `import { Workbook } from './packages/core/src/workbook.ts';
import { createWorkbookFile } from './packages/core/src/file-codec.ts';
import { BinaryReader } from './packages/core/src/binary-file.ts';
import { decodeBlock } from './packages/core/src/block-codec.ts';
globalThis.measureNativeExport = () =>
  (${workload.toString()})(Workbook, createWorkbookFile, BinaryReader, decodeBlock, ${JSON.stringify(fixture)});`,
        resolveDir: process.cwd(),
      },
    });
    const worker = await build({
      ...options,
      entryPoints: ['packages/core/src/engine.worker.js'],
    });
    const clientBytes = Buffer.from(client.outputFiles[0].contents);
    const workerBytes = Buffer.from(worker.outputFiles[0].contents);
    bundles[variant] = { client: clientBytes, worker: workerBytes };
    report.bundles[variant] = {
      client: hash(clientBytes),
      worker: hash(workerBytes),
      codec: hash(source),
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
        const { client, worker } = bundles[variant];
        await page.route(`${origin}/native-export.html`, (route) =>
          route.fulfill({
            contentType: 'text/html',
            body: '<title>Native binary export</title><script type="module" src="/native-export.js"></script>',
          }),
        );
        await page.route(`${origin}/native-export.js`, (route) =>
          route.fulfill({ contentType: 'text/javascript', body: client }),
        );
        await page.route(`${origin}/native-export.worker.js`, (route) =>
          route.fulfill({ contentType: 'text/javascript', body: worker }),
        );
        await page.goto(`${origin}/native-export.html`);
        await page.waitForFunction(() => typeof globalThis.measureNativeExport === 'function');
        const sample = await page.evaluate(() => globalThis.measureNativeExport());
        report.samples.push({ pair, variant, ...sample });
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
