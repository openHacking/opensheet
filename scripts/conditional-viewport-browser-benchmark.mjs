import { chromium, firefox, webkit } from '@playwright/test';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { arch, cpus, platform, release, totalmem } from 'node:os';
import { localBuildFingerprint } from './benchmark-fingerprint.mjs';

const [output, browserName = 'chromium', address = 'http://127.0.0.1:4179/'] =
  process.argv.slice(2);
const launchers = { chromium, firefox, webkit };
if (!output || !Object.hasOwn(launchers, browserName))
  throw new Error(
    'Usage: node scripts/conditional-viewport-browser-benchmark.mjs NEW_REPORT [chromium|firefox|webkit] [PREVIEW_URL]',
  );
const url = new URL(address);
url.hash = 'performance';
const directory = 'apps/playground/dist';
const artifacts = [
  'index.html',
  ...readdirSync(`${directory}/assets`).map((file) => `assets/${file}`),
];
for (const file of artifacts) {
  const response = await fetch(new URL(file, url));
  if (
    !response.ok ||
    !readFileSync(`${directory}/${file}`).equals(Buffer.from(await response.arrayBuffer()))
  )
    throw new Error(`Preview does not serve the local production build: ${file}`);
}

const viewport = { width: 1280, height: 800 };
const report = {
  date: new Date().toISOString(),
  browserName,
  host: {
    platform: platform(),
    release: release(),
    arch: arch(),
    cpu: cpus()[0].model,
    memoryBytes: totalmem(),
  },
  node: process.version,
  headless: true,
  viewport,
  build: localBuildFingerprint(),
  artifactsVerified: artifacts.length,
  timing:
    'Programmatic scroll to grid.ready() with a visible-coordinate assertion inside each style RPC. Pixel checks follow timing. Four warm-up scrolls precede 24 timed scrolls in each run.',
  scenarios: [],
};
const save = () => writeFileSync(output, JSON.stringify(report, null, 2) + '\n');
writeFileSync(output, '', { flag: 'wx' });
const browser = await launchers[browserName].launch();
try {
  report.browserVersion = browser.version();
  for (const count of [100_000, 1_000_000]) {
    const page = await browser.newPage({ viewport, deviceScaleFactor: 1 });
    try {
      await page.goto(url.href);
      await page.locator('#scene-title').filter({ hasText: 'Performance Lab' }).waitFor();
      await page.waitForFunction(() => !document.querySelector('#scene-select').disabled);
      const result = await page.evaluate(async (count) => {
        const app = window.opensheet;
        const book = app.getWorkbook();
        await book.generate(count);
        const [sheet] = book.getSheets();
        const { rowCount: rows, columnCount: columns } = sheet;
        if (rows * columns !== count || columns !== 100)
          throw new Error('Unexpected generated dimensions');

        const positions = Array.from({ length: 28 }, (_, i) => ({
          row: 32 + ((Math.floor(i / 4) * 1103) % (rows - 96)) + (i % 4) * 3,
          column: (Math.floor(i / 4) * 13) % (columns - 16),
        }));
        const rect = (row, column, height, width) => ({
          startRow: row,
          startColumn: column,
          endRow: row + height,
          endColumn: column + width,
        });
        const base = '#e4ebf5';
        const colors = ['#b71227', '#117740', '#593beb'];
        await book.transaction({}, async (tx) => {
          const [data] = tx.getSheets();
          for (const { row, column } of positions) {
            const sample = data.range(rect(row, column, 2, 3));
            await sample.setValues([
              [100, 'Flag', 1],
              [-100, 'Other', -100],
            ]);
            await sample.setStyle({ background: base });
          }
        });
        const range = rect(0, 0, rows, columns);
        const rules = [
          {
            id: 'numeric',
            range,
            condition: { kind: 'number', operator: 'gte', first: 100 },
            style: { background: colors[0] },
            stopIfTrue: true,
          },
          {
            id: 'text',
            range,
            condition: { kind: 'text', operator: 'equals', value: 'flag', caseSensitive: false },
            style: { background: colors[1] },
            stopIfTrue: true,
          },
          {
            id: 'formula',
            range,
            condition: { kind: 'formula', expression: 'A1<-50' },
            style: { background: colors[2] },
            stopIfTrue: true,
          },
          ...Array.from({ length: 125 }, (_, n) => {
            const start = Math.floor((n * rows) / 125);
            const end = Math.floor(((n + 1) * rows) / 125);
            return {
              id: `band-${n}`,
              range: rect(start, 0, end - start, columns),
              condition: { kind: 'number', operator: 'gt', first: 1e12 },
              style: { italic: true },
              stopIfTrue: false,
            };
          }),
        ];
        await app.attachWorkbook(book);
        const grid = app.getGrid();
        const { scroller } = grid;
        const canvas = grid.element.querySelector('canvas');
        const ctx = canvas.getContext('2d');
        const top = 30,
          left = 48,
          height = 30,
          width = 128;
        const rgb = (hex) =>
          [1, 3, 5].map((offset) => Number.parseInt(hex.slice(offset, offset + 2), 16));
        const baseline = Array.from({ length: 6 }, () => rgb(base));
        const expected = [colors[0], colors[1], base, colors[2], base, colors[2]].map(rgb);
        const read = book.readViewportConditionalStyles.bind(book);
        let calls = [];
        book.readViewportConditionalStyles = async (id, cells, revision, signal) => {
          const started = performance.now();
          const row = Math.floor(scroller.scrollTop / height);
          const column = Math.floor(scroller.scrollLeft / width);
          const endRow = Math.min(
            rows,
            Math.ceil((scroller.scrollTop + scroller.clientHeight - top) / height),
          );
          const endColumn = Math.min(
            columns,
            Math.ceil((scroller.scrollLeft + scroller.clientWidth - left) / width),
          );
          const keys = new Set(cells.map((cell) => cell.row * columns + cell.column));
          if (
            id !== sheet.id ||
            revision !== book.revision ||
            keys.size !== cells.length ||
            cells.length !== (endRow - row) * (endColumn - column) ||
            cells.some(
              (cell) =>
                cell.row < row ||
                cell.row >= endRow ||
                cell.column < column ||
                cell.column >= endColumn,
            )
          )
            throw new Error(`Request differs from the visible rectangle at ${row},${column}`);
          const styles = await read(id, cells, revision, signal);
          calls.push({ cells: cells.length, ms: performance.now() - started });
          return styles;
        };
        const runs = [];
        for (const [round, enabled] of [
          [1, false],
          [1, true],
          [2, true],
          [2, false],
          [3, false],
          [3, true],
        ]) {
          await sheet.setConditionalFormats(enabled ? rules : []);
          await grid.ready();
          const samples = [];
          for (const [index, { row, column }] of positions.entries()) {
            calls = [];
            const started = performance.now();
            scroller.scrollTop = row * height;
            scroller.scrollLeft = column * width;
            await grid.ready();
            const ms = performance.now() - started;
            if (scroller.scrollTop !== row * height || scroller.scrollLeft !== column * width)
              throw new Error(`Scroll target clamped at ${row},${column}`);
            if (calls.length !== Number(enabled))
              throw new Error(
                `Expected ${Number(enabled)} style requests at ${row},${column}; got ${calls.length}`,
              );
            const palette = enabled ? expected : baseline;
            for (const [i, color] of palette.entries()) {
              const x = left + (i % 3) * width + 10;
              const y = top + Math.floor(i / 3) * height + 8;
              const pixel = ctx.getImageData(x, y, 1, 1).data;
              if (color.some((part, j) => part !== pixel[j]))
                throw new Error(
                  `Unexpected pixel at ${row},${column} + ${i}: ${Array.from(pixel)}`,
                );
            }
            if (index >= 4) {
              const [call] = calls;
              samples.push({
                row,
                column,
                scrollToPaintMs: ms,
                styleRpcMs: call?.ms ?? null,
                cells: call?.cells ?? 0,
              });
            }
          }
          runs.push({ round, rules: enabled ? rules.length : 0, samples });
        }
        return {
          rows,
          columns,
          canvasWidth: canvas.width,
          canvasHeight: canvas.height,
          verifiedPixels: runs.length * positions.length * expected.length,
          runs,
        };
      }, count);
      report.scenarios.push({ count, ...result });
      save();
      console.log(
        `${browserName} verified ${result.verifiedPixels} pixels on a ${count}-cell worksheet`,
      );
    } finally {
      await page.close();
    }
  }
} catch (error) {
  report.error = String(error);
  save();
  throw error;
} finally {
  await browser.close();
}
