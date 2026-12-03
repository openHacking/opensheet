import { chromium, firefox, webkit } from '@playwright/test';
import { createWorkbookFile } from '../packages/core/dist/index.js';
import { writeFileSync } from 'node:fs';
import { cpus, release } from 'node:os';
import { sourceFingerprint } from './benchmark-fingerprint.mjs';

const args = process.argv.slice(2);
const coldReopen = args.includes('--cold-reopen');
const [output, engine = 'chromium', url = 'http://127.0.0.1:5173/'] = args.filter(
  (arg) => arg !== '--cold-reopen',
);
if (!output || !['chromium', 'firefox', 'webkit'].includes(engine))
  throw new Error(
    'Usage: node scripts/recalculation-worker-timing.mjs NEW_REPORT [chromium|firefox|webkit] [URL] [--cold-reopen]',
  );
const report = {
  startedAt: new Date().toISOString(),
  engine,
  coldReopen,
  url,
  sourceFingerprint: sourceFingerprint(),
  cpu: cpus()[0]?.model,
  platform: `${process.platform}/${process.arch}/${release()}`,
  scope: [
    'Development-server direct Workbook Worker with opt-in operation timing and three fresh contexts.',
    coldReopen
      ? 'Each workload uses a new Worker opened on the persisted data, then repeats its read. Cold refers to application caches.'
      : 'Five source edits per context.',
    'All outputs checked after timing. Formula elapsed time includes dependency pages and scheduling. No production asset, UI, peak memory, other devices or reference acceptance.',
  ].join(' '),
  rounds: [],
};
const save = (flag = 'w') =>
  writeFileSync(output, JSON.stringify(report, null, 2) + '\n', { flag });
save('wx');
let browser;
try {
  browser = await { chromium, firefox, webkit }[engine].launch();
  report.browser = browser.version();
  for (let round = 0; round < 3; round++) {
    const context = await browser.newContext();
    try {
      const page = await context.newPage();
      await page.goto(url);
      const result = await page.evaluate(
        async ({ moduleUrl, file, coldReopen }) => {
          const { Workbook, openWorkbook } = await import(/* @vite-ignore */ moduleUrl);
          let lastRead;
          const options = {
            onOperationTiming: (timing) => {
              if (timing.method === 'read') lastRead = timing;
            },
          };
          let book = await new Workbook(file, options).ready();
          try {
            const [source, fan, chain, overlap] = book.getSheets();
            const pageStarts = Array.from({ length: coldReopen ? 8 : 1 }, (_, i) => 1 + i * 64);
            const valuesPerPage = 32 / pageStarts.length;
            const dependencyRanges = pageStarts.map((start) => {
              const end = start + valuesPerPage - 1;
              return `Source!$A$${start}:$A$${end}`;
            });
            const roots = pageStarts.map((start) => `Source!$A$${start}`);
            const root = coldReopen ? `SUM(${roots.join(',')})` : roots[0];
            for (const start of pageStarts) {
              const end = start + valuesPerPage - 1;
              await source
                .range(`A${start}:A${end}`)
                .setValues(Array.from({ length: valuesPerPage }, () => [1]));
            }
            await fan
              .range('A1:B128')
              .setFormulas(Array.from({ length: 128 }, (_, i) => [`${root}+${i}`, `${i}+1000`]));
            await chain
              .range('A1:A128')
              .setFormulas(Array.from({ length: 128 }, (_, i) => [i ? `A${i}+1` : root]));
            await overlap
              .range('A1:A128')
              .setFormulas(
                Array.from({ length: 128 }, (_, i) => [`SUM(${dependencyRanges.join(',')})+${i}`]),
              );
            const verify = async (target, workload) => {
              const outputs = [];
              const [, fan, chain, overlap] = book.getSheets();
              for (const [name, sheet, range] of [
                ['fanout', fan, 'A1:B128'],
                ['chain', chain, 'A1:A128'],
                ['overlap', overlap, 'A1:A128'],
              ]) {
                if (workload && name !== workload) continue;
                lastRead = undefined;
                const start = performance.now();
                const values = await sheet.range(range).getValues();
                const elapsedMs = performance.now() - start;
                const formula = lastRead?.read?.formula;
                const expectedCells = name === 'fanout' ? 256 : 128;
                if (
                  formula?.cells !== expectedCells ||
                  formula.elapsedMs < 0 ||
                  formula.elapsedMs > lastRead.executionMs ||
                  formula.pages.storageMs + formula.pages.decodeMs > formula.elapsedMs + 1
                )
                  throw new Error(
                    `Invalid formula timing for ${name}: ${JSON.stringify(lastRead)}`,
                  );
                outputs.push({ name, elapsedMs, timing: lastRead });
                for (let i = 0; i < 128; i++) {
                  const expected = target + i + (name === 'overlap' ? 31 : pageStarts.length - 1);
                  if (values[i][0] !== expected || (name === 'fanout' && values[i][1] !== i + 1000))
                    throw new Error(`Wrong ${name} output ${i}`);
                }
              }
              return outputs;
            };
            if (coldReopen) {
              const reopenSamples = [];
              const id = book.id;
              for (const workload of ['fanout', 'chain', 'overlap']) {
                await book.close();
                book = undefined;
                book = await openWorkbook(id, options);
                const [cold] = await verify(1, workload);
                const [warm] = await verify(1, workload);
                const coldPages = cold.timing.read;
                const warmPages = warm.timing.read;
                const coldFormula = coldPages.formula.pages;
                const warmFormula = warmPages.formula.pages;
                if (
                  coldPages.cacheMisses !== 2 ||
                  coldFormula.cacheMisses !== pageStarts.length ||
                  coldFormula.absentPages !== 0 ||
                  warmPages.cacheMisses !== 0 ||
                  warmFormula.cacheHits + warmFormula.cacheMisses + warmFormula.absentPages !== 0
                )
                  throw new Error(`Unexpected cold or warm page counts in ${workload}`);
                reopenSamples.push({ workload, cold, warm });
              }
              return { reopenSamples, dependencyPages: pageStarts.length, verifiedOutputs: 1024 };
            }
            const firstRead = await verify(1);
            const secondRead = await verify(1);
            for (const { name, timing } of secondRead) {
              const pages = timing.read.formula.pages;
              if (pages.cacheHits || pages.cacheMisses || pages.absentPages)
                throw new Error(`Expected warm formula results in ${name}`);
            }
            const samples = [];
            for (let target = 2; target <= 6; target++) {
              await source.range('A1').setValues([[target]]);
              samples.push({ target, outputs: await verify(target) });
            }
            return { firstRead, secondRead, samples, verifiedOutputsPerSample: 512 };
          } finally {
            if (book) {
              try {
                await book.deleteStorage();
              } finally {
                book.dispose();
              }
            }
          }
        },
        {
          moduleUrl: `/@fs${process.cwd()}/packages/core/src/index.ts`,
          coldReopen,
          file: createWorkbookFile({
            sheets: ['Source', 'Fan', 'Chain', 'Overlap'].map((name) => ({
              name,
              rows: coldReopen && name === 'Source' ? 512 : 128,
              columns: 2,
            })),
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
  report.completed = true;
} catch (error) {
  report.error = String(error);
  throw error;
} finally {
  await browser?.close();
  save();
}
