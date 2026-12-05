import { expect, test } from '@playwright/test';

const core = `/@fs${process.cwd()}/packages/core/src/index.ts`;
const codec = `/@fs${process.cwd()}/packages/core/src/block-codec.ts`;
const storage = `/@fs${process.cwd()}/tests/e2e/compaction-storage.ts`;

test.beforeEach(async ({ page }) => {
  await page.route('**/engine.worker.js*', async (route) => {
    const response = await route.fetch();
    await route.fulfill({
      response,
      body:
        (await response.text()) +
        `
import { ColumnPage as ProbedPage } from ${JSON.stringify(codec)};
let enabled = false, hold, resume;
let lowercases = 0, recordWrites = 0, pageWrites = 0, pageClones = 0, pageMaps = 0, textDecodes = 0;
const counts = () => ({ lowercases, recordWrites, pageWrites, pageClones, pageMaps, textDecodes });
const textDecode = TextDecoder.prototype.decode;
TextDecoder.prototype.decode = function (...args) {
  const value = textDecode.apply(this, args);
  if (enabled && value.length >= 20000 && value.endsWith('ReplacementProbe')) textDecodes++;
  return value;
};
const pageCells = Object.getOwnPropertyDescriptor(ProbedPage.prototype, 'cells');
Object.defineProperty(ProbedPage.prototype, 'cells', {
  ...pageCells,
  get() {
    if (enabled) pageMaps++;
    return pageCells.get.call(this);
  },
});
const nativeLowercase = String.prototype.toLowerCase;
String.prototype.toLowerCase = function () {
  if (enabled && this.length >= 20000 && this.endsWith('ReplacementProbe')) lowercases++;
  return nativeLowercase.call(this);
};
const nativeClone = self.structuredClone;
self.structuredClone = function (value, options) {
  if (enabled && (value?.['0:0']?.input?.value?.endsWith?.('ReplacementProbe') ||
      value?.['64:0']?.input?.value?.endsWith?.('ReplacementProbe'))) pageClones++;
  return nativeClone(value, options);
};
const nativePut = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (...args) {
  if (enabled && this.name === 'records') {
    recordWrites++;
    if (args[0] instanceof Uint8Array && args[0][0] === 1) pageWrites++;
  }
  return nativePut.apply(this, args);
};
const NativeChannel = self.MessageChannel;
self.MessageChannel = class extends NativeChannel {
  constructor() {
    super();
    if (!hold || !lowercases || (hold === 'staged' ? !pageWrites || lowercases >= 128 : lowercases >= 64))
      return;
    hold = undefined;
    const send = this.port2.postMessage.bind(this.port2);
    this.port2.postMessage = (...args) => {
      resume = () => send(...args);
      postMessage({replacementHeld: counts()});
    };
  }
};
addEventListener('message', ({data}) => {
  if (data.beginReplacementProbe) {
    enabled = true;
    hold = data.hold;
    lowercases = recordWrites = pageWrites = pageClones = pageMaps = textDecodes = 0;
    postMessage({replacementReady: true});
  }
  if (data.endReplacementProbe) {
    enabled = false;
    hold = undefined;
    postMessage({replacementCounts: counts()});
  }
  if (data.method === 'cancelRequest' && resume) {
    resume();
    resume = undefined;
  }
});`,
    });
  });
  await page.goto('/');
});

test('scans case-insensitive text once and writes only the changed page', async ({
  page,
}, testInfo) => {
  const result = await page.evaluate(
    async ({ core, storage }) => {
      const { createWorkbook, openWorkbook }: typeof import('@opensheetjs/core') = await import(
        /* @vite-ignore */ core
      );
      const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
        /* @vite-ignore */ storage
      );
      const database = 'replacement-page-work-' + crypto.randomUUID();
      let book = await createWorkbook(
        { sheets: [{ name: 'Data', rows: 65, columns: 1 }] },
        { database, cacheBytes: 0 },
      );
      try {
        const [sheet] = book.getSheets();
        const suffix = 'Z'.repeat(20000) + 'ReplacementProbe';
        const before = ['İ' + suffix, 'i\u0307' + suffix];
        await sheet
          .range('A1:A65')
          .setValues(Array.from({ length: 65 }, (_, row) => [before[row < 64 ? row % 2 : 1]]));
        await sheet.range('A65').setValues([['redo marker']]);
        await book.undo();
        const worker = (book as unknown as { worker: Worker }).worker;
        const wait = <T>(key: string) =>
          new Promise<T>((resolve) => {
            const listener = ({ data }: MessageEvent) => {
              if (!Object.hasOwn(data, key)) return;
              worker.removeEventListener('message', listener);
              resolve(data[key]);
            };
            worker.addEventListener('message', listener);
          });
        const begin = () => {
          const ready = wait<boolean>('replacementReady');
          worker.postMessage({ beginReplacementProbe: true });
          return ready;
        };
        const end = () => {
          const counts = wait<{
            lowercases: number;
            recordWrites: number;
            pageWrites: number;
            pageClones: number;
            pageMaps: number;
            textDecodes: number;
          }>('replacementCounts');
          worker.postMessage({ endReplacementProbe: true });
          return counts;
        };
        const revision = book.revision;
        const rawBefore = await readCompactionStorage(database, book.id);
        const options = { caseSensitive: false };
        await begin();
        const preview = await book.previewReplaceText(sheet.id, 'i\u0307', 'i\u0307', options);
        const previewWork = await end();
        const rawAfterPreview = await readCompactionStorage(database, book.id);
        await begin();
        const noOp = await book.replaceText(
          sheet.id,
          'i\u0307',
          'i\u0307',
          sheet.range('A65').bounds,
          options,
        );
        const noOpWork = await end();
        const intact = book.revision === revision && book.canRedo;
        await begin();
        await book.replaceText(sheet.id, 'i\u0307', 'i\u0307', undefined, options);
        const writeWork = await end();
        const after = book.revision;
        const state = async () => {
          const range = book.getSheets()[0].range('A1:A65');
          return (await range.getValues()).map(([value]) =>
            value === before[0] ? 'upper' : value === before[1] ? 'lower' : value,
          );
        };
        const changed = await state();
        const undo = await book.undo();
        const restored = await state();
        const redo = await book.redo();
        const id = book.id;
        await book.close();
        book = await openWorkbook(id, { database });
        return {
          revision,
          preview,
          previewWork,
          noOp: noOp === undefined,
          noOpWork,
          intact,
          writeWork,
          unchangedStorage: JSON.stringify(rawBefore) === JSON.stringify(rawAfterPreview),
          after,
          changed,
          undo,
          restored,
          redo,
          reopened: await state(),
        };
      } finally {
        await book.deleteStorage();
        await book.close();
      }
    },
    { core, storage },
  );
  expect(result.preview).toEqual({ revision: result.revision, cells: 32 });
  const work = { preview: result.previewWork, noOp: result.noOpWork, write: result.writeWork };
  await testInfo.attach('replacement-page-work', {
    body: JSON.stringify(work),
    contentType: 'application/json',
  });
  expect(work).toEqual({
    preview: {
      lowercases: 65,
      recordWrites: 0,
      pageWrites: 0,
      pageClones: 0,
      pageMaps: 0,
      textDecodes: 130,
    },
    noOp: {
      lowercases: 1,
      recordWrites: 0,
      pageWrites: 0,
      pageClones: 0,
      pageMaps: 0,
      textDecodes: 2,
    },
    write: {
      lowercases: 65,
      recordWrites: 3,
      pageWrites: 1,
      pageClones: 0,
      pageMaps: 1,
      textDecodes: 195,
    },
  });
  expect(result.noOp && result.intact && result.unchangedStorage).toBe(true);
  expect(result.after).toBe(result.revision + 1);
  expect(result.changed).toEqual(Array(65).fill('lower'));
  expect(result.undo && result.redo).toBe(true);
  expect(result.restored).toEqual(
    Array.from({ length: 65 }, (_, row) => (row < 64 && row % 2 === 0 ? 'upper' : 'lower')),
  );
  expect(result.reopened).toEqual(result.changed);
});

test('cancels long replacements during preview and after staging a page', async ({ page }) => {
  const result = await page.evaluate(
    async ({ core, storage }) => {
      const { createWorkbook, openWorkbook }: typeof import('@opensheetjs/core') = await import(
        /* @vite-ignore */ core
      );
      const { readCompactionStorage }: typeof import('./compaction-storage.js') = await import(
        /* @vite-ignore */ storage
      );
      const database = 'long-replacement-' + crypto.randomUUID();
      let book = await createWorkbook(
        { sheets: [{ name: 'Data', rows: 128, columns: 1 }] },
        { database, cacheBytes: 0 },
      );
      type Counts = {
        lowercases: number;
        recordWrites: number;
        pageWrites: number;
        pageClones: number;
        pageMaps: number;
        textDecodes: number;
      };
      try {
        const [sheet] = book.getSheets();
        const suffix = 'Z'.repeat(20000) + 'ReplacementProbe';
        const original = 'İ' + suffix;
        const expected = 'new' + suffix;
        await sheet.range('A1:A128').setValues(Array.from({ length: 128 }, () => [original]));
        await sheet.range('A128').setValues([['redo marker']]);
        await book.undo();
        const worker = (book as unknown as { worker: Worker }).worker;
        const wait = <T>(key: string) =>
          new Promise<T>((resolve) => {
            const listener = ({ data }: MessageEvent) => {
              if (!Object.hasOwn(data, key)) return;
              worker.removeEventListener('message', listener);
              resolve(data[key]);
            };
            worker.addEventListener('message', listener);
          });
        const revision = book.revision;
        const rawPrior = await readCompactionStorage(database, book.id);
        const command = {
          type: 'core.cells.replace' as const,
          payload: {
            sheetId: sheet.id,
            query: 'i\u0307',
            replacement: 'new',
            caseSensitive: false,
          },
        };
        const cancelled = [];
        for (const hold of ['preview', 'staged'] as const) {
          const ready = wait<boolean>('replacementReady');
          worker.postMessage({ beginReplacementProbe: true, hold });
          await ready;
          const controller = new AbortController();
          const held = wait<Counts>('replacementHeld');
          const request =
            hold === 'preview'
              ? book.previewReplaceText(sheet.id, 'i\u0307', 'new', {
                  caseSensitive: false,
                  signal: controller.signal,
                })
              : book.execute(command, { signal: controller.signal });
          const pending = request.then(
            () => 'completed',
            (error: { code: string }) => error.code,
          );
          const checkpoint = await Promise.race([held, pending.then(() => null)]);
          controller.abort();
          const code = await pending;
          const finished = wait<Counts>('replacementCounts');
          worker.postMessage({ endReplacementProbe: true });
          await finished;
          const raw = await readCompactionStorage(database, book.id);
          cancelled.push({
            checkpoint,
            code,
            revision: book.revision,
            redo: book.canRedo,
            sameStorage: JSON.stringify(raw) === JSON.stringify(rawPrior),
          });
        }
        const preview = await book.previewReplaceText(sheet.id, 'i\u0307', 'new', {
          caseSensitive: false,
        });
        await book.execute(command);
        const committed = await sheet.range('A1:A128').getValues();
        const id = book.id;
        await book.close();
        book = await openWorkbook(id, { database });
        const reopened = await book.getSheets()[0].range('A1:A128').getValues();
        const undo = await book.undo();
        const undone = await book.getSheets()[0].range('A1:A128').getValues();
        return {
          revision,
          cancelled,
          preview,
          committed: committed.every(([value]) => value === expected),
          reopened: reopened.every(([value]) => value === expected),
          undo,
          restored: undone.every(([value]) => value === original),
        };
      } finally {
        await book.deleteStorage();
        await book.close();
      }
    },
    { core, storage },
  );
  const [preview, staged] = result.cancelled;
  for (const stage of [preview, staged]) {
    expect(stage).toMatchObject({
      code: 'ABORTED',
      revision: result.revision,
      redo: true,
      sameStorage: true,
    });
  }
  expect(preview.checkpoint).toMatchObject({ pageWrites: 0, recordWrites: 0, pageMaps: 0 });
  expect(preview.checkpoint!.lowercases).toBeGreaterThan(0);
  expect(preview.checkpoint!.lowercases).toBeLessThan(64);
  expect(staged.checkpoint).toMatchObject({ pageWrites: 1 });
  expect(staged.checkpoint!.lowercases).toBeGreaterThanOrEqual(64);
  expect(staged.checkpoint!.lowercases).toBeLessThan(128);
  expect(result.preview).toEqual({ revision: result.revision, cells: 128 });
  expect(result.committed && result.reopened && result.undo && result.restored).toBe(true);
});
