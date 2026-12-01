import { expect, test } from '@playwright/test';

test('aborting a queued command leaves the active and later operations intact', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async (url) => {
    const { createWorkbookFile } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    await app.load(
      createWorkbookFile({ sheets: [{ name: 'Command queue', rows: 12000, columns: 2 }] }),
    );
    let book = app.getWorkbook();
    let sheet = book.getSheets()[0];
    for (let row = 0; row < 12000; row += 4000) {
      await sheet
        .range(`A${row + 1}:A${row + 4000}`)
        .setValues(Array.from({ length: 4000 }, () => ['needle']));
    }
    const revision = book.revision;
    const preAborted = new AbortController();
    preAborted.abort();
    const errorCode = (error: { code: string }) => error.code;
    const beforeDispatch = await sheet
      .range('B1:B2')
      .fillSeries({ start: 2, signal: preAborted.signal })
      .then(() => 'success', errorCode);
    const search = book.search(sheet.id, 'needle');
    const controller = new AbortController();
    const queued = book
      .execute(
        {
          type: 'core.cells.set',
          payload: {
            sheetId: sheet.id,
            cells: [{ row: 0, column: 1, input: { type: 'string', value: 'cancelled' } }],
          },
        },
        { signal: controller.signal },
      )
      .then(() => 'success', errorCode);
    const later = sheet.range('B2').setValues([['preserved']]);
    controller.abort();
    const [found, cancelled] = await Promise.all([search, queued, later]);
    const persistence = book.persistenceState;
    book = await app.open(book.id);
    sheet = book.getSheets()[0];
    return {
      beforeDispatch,
      found,
      cancelled,
      persistence,
      revision,
      reopenedRevision: book.revision,
      values: await sheet.range('B1:B2').getValues(),
    };
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.beforeDispatch).toBe('ABORTED');
  expect(result.cancelled).toBe('ABORTED');
  expect(result.found.count).toBe(12000);
  expect(result.persistence).toMatchObject({ pending: 0, state: 'saved' });
  expect(result.reopenedRevision).toBe(result.revision + 1);
  expect(result.values).toEqual([[null], ['preserved']]);
});

for (const boundary of ['pending', 'committed'] as const) {
  test(`fill cancellation respects the ${boundary} head transaction`, async ({ page }) => {
    if (boundary === 'pending') {
      await page.route('**/engine.worker.js*', async (route) => {
        const response = await route.fetch();
        await route.fulfill({
          response,
          body:
            (await response.text()) +
            `
let fillRequest, holdHead = false;
addEventListener('message', ({data}) => {
  if (data.method === 'execute' && data.args[0][0]?.type === 'core.cells.fillLeft') fillRequest = data.id;
  if (data.method === 'cancelRequest' && data.args[0] === fillRequest) holdHead = false;
});
const originalFillHead = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (...args) {
  const put = originalFillHead.apply(this, args);
  if (this.name !== 'heads' || fillRequest === undefined) return put;
  const transaction = this.transaction;
  put.addEventListener('success', () => {
    holdHead = true;
    const keepAlive = () => {
      if (holdHead) transaction.objectStore('heads').get(args[1]).onsuccess = keepAlive;
    };
    keepAlive();
    postMessage({ fillHeadPending: true });
  });
  transaction.addEventListener('abort', () => postMessage({ fillHeadAborted: true }));
  return put;
};`,
        });
      });
    }
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const before = await page.evaluate(async (boundary) => {
      const book = window.opensheet.getWorkbook();
      const sheet = book.getSheets()[0];
      await sheet.range('A1:B1').setValues([['original', 'replacement']]);
      const worker = (book as unknown as { worker: Worker }).worker;
      const controller = new AbortController();
      Object.assign(window, { abortFill: () => controller.abort() });
      if (boundary === 'pending') {
        worker.addEventListener('message', ({ data }) => {
          if (data.fillHeadPending) Object.assign(window, { fillReached: true });
          if (data.fillHeadAborted) Object.assign(window, { fillHeadAborted: true });
        });
      } else {
        const postMessage = worker.postMessage;
        const handle = worker.onmessage!;
        let fillRequest: number | undefined;
        worker.postMessage = function (message, options) {
          if (message.method === 'execute') fillRequest = message.id;
          return Reflect.apply(postMessage, this, [message, options]);
        };
        worker.onmessage = (event) => {
          if (event.data.id !== fillRequest || fillRequest === undefined || event.data.error) {
            handle.call(worker, event);
            return;
          }
          worker.onmessage = handle;
          worker.postMessage = postMessage;
          Object.assign(window, {
            fillReached: true,
            deliverFill: () => handle.call(worker, event),
          });
        };
      }
      const revision = book.revision;
      const fillOutcome = sheet
        .range('A1:B1')
        .fillLeft({ signal: controller.signal })
        .then(
          (commit) => ({ revision: commit?.revision }),
          (error) => ({ error: error.code }),
        );
      Object.assign(window, { fillOutcome });
      return { id: book.id, revision };
    }, boundary);
    await page.waitForFunction(() => 'fillReached' in window);
    await page.evaluate(() => Reflect.get(window, 'abortFill')());
    if (boundary === 'committed') await page.evaluate(() => Reflect.get(window, 'deliverFill')());
    const state = await page.evaluate(async () => {
      const result = await Reflect.get(window, 'fillOutcome');
      const book = window.opensheet.getWorkbook();
      return {
        result,
        persistence: book.persistenceState,
        aborted: Reflect.get(window, 'fillHeadAborted') === true,
      };
    });
    const committed = boundary === 'committed';
    expect(state.result).toEqual(
      committed ? { revision: before.revision + 1 } : { error: 'ABORTED' },
    );
    expect(state.persistence).toMatchObject({ state: 'saved', pending: 0 });
    expect(state.aborted).toBe(!committed);
    const recovered = await page.evaluate(async (id) => {
      const book = await window.opensheet.open(id);
      return {
        revision: book.revision,
        values: await book.getSheets()[0].range('A1:B1').getValues(),
      };
    }, before.id);
    expect(recovered).toEqual(
      committed
        ? { revision: before.revision + 1, values: [['replacement', 'replacement']] }
        : { revision: before.revision, values: [['original', 'replacement']] },
    );
  });
}
