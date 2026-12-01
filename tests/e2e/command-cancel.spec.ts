import { expect, test } from '@playwright/test';
import { workbookTool } from './workbook-tools.js';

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

test('transaction cancellation discards collected commands without cancelling concurrent reads', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('A1').setValues([['original']]);
    const revision = book.revision;
    const preAborted = new AbortController();
    preAborted.abort();
    let called = false;
    const errorCode = (error: { code: string }) => error.code;
    const before = await book
      .transaction({ signal: preAborted.signal }, async () => {
        called = true;
      })
      .then(() => 'success', errorCode);
    const controller = new AbortController();
    let collected!: () => void;
    let release!: () => void;
    const ready = new Promise<void>((resolve) => {
      collected = resolve;
    });
    const held = new Promise<void>((resolve) => {
      release = resolve;
    });
    const transaction = book
      .transaction({ signal: controller.signal }, async (tx) => {
        await tx
          .getSheets()[0]
          .range('A1')
          .setValues([['cancelled']]);
        collected();
        await held;
      })
      .then(() => 'success', errorCode);
    await ready;
    const read = book.search(sheet.id, 'original');
    controller.abort();
    release();
    const [cancelled, found] = await Promise.all([transaction, read]);
    return {
      before,
      called,
      cancelled,
      match: found.match,
      revision,
      after: book.revision,
      persistence: book.persistenceState,
      values: await sheet.range('A1').getValues(),
    };
  });
  expect(result).toMatchObject({
    before: 'ABORTED',
    called: false,
    cancelled: 'ABORTED',
    match: { row: 0, column: 0 },
    persistence: { pending: 0, state: 'saved' },
    values: [['original']],
  });
  expect(result.after).toBe(result.revision);
});

for (const [kind, boundary] of [
  ['directional', 'pending'],
  ['directional', 'committed'],
  ['numeric', 'pending'],
  ['date', 'pending'],
  ['date', 'committed'],
] as const) {
  test(`${kind} fill cancellation respects the ${boundary} head transaction`, async ({ page }) => {
    if (boundary === 'pending') {
      await page.route('**/engine.worker.js*', async (route) => {
        const response = await route.fetch();
        await route.fulfill({
          response,
          body:
            (await response.text()) +
            `
let fillRequest, holdHead = false, heldOnce = false;
addEventListener('message', ({data}) => {
  if (data.method === 'execute' && ['core.cells.fillLeft', 'core.cells.fillSeries'].includes(data.args[0][0]?.type)) fillRequest = data.id;
  if (data.method === 'cancelRequest' && data.args[0] === fillRequest) holdHead = false;
});
const originalFillHead = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (...args) {
  const put = originalFillHead.apply(this, args);
  if (this.name !== 'heads' || fillRequest === undefined || heldOnce) return put;
  heldOnce = true;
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
    const before = await page.evaluate(
      async ({ boundary, kind }) => {
        const app = window.opensheet;
        const book = app.getWorkbook();
        const sheet = book.getSheets()[0];
        await sheet.range('A1:B1').setValues([['original', 'replacement']]);
        await sheet.range('A1:B1').setStyle({ bold: true, numberFormat: '0.00' });
        app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:B1').bounds });
        const style = book.getStyle((await book.getCell(sheet.id, 0, 0))?.styleId);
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
        if (kind === 'directional') {
          const fillOutcome = sheet
            .range('A1:B1')
            .fillLeft({ signal: controller.signal })
            .then(
              (commit) => ({ revision: commit?.revision }),
              (error) => ({ error: error.code }),
            );
          Object.assign(window, { fillOutcome });
        }
        return { id: book.id, revision, style };
      },
      { boundary, kind },
    );
    const dialog = page.getByRole('dialog', { name: 'Fill series' });
    const save = dialog.getByRole('button', { name: 'Fill series', exact: true });
    const cancel = dialog.getByRole('button', { name: 'Cancel fill', exact: true });
    if (kind !== 'directional') {
      await workbookTool(page, 'fill-series');
      if (kind === 'date') {
        await dialog.getByLabel('Series type').selectOption('day');
        await dialog.getByLabel('Start date').fill('1900-02-28');
      } else await dialog.getByLabel('Start value').fill('10');
      await save.press('Enter');
    }
    await page.waitForFunction(() => 'fillReached' in window);
    if (kind === 'directional') await page.evaluate(() => Reflect.get(window, 'abortFill')());
    else {
      await expect(cancel).toBeFocused();
      await cancel.press('Enter');
    }
    if (boundary === 'committed') await page.evaluate(() => Reflect.get(window, 'deliverFill')());
    const committed = boundary === 'committed';
    if (kind !== 'directional') {
      if (committed) await expect(dialog).toBeHidden();
      else {
        await expect(dialog.getByRole('alert')).toHaveText('Fill cancelled.');
        await expect(save).toBeFocused();
        await expect(cancel).toBeHidden();
      }
    }
    const state = await page.evaluate(async () => {
      const result = await Reflect.get(window, 'fillOutcome');
      const book = window.opensheet.getWorkbook();
      return {
        result,
        persistence: book.persistenceState,
        aborted: Reflect.get(window, 'fillHeadAborted') === true,
      };
    });
    if (kind === 'directional')
      expect(state.result).toEqual(
        committed ? { revision: before.revision + 1 } : { error: 'ABORTED' },
      );
    expect(state.persistence).toMatchObject({ state: 'saved', pending: 0 });
    expect(state.aborted).toBe(!committed);
    const current = () =>
      page.evaluate(async () => {
        const book = window.opensheet.getWorkbook();
        const sheet = book.getSheets()[0];
        const first = await book.getCell(sheet.id, 0, 0);
        return {
          revision: book.revision,
          values: await sheet.range('A1:B1').getValues(),
          style: book.getStyle(first?.styleId),
        };
      });
    const filledValues =
      kind === 'date'
        ? [[59, 59]]
        : kind === 'numeric'
          ? [[10, 10]]
          : [['replacement', 'replacement']];
    const filledStyle = { ...before.style, numberFormat: kind === 'date' ? 'yyyy-mm-dd' : '0.00' };
    const original = {
      revision: before.revision,
      values: [['original', 'replacement']],
      style: before.style,
    };
    const filled = { revision: before.revision + 1, values: filledValues, style: filledStyle };
    expect(await current()).toEqual(committed ? filled : original);
    if (kind !== 'directional' && !committed) {
      await save.press('Enter');
      await expect(dialog).toBeHidden();
    }
    await page.evaluate((id) => window.opensheet.open(id), before.id);
    expect(await current()).toEqual(committed || kind !== 'directional' ? filled : original);
  });
}
