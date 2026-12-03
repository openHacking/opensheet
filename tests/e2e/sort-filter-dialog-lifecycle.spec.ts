import { workbookTool } from './workbook-tools.js';
import { expect, test } from '@playwright/test';

for (const [action, boundary] of [
  ['sort', 'pending'],
  ['filter', 'pending'],
  ['clear', 'pending'],
  ['sort', 'committed'],
  ['filter', 'committed'],
] as const) {
  test(`${action} dialog cancellation respects the ${boundary} publication`, async ({ page }) => {
    if (boundary === 'pending') {
      await page.addInitScript(() => {
        const NativeWorker = Worker;
        window.Worker = class extends NativeWorker {
          constructor(script: string | URL, options?: WorkerOptions) {
            const url = new URL(script, location.href);
            if (url.pathname.endsWith('/engine.worker.js'))
              url.searchParams.set('dialogCancellation', crypto.randomUUID());
            super(url, options);
          }
        };
      });
      await page.route('**/engine.worker.js*', async (route) => {
        const response = await route.fetch();
        await route.fulfill({
          response,
          body:
            (await response.text()) +
            `
let actionRequest, armed = false, holdingHead = false, heldHead = false;
addEventListener('message', ({ data }) => {
  if (data.watchDialogHead) armed = true;
  if (armed && data.method === 'execute' && ['core.sheet.sort', 'core.sheet.filter'].includes(data.args[0][0].type)) {
    actionRequest = data.id;
  }
  if (data.method === 'cancelRequest' && data.args[0] === actionRequest) holdingHead = false;
});
const putActionHead = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (...args) {
  const result = putActionHead.apply(this, args);
  if (this.name !== 'heads' || actionRequest === undefined || heldHead) return result;
  heldHead = true;
  const transaction = this.transaction;
  result.addEventListener('success', () => {
    holdingHead = true;
    const keepAlive = () => {
      if (holdingHead) transaction.objectStore('heads').get(args[1]).onsuccess = keepAlive;
    };
    keepAlive();
    postMessage({ dialogHeadPending: true });
  });
  return result;
};`,
        });
      });
    }
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const before = await page.evaluate(
      async ({ boundary, action, url }) => {
        const { createWorkbookFile } = await import(/* @vite-ignore */ url);
        const app = window.opensheet;
        await app.load(
          createWorkbookFile({ sheets: [{ name: 'Dialog test', rows: 4, columns: 2 }] }),
        );
        const book = app.getWorkbook();
        const sheet = book.getSheets()[0];
        await sheet.range('A1:B4').setValues([
          [3, 'first'],
          [1, 'second'],
          [null, 'third'],
          [2, 'fourth'],
        ]);
        if (action === 'clear')
          await sheet.setFilter({
            mode: 'all',
            headerRows: 0,
            criteria: [{ column: 0, operator: 'isNotBlank' }],
          });
        app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:B4').bounds });
        const worker = (book as unknown as { worker: Worker }).worker;
        if (boundary === 'pending') {
          worker.addEventListener('message', ({ data }) => {
            if (data.dialogHeadPending) Object.assign(window, { dialogHeadReached: true });
          });
          worker.postMessage({ watchDialogHead: true });
        } else {
          const post = worker.postMessage;
          const handle = worker.onmessage!;
          let requestId: number | undefined;
          worker.postMessage = function (message, options) {
            if (message.method === 'execute') requestId = message.id;
            return Reflect.apply(post, this, [message, options]);
          };
          worker.onmessage = (event) => {
            if (requestId === undefined || event.data.id !== requestId || event.data.error) {
              handle.call(worker, event);
              return;
            }
            worker.onmessage = handle;
            worker.postMessage = post;
            Object.assign(window, {
              dialogHeadReached: true,
              deliverDialogHead: () => handle.call(worker, event),
            });
          };
        }
        return {
          id: book.id,
          revision: book.revision,
          filtered: book.filteredRows(sheet.id),
          values: await sheet.range('A1:B4').getValues(),
        };
      },
      { boundary, action, url: `/@fs${process.cwd()}/packages/core/src/index.ts` },
    );
    const isSort = action === 'sort';
    await workbookTool(page, isSort ? 'sort-custom' : 'filter-custom');
    const dialog = page.getByRole('dialog', { name: isSort ? 'Custom sort' : 'Custom filter' });
    const apply = dialog.getByRole('button', {
      name: isSort ? 'Apply sort' : action === 'clear' ? 'Clear all filters' : 'Apply filter',
    });
    const cancel = dialog.getByRole('button', { name: isSort ? 'Cancel sort' : 'Cancel filter' });
    const moveFirstDown = dialog.getByRole('button', { name: 'Move level 1 down' });
    if (isSort) {
      await dialog.getByLabel('Level 1 column').selectOption('1');
      await dialog.getByRole('button', { name: 'Add sort level' }).click();
      await dialog.getByLabel('Level 2 order').selectOption('desc');
      await dialog.getByRole('button', { name: 'Move level 2 up' }).click();
      await expect(moveFirstDown).toBeEnabled();
    } else if (action === 'filter') {
      await dialog.getByLabel('Header rows').fill('0');
      await dialog.getByLabel('Condition 1 operator').selectOption('gt');
      await dialog.getByLabel('Condition 1 value', { exact: true }).fill('1');
    }
    await expect(cancel).toBeHidden();
    await apply.press('Enter');
    await page.waitForFunction(() => 'dialogHeadReached' in window);
    await expect(cancel).toBeFocused();
    await expect(apply).toBeDisabled();
    if (isSort) await expect(moveFirstDown).toBeDisabled();
    await cancel.press('Enter');

    const state = () =>
      page.evaluate(async () => {
        const book = window.opensheet.getWorkbook();
        const sheet = book.getSheets()[0];
        return {
          id: book.id,
          revision: book.revision,
          filtered: book.filteredRows(sheet.id),
          values: await sheet.range('A1:B4').getValues(),
        };
      });
    if (boundary === 'committed')
      await page.evaluate(() => Reflect.get(window, 'deliverDialogHead')());
    else {
      await expect(dialog.getByRole('alert')).toHaveText(
        isSort ? 'Sort cancelled.' : 'Filter change cancelled.',
      );
      await expect(apply).toBeFocused();
      await expect(cancel).toBeHidden();
      if (isSort) {
        await expect(moveFirstDown).toBeEnabled();
        await expect(dialog.getByRole('button', { name: 'Move level 1 up' })).toBeDisabled();
        await expect(dialog.getByLabel('Level 1 column')).toHaveValue('0');
        await expect(dialog.getByLabel('Level 2 column')).toHaveValue('1');
      } else {
        await expect(dialog.getByRole('button', { name: 'Remove condition 1' })).toBeDisabled();
      }
      expect(await state()).toEqual(before);
      await expect(page.locator('#save-state')).toHaveText('Saved locally');
      if (isSort) await expect(dialog.getByLabel('Level 1 order')).toHaveValue('desc');
      else if (action === 'filter')
        await expect(dialog.getByLabel('Condition 1 value', { exact: true })).toHaveValue('1');
      await apply.press('Enter');
    }

    await expect(dialog).toBeHidden();
    await page.evaluate((id) => window.opensheet.open(id), before.id);
    expect(await state()).toEqual({
      id: before.id,
      revision: before.revision + 1,
      filtered: action === 'filter' ? [1, 2] : [],
      values: isSort
        ? [
            [3, 'first'],
            [2, 'fourth'],
            [1, 'second'],
            [null, 'third'],
          ]
        : before.values,
    });
  });
}

for (const [action, other, button, failure] of [
  ['sort-custom', 'filter-custom', 'Apply sort', false],
  ['sort-custom', 'filter-custom', 'Apply sort', true],
  ['filter-custom', 'sort-custom', 'Apply filter', false],
  ['filter-custom', 'sort-custom', 'Apply filter', true],
  ['filter-custom', 'sort-custom', 'Clear all filters', false],
] as const) {
  test(`${action} ${button} ${failure ? 'failure' : 'completion'} does not affect a later dialog`, async ({
    page,
  }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    await page.evaluate(
      async ({ fail, clear }) => {
        const app = window.opensheet;
        const book = app.getWorkbook();
        const sheet = book.getSheets()[0];
        await sheet.range('A1:A3').setValues([[3], [1], [2]]);
        if (clear) await sheet.setFilter({ column: 0, query: '1' });
        app.selection.set({
          sheetId: sheet.id,
          startRow: 0,
          endRow: 3,
          startColumn: 0,
          endColumn: 1,
        });
        const execute = book.execute.bind(book);
        let release!: () => void;
        let committed!: () => void;
        const wait = new Promise<void>((resolve) => (release = resolve));
        const written = new Promise<void>((resolve) => (committed = resolve));
        (window as any).sortFilterGate = { release, written };
        book.execute = async (...args: Parameters<typeof book.execute>) => {
          const result = await execute(...args);
          committed();
          await wait;
          if (fail) throw new Error('Delayed failure after commit');
          return result;
        };
      },
      { fail: failure, clear: button === 'Clear all filters' },
    );
    await workbookTool(page, action);
    await page.getByRole('button', { name: button }).click();
    await page.evaluate(() => (window as any).sortFilterGate.written);
    const committed = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const sheet = book.getSheets()[0];
      return {
        values: await sheet.range('A1:A3').getValues(),
        filter: book.sheetData(sheet.id).filter,
      };
    });
    if (action === 'sort-custom') expect(committed.values).toEqual([[1], [2], [3]]);
    else if (button === 'Clear all filters') expect(committed.filter).toBeNull();
    else expect(committed.filter).not.toBeNull();
    await page.getByRole('button', { name: 'Close dialog' }).click();
    await workbookTool(page, other);
    await expect(page.getByRole('dialog')).toBeVisible();
    await page.evaluate(async () => {
      const notice = document.querySelector<HTMLElement>('#notice')!;
      notice.hidden = true;
      notice.textContent = '';
      (window as any).sortFilterGate.release();
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
    await expect(page.getByRole('dialog')).toBeVisible();
    await expect(page.locator('#notice')).toBeHidden();
  });
}
