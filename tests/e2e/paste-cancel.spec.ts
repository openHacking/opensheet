import { expect, test } from '@playwright/test';
import { workbookTool } from './workbook-tools.js';

for (const boundary of ['pending', 'committed'] as const) {
  test(`paste special cancellation respects ${boundary} publication`, async ({ page }) => {
    if (boundary === 'pending') {
      test.setTimeout(60_000);
      await page.addInitScript(() => {
        const NativeWorker = Worker;
        window.Worker = class extends NativeWorker {
          constructor(script: string | URL, options?: WorkerOptions) {
            const url = new URL(script, location.href);
            if (url.pathname.endsWith('/engine.worker.js'))
              url.searchParams.set('pasteCancellation', crypto.randomUUID());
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
let pasteRequest, holdingHead = false, heldHead = false;
addEventListener('message', ({ data }) => {
  if (data.method === 'execute' && data.args[0][0].type === 'core.cells.pasteTile') pasteRequest = data.id;
  if (data.method === 'cancelRequest' && data.args[0] === pasteRequest) holdingHead = false;
});
const putPasteHead = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (...args) {
  const result = putPasteHead.apply(this, args);
  if (this.name !== 'heads' || pasteRequest === undefined || heldHead) return result;
  heldHead = true;
  const transaction = this.transaction;
  result.addEventListener('success', () => {
    holdingHead = true;
    const keepAlive = () => {
      if (holdingHead) transaction.objectStore('heads').get(args[1]).onsuccess = keepAlive;
    };
    keepAlive();
    postMessage({ pasteHeadPending: true });
  });
  return result;
};`,
        });
      });
    }
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
    const before = await page.evaluate(async (boundary) => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const sheet = book.getSheets()[0];
      const range = sheet.range('A1:B2');
      await range.clear({ all: true });
      await range.setValues([
        [1, 2],
        [3, 4],
      ]);
      await range.setStyle({ italic: true });
      await range.setNote('keep');
      const selection = { sheetId: sheet.id, ...range.bounds };
      app.selection.set(selection);
      const worker = (book as unknown as { worker: Worker }).worker;
      if (boundary === 'pending') {
        worker.addEventListener('message', ({ data }) => {
          if (data.pasteHeadPending) Object.assign(window, { pasteHeadReached: true });
        });
      } else {
        const post = worker.postMessage;
        const handle = worker.onmessage!;
        let requestId: number | undefined;
        worker.postMessage = function (message, options) {
          if (message.method === 'execute' && message.args[0][0].type === 'core.cells.paste')
            requestId = message.id;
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
            pasteHeadReached: true,
            deliverPasteHead: () => handle.call(worker, event),
          });
        };
      }
      return { id: book.id, selection, revision: book.revision };
    }, boundary);
    const pending = boundary === 'pending';
    const text = pending ? '42\t' : '43\t44\n45\t46';
    await workbookTool(page, 'paste-special');
    const dialog = page.getByRole('dialog', { name: 'Paste special' });
    const box = dialog.getByLabel('Paste clipboard here');
    const mode = dialog.getByLabel('Paste mode');
    const transpose = dialog.getByRole('checkbox', { name: 'Transpose rows and columns' });
    const skipBlanks = dialog.getByRole('checkbox', { name: 'Skip blanks' });
    const apply = dialog.getByRole('button', { name: 'Apply paste' });
    const cancel = dialog.getByRole('button', { name: 'Cancel paste' });
    await box.evaluate(
      (element, { text, pending }) => {
        const data = new DataTransfer();
        data.setData('text/plain', text);
        if (!pending)
          data.setData(
            'text/html',
            '<table><tr><td>43</td><td>44</td></tr><tr><td>45</td><td>46</td></tr></table>',
          );
        const event = new Event('paste', { bubbles: true, cancelable: true });
        Object.defineProperty(event, 'clipboardData', { value: data });
        element.dispatchEvent(event);
      },
      { text, pending },
    );
    await mode.selectOption('values');
    if (pending) {
      await transpose.check();
      await skipBlanks.check();
    }
    await apply.press('Enter');
    await page.waitForFunction(() => 'pasteHeadReached' in window);
    await expect(cancel).toBeFocused();
    await expect(box).toBeDisabled();
    await expect(transpose).toBeDisabled();
    await expect(skipBlanks).toBeDisabled();
    await cancel.press('Enter');

    const state = () =>
      page.evaluate(async () => {
        const app = window.opensheet;
        const book = app.getWorkbook();
        const sheet = book.getSheets()[0];
        return {
          revision: book.revision,
          values: await sheet.range('A1:B2').getValues(),
          style: book.getStyle((await book.getCell(sheet.id, 0, 0))?.styleId),
          note: await sheet.range('A1').getNotes(),
        };
      });
    const metadata = { style: { italic: true }, note: [['keep']] };
    if (!pending) await page.evaluate(() => Reflect.get(window, 'deliverPasteHead')());
    else {
      await expect(dialog.getByRole('alert')).toHaveText('Paste cancelled.');
      await expect(apply).toBeFocused();
      await expect(cancel).toBeHidden();
      await expect(box).toHaveValue(text);
      await expect(mode).toHaveValue('values');
      await expect(transpose).toBeChecked();
      await expect(skipBlanks).toBeChecked();
      expect(await state()).toEqual({
        revision: before.revision,
        values: [
          [1, 2],
          [3, 4],
        ],
        ...metadata,
      });
      expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(before.selection);
      await apply.press('Enter');
    }
    await expect(dialog).toBeHidden();
    await expect(page.locator('.os-toast')).toHaveText('Clipboard pasted');
    await page.evaluate((id) => window.opensheet.open(id), before.id);
    expect(await state()).toEqual({
      revision: before.revision + 1,
      values: pending
        ? [
            [42, 42],
            [3, 4],
          ]
        : [
            [43, 44],
            [45, 46],
          ],
      ...metadata,
    });
  });
}
