import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

for (const [surface, pending] of [
  ['formula bar', 'format'],
  ['formula bar', 'cell edit'],
  ['cell editor', 'format'],
  ['cell editor', 'cell edit'],
] as const) {
  test(`${surface} handles an unloaded blank cell behind a pending ${pending}`, async ({
    page,
  }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const file = createWorkbookFile({ sheets: [{ name: 'Orders', rows: 40, columns: 10 }] });
    await page.evaluate(async (file) => {
      const app = window.opensheet;
      await app.loadJSON(file);
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('A1').setValues([[12]]);
      app.selection.set({ sheetId: sheet.id, ...sheet.range('A1').bounds });
      if (book.usedRange(sheet.id)?.endColumn !== 1) throw new Error('Expected a blank G1');

      // Keep G1 cold even if pointer navigation triggers viewport prefetch.
      const isLoaded = book.isLoaded;
      book.isLoaded = (id, row, column) =>
        id === sheet.id && row === 0 && column === 6 ? false : isLoaded.call(book, id, row, column);
      const getCell = book.getCell;
      let releaseRead: (() => void) | undefined;
      const readGate = new Promise<void>((resolve) => {
        releaseRead = resolve;
      });
      book.getCell = async (id, row, column) => {
        if (id === sheet.id && row === 0 && column === 6) await readGate;
        return getCell.call(book, id, row, column);
      };

      const worker = (book as unknown as { worker: Worker }).worker;
      const receive = worker.onmessage!;
      worker.onmessage = (event) => {
        if (!event.data.result?.commit) return receive.call(worker, event);
        worker.onmessage = receive;
        Object.assign(window, {
          releasePendingEdit: () => {
            receive.call(worker, event);
            book.isLoaded = isLoaded;
            book.getCell = getCell;
            releaseRead?.();
          },
        });
      };
    }, JSON.stringify(file));

    if (pending === 'format') {
      await page.getByRole('combobox', { name: 'Number format' }).selectOption('0.00');
    } else {
      await page.evaluate(() => {
        const [sheet] = window.opensheet.getWorkbook().getSheets();
        void sheet.range('G1').setValues([['Other title']]);
      });
    }
    await page.waitForFunction(() => 'releasePendingEdit' in window);
    const address = page.getByRole('textbox', { name: 'Cell address' });
    await address.fill('G1');
    await address.press('Enter');
    await expect(page.getByRole('grid', { name: 'Spreadsheet' })).toBeFocused();
    if (surface === 'cell editor') {
      await page.keyboard.press('O');
      const editor = page.getByRole('textbox', { name: 'Edit cell', exact: true });
      await expect(editor).toHaveValue('O');
      await editor.pressSequentially('rder summary');
      await editor.press('Enter');
    } else {
      const formula = page.getByRole('combobox', { name: 'Formula bar' });
      await formula.fill('Order summary');
      await formula.press('Enter');
    }
    await page.evaluate(() =>
      (window as typeof window & { releasePendingEdit: () => void }).releasePendingEdit(),
    );

    const recovery = page.getByRole('region', {
      name:
        surface === 'cell editor' ? 'Unconfirmed cell drafts' : 'Unconfirmed formula bar drafts',
    });
    const read = () =>
      page.evaluate(async () => {
        const [sheet] = window.opensheet.getWorkbook().getSheets();
        return {
          price: (await sheet.range('A1').getDisplayValues())[0][0],
          title: (await sheet.range('G1').getValues())[0][0],
        };
      });
    if (pending === 'format') {
      await expect(page.locator('#save-state')).toHaveText('Saved locally');
      expect(await read()).toEqual({ price: '12.00', title: 'Order summary' });
      await expect(recovery).toBeHidden();
    } else {
      await expect(recovery.getByLabel('Unconfirmed draft from Orders!G1')).toHaveValue(
        'Order summary',
      );
      await expect(page.locator('.os-toast')).toContainText('Cell content changed');
      expect(await read()).toEqual({ price: '12', title: 'Other title' });
      if (surface === 'formula bar')
        await page.getByRole('combobox', { name: 'Formula bar' }).press('Escape');
      await recovery.getByRole('button', { name: 'Dismiss draft from Orders!G1' }).click();
      await expect(recovery).toBeHidden();
      await expect.poll(() => page.evaluate(() => window.opensheet.hasDraft)).toBe(false);
    }
    await page.evaluate(async () => {
      const app = window.opensheet;
      await app.open(app.getWorkbook().id);
    });
    expect(await read()).toEqual(
      pending === 'format'
        ? { price: '12.00', title: 'Order summary' }
        : { price: '12', title: 'Other title' },
    );
  });
}

for (const outcome of ['success', 'failure'] as const) {
  test(`a delayed formula-bar ${outcome} preserves a newer draft`, async ({ page }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    await page.evaluate(() => {
      const book = window.opensheet.getWorkbook(),
        sheet = book.getSheets()[0];
      window.opensheet.selection.set({
        sheetId: sheet.id,
        startRow: 0,
        endRow: 1,
        startColumn: 0,
        endColumn: 1,
      });
      const worker = (book as any).worker as Worker,
        post = worker.postMessage.bind(worker),
        handler = worker.onmessage!;
      let request = -1;
      worker.postMessage = ((message: any, ...rest: any[]) => {
        if (message.method === 'execute') request = message.id;
        return Reflect.apply(post, worker, [message, ...rest]);
      }) as typeof worker.postMessage;
      worker.onmessage = (event) => {
        if (event.data.id !== request) return handler.call(worker, event);
        (window as any).releaseFormulaWrite = (fail: boolean) =>
          handler.call(
            worker,
            fail
              ? new MessageEvent('message', {
                  data: {
                    id: request,
                    error: { code: 'WORKER_FAILED', message: 'Injected failure' },
                  },
                })
              : event,
          );
      };
    });
    const formula = page.getByRole('combobox', { name: 'Formula bar' });
    await formula.fill('first draft');
    await formula.press('Enter');
    await page.waitForFunction(() => typeof (window as any).releaseFormulaWrite === 'function');
    await formula.fill('newer draft');
    await page.evaluate((fail) => (window as any).releaseFormulaWrite(fail), outcome === 'failure');
    if (outcome === 'failure') {
      const recovery = page.getByRole('region', { name: 'Unconfirmed formula bar drafts' });
      await expect(recovery).toBeVisible();
      await expect(recovery.getByLabel(/Unconfirmed draft from .*A1/)).toHaveValue('first draft');
      await expect(formula).toHaveValue('newer draft');
      await recovery.getByRole('button', { name: /Dismiss draft from .*A1/ }).click();
      await expect(recovery).toBeHidden();
      await expect(formula).toHaveValue('newer draft');
      expect(await page.evaluate(() => window.opensheet.hasDraft)).toBe(true);
    } else {
      await expect(page.locator('#save-state')).toHaveText('Editing…');
      await expect(formula).toBeFocused();
      await expect(formula).toHaveValue('newer draft');
    }
  });
}

test('bounds pending formula-bar submissions without discarding the active draft', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(() => {
    window.opensheet.getWorkbook().execute = () => new Promise(() => {});
  });
  const formula = page.getByRole('combobox', { name: 'Formula bar' });
  await formula.fill('keep this draft');
  for (let i = 0; i < 33; i++) await formula.press('Enter');
  await expect(formula).toHaveValue('keep this draft');
  await expect(page.locator('#notice')).toContainText('Resolve unconfirmed drafts');
  expect(await page.evaluate(() => window.opensheet.hasDraft)).toBe(true);
});

test('oversized formula-bar input remains editable rather than entering recovery', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const formula = page.getByRole('combobox', { name: 'Formula bar' });
  const input = 'x'.repeat(32770);
  await formula.fill(input);
  await formula.press('Enter');
  await expect(page.locator('#notice')).toContainText('Cell input is too long');
  await expect(formula).toHaveValue(input);
  await expect(page.getByRole('region', { name: 'Unconfirmed formula bar drafts' })).toBeHidden();
});
