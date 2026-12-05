import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';

const renderer = `/@fs${process.cwd()}/packages/renderer/src/index.ts`;

for (const sourceDateSystem of ['1900', '1904'] as const) {
  test(`rebases structured clipboard dates from ${sourceDateSystem}`, async ({ page }) => {
    const targetDateSystem = sourceDateSystem === '1900' ? '1904' : '1900';
    const sourceSerial = sourceDateSystem === '1900' ? 45351 : 43889;
    const targetSerial = targetDateSystem === '1900' ? 45351 : 43889;
    const workbook = (dateSystem: '1900' | '1904') =>
      JSON.stringify({ ...createWorkbookFile(), dateSystem });
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const result = await page.evaluate(
      async ({ renderer, source, target, sourceSerial }) => {
        const { copyClipboard, pasteClipboard }: typeof import('@opensheetjs/renderer') =
          await import(/* @vite-ignore */ renderer);
        const app = window.opensheet;
        await app.loadJSON(source);
        const [from] = app.getWorkbook().getSheets();
        await from.range('A1:E1').setValues([[sourceSerial + 0.75, 57, null, 0.75, sourceSerial]]);
        await from.range('C1').setFormulas([['A1']]);
        await from.range('A1').setStyle({ numberFormat: 'yyyy-mm-dd hh:mm:ss' });
        await from.range('C1').setStyle({ numberFormat: 'yyyy-mm-dd' });
        await from.range('D1').setStyle({ numberFormat: '[h]:mm' });
        await from.range('E1').setStyle({ numberFormat: 'mm/dd/yyyy' });
        const clipboard = await copyClipboard(from.range('A1:E1'));

        await app.loadJSON(target);
        const book = app.getWorkbook();
        const [sheet] = book.getSheets();
        const selection = (address: string) => ({
          sheetId: sheet.id,
          ...sheet.range(address).bounds,
        });
        await pasteClipboard(book, selection('A3'), clipboard);
        const live = await sheet.range('A3:E3').getValues();
        const display = await sheet.range('A3:E3').getDisplayValues();
        const formulas = await sheet.range('C3').getFormulas();
        const undo = await book.undo();
        const undone = await sheet.range('A3:E3').getValues();
        const redo = await book.redo();

        await pasteClipboard(book, selection('A5:J6'), clipboard, { mode: 'values' });
        const tiled = await sheet.range('A5:J6').getValues();
        const valuesDisplay = await sheet.range('A5').getDisplayValues();
        const valuesFormula = await sheet.range('C5').getFormulas();
        await pasteClipboard(book, selection('A8'), {
          ...clipboard,
          html: clipboard.html.replace(/ data-opensheet-date-system="\d+"/, ''),
        });
        const legacy = await sheet.range('A8').getValues();
        await app.open(book.id);
        const [reopened] = app.getWorkbook().getSheets();
        return {
          live,
          display,
          formulas,
          undo,
          undone,
          redo,
          tiled,
          valuesDisplay,
          valuesFormula,
          legacy,
          restored: await reopened.range('A3:E3').getValues(),
        };
      },
      {
        renderer,
        source: workbook(sourceDateSystem),
        target: workbook(targetDateSystem),
        sourceSerial,
      },
    );
    const row = [targetSerial + 0.75, 57, targetSerial + 0.75, 0.75, targetSerial];
    expect(result).toEqual({
      live: [row],
      display: [['2024-02-29 18:00:00', '57', '2024-02-29', '18:00', '02/29/2024']],
      formulas: [['A3']],
      undo: true,
      undone: [[null, null, null, null, null]],
      redo: true,
      tiled: [
        [...row, ...row],
        [...row, ...row],
      ],
      valuesDisplay: [[String(targetSerial + 0.75)]],
      valuesFormula: [[null]],
      legacy: [[sourceSerial + 0.75]],
      restored: [row],
    });
  });
}

test('rejects unrepresentable structured dates atomically and allows formats-only paste', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(
    async ({ renderer, source, target }) => {
      const { copyClipboard, pasteClipboard }: typeof import('@opensheetjs/renderer') =
        await import(/* @vite-ignore */ renderer);
      const app = window.opensheet;
      await app.loadJSON(source);
      const [from] = app.getWorkbook().getSheets();
      await from.range('A1:B1').setValues([[1462, 60]]);
      await from.range('A1:B1').setStyle({ numberFormat: 'yyyy-mm-dd' });
      const clipboard = await copyClipboard(from.range('A1:B1'));

      await app.loadJSON(target);
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('B2').setValues([[1]]);
      await book.undo();
      const revision = book.revision;
      const before = await book.storageStats();
      const destination = { sheetId: sheet.id, ...sheet.range('A2:B2').bounds };
      const reject = (data: typeof clipboard) =>
        pasteClipboard(book, destination, data).then(
          () => null,
          (error: { code: string; message: string }) => ({
            code: error.code,
            message: error.message,
          }),
        );
      const early = await reject(clipboard);
      const invalidEpoch = await reject({
        ...clipboard,
        html: clipboard.html.replace(
          'data-opensheet-date-system="1900"',
          'data-opensheet-date-system="invalid"',
        ),
      });
      const unchanged = {
        revision: book.revision === revision,
        storage: (await book.storageStats()).bytes === before.bytes,
        values: await sheet.range('A2:B2').getValues(),
        redo: book.canRedo,
      };
      const redo = await book.redo();
      await pasteClipboard(book, destination, clipboard, { mode: 'formats' });
      return {
        early,
        invalidEpoch,
        unchanged,
        redo,
        values: await sheet.range('A2:B2').getValues(),
        display: await sheet.range('A2:B2').getDisplayValues(),
      };
    },
    {
      renderer,
      source: JSON.stringify(createWorkbookFile()),
      target: JSON.stringify({ ...createWorkbookFile(), dateSystem: '1904' }),
    },
  );
  expect(result).toEqual({
    early: {
      code: 'INVALID_ARGUMENT',
      message: expect.stringContaining('outside the destination workbook'),
    },
    invalidEpoch: { code: 'INVALID_ARGUMENT', message: 'Invalid structured clipboard date system' },
    unchanged: { revision: true, storage: true, values: [[null, null]], redo: true },
    redo: true,
    values: [[null, 1]],
    display: [['', '1904-01-02']],
  });
});
