import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

test('text cleanup and scalar conversion survive edits, history and XLSX round trips', async ({
  page,
}) => {
  const formulas = [
    'PROPER(T(Inputs!A1))',
    'T(Inputs!B1)',
    'N(Inputs!B1)',
    'IFERROR(T(Inputs!C1),"unavailable")',
    '"PROPER("',
  ];
  const snapshot = JSON.stringify(
    createWorkbookFile({ sheets: [{ name: 'Cleaned' }, { name: 'Inputs' }] }),
  );
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const history = await page.evaluate(
    async ({ snapshot, formulas }) => {
      const app = window.opensheet;
      await app.loadJSON(snapshot);
      const book = app.getWorkbook();
      const [cleaned, inputs] = book.getSheets();
      const result = cleaned.range('A1:A5');
      await inputs.range('A1:B1').setValues([['  éCOLE 2-way  ', '007']]);
      await inputs.range('C1').setFormulas([['1/0']]);
      await result.setFormulas(formulas.map((formula) => [formula]));
      const initial = await result.getValues();
      await inputs.range('A1:B1').setValues([[' ΟΣ 𐐨𐐀 ', true]]);
      const changed = await result.getValues();
      const undo = await book.undo();
      const undone = await result.getValues();
      const redo = await book.redo();
      await app.open(book.id);
      const reopened = await app.getWorkbook().getSheets()[0].range('A1:A5').getValues();
      return { initial, changed, undo, undone, redo, reopened, sourceId: book.id };
    },
    { snapshot, formulas },
  );
  const initial = [['  École 2-Way  '], ['007'], [0], ['unavailable'], ['PROPER(']];
  const changed = [[' Ος 𐐀𐐨 '], [''], [1], ['unavailable'], ['PROPER(']];
  expect(history).toMatchObject({
    initial,
    changed,
    undo: true,
    undone: initial,
    redo: true,
    reopened: changed,
  });

  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = 'Other readers can capitalize or convert logical input differently in PROPER.';
  await page.locator('#export-xlsx').click();
  await expect(dialog).toContainText(warning, { timeout: 15_000 });
  const download = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const buffer = readFileSync(await (await download).path());
  const sheet = XLSX.read(buffer, { xlfn: true, sheetStubs: true }).Sheets.Cleaned;
  expect(formulas.map((_, index) => sheet[`A${index + 1}`]?.f)).toEqual(formulas);

  await page.locator('#file').setInputFiles({
    name: 'text-scalars.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer,
  });
  await expect(dialog).toContainText(warning, { timeout: 15_000 });
  await expect(dialog).toContainText(
    '· 1 approximations · 0 omitted features · 0 blocked features',
  );
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, history.sourceId);
  const result = await page.evaluate(async () => {
    const [cleaned, inputs] = window.opensheet.getWorkbook().getSheets();
    const range = cleaned.range('A1:A5');
    const preserved = await range.getValues();
    await inputs.range('A1:C1').setValues([['nORTH-eAST', 27, 'ready']]);
    return { preserved, recalculated: await range.getValues() };
  });
  expect(result).toEqual({
    preserved: changed,
    recalculated: [['North-East'], [''], [27], ['ready'], ['PROPER(']],
  });
});
