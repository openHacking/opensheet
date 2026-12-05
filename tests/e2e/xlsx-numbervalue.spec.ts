import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import * as XLSX from 'xlsx';

test('exports fixed NUMBERVALUE defaults and preserves edited results on reimport', async ({
  page,
}, testInfo) => {
  const formulas = [
    'NUMBERVALUE(A1)',
    'NUMBERVALUE(A2,,"_")',
    'NUMBERVALUE(A3,",",".")',
    'IF(TRUE,NUMBERVALUE(A4,),0)',
    'NUMBERVALUE("")',
    '"NUMBERVALUE(A1)"',
  ];
  const initial = [[0.035], [105.5], [2500.27], [0.125], [0], ['NUMBERVALUE(A1)']];
  const edited = [[-1234.5], ...initial.slice(1)];
  const sheet = XLSX.utils.aoa_to_sheet([['3.5%'], ['1_05.5'], ['2.500,27'], ['.125']]);
  for (const [row, formula] of formulas.entries()) {
    const cached = initial[row][0];
    sheet[`B${row + 1}`] = { t: typeof cached === 'number' ? 'n' : 's', f: formula, v: cached };
  }
  sheet['!ref'] = 'A1:B6';
  const fixture = XLSX.write(XLSX.utils.book_new(sheet, 'Numeric text'), {
    type: 'buffer',
    bookType: 'xlsx',
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  const importWorkbook = async (buffer: Buffer) => {
    await page.locator('#file').setInputFiles({
      name: 'numeric-text.xlsx',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer,
    });
    await expect(dialog).toContainText(
      'NUMBERVALUE defaults to a decimal point and comma grouping',
    );
    await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(dialog).toBeHidden();
    await expect(page.getByRole('tab', { name: 'Numeric text', exact: true })).toBeVisible();
  };
  await importWorkbook(fixture);
  const history = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const read = () => sheet.range('B1:B6').getValues();
    const initial = await read();
    await sheet.range('A1').setValues([[' -1,234.5 ']]);
    const edited = await read();
    const undo = await book.undo();
    const undone = await read();
    const redo = await book.redo();
    await app.open(book.id);
    const range = app.getWorkbook().getSheets()[0].range('B1:B6');
    return {
      initial,
      edited,
      undo,
      undone,
      redo,
      reopened: await range.getValues(),
      formulas: await range.getFormulas(),
    };
  });
  expect(history).toEqual({
    initial,
    edited,
    undo: true,
    undone: initial,
    redo: true,
    reopened: edited,
    formulas: formulas.map((formula) => [formula]),
  });

  await page.locator('#export-xlsx').click();
  await expect(dialog).toContainText('writes omitted NUMBERVALUE separators explicitly');
  const download = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = testInfo.outputPath('numeric-text.xlsx');
  await (await download).saveAs(path);
  const buffer = readFileSync(path);
  const output = XLSX.read(buffer, { xlfn: true }).Sheets['Numeric text'];
  expect(formulas.map((_, row) => output[`B${row + 1}`].f)).toEqual([
    '_xlfn.NUMBERVALUE(A1,".",",")',
    '_xlfn.NUMBERVALUE(A2,".","_")',
    '_xlfn.NUMBERVALUE(A3,",",".")',
    'IF(TRUE,_xlfn.NUMBERVALUE(A4,".",","),0)',
    '_xlfn.NUMBERVALUE("",".",",")',
    '"NUMBERVALUE(A1)"',
  ]);
  await importWorkbook(buffer);
  const recalculated = await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A6').setValues([['Expire imported cached values']]);
    return sheet.range('B1:B6').getValues();
  });
  expect(recalculated).toEqual(edited);
});
