import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import * as XLSX from 'xlsx';

test('recalculates SWITCH across sheets and preserves its formula through XLSX conversion', async ({
  page,
}, testInfo) => {
  const formula = 'SWITCH(Data!A1,"Draft",Data!B1,"Paid","Settled","Fail",Data!B2,"Unknown")';
  const summary = XLSX.utils.aoa_to_sheet([[null], [null]]);
  summary.A1 = { t: 's', f: `_xlfn.${formula}`, v: 'Pending' };
  summary.A2 = { t: 's', f: '"SWITCH("', v: 'SWITCH(' };
  summary['!ref'] = 'A1:A2';
  const data = XLSX.utils.aoa_to_sheet([
    ['Draft', 'Pending'],
    [null, null],
  ]);
  data.B2 = { t: 'n', f: '1/0' };
  data['!ref'] = 'A1:B2';
  const book = XLSX.utils.book_new(summary, 'Summary');
  XLSX.utils.book_append_sheet(book, data, 'Data');
  const fixture = XLSX.write(book, { type: 'buffer', bookType: 'xlsx' });

  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = 'SWITCH may compare mixed types and blanks';
  const importWorkbook = async (buffer: Buffer) => {
    await page.locator('#file').setInputFiles({
      name: 'statuses.xlsx',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer,
    });
    await expect(dialog).toContainText(warning);
    await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(dialog).toBeHidden();
    await expect(page.getByRole('tab', { name: 'Summary', exact: true })).toBeVisible();
  };
  await importWorkbook(fixture);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [summary, data] = book.getSheets();
    const read = () => summary.range('A1:A2').getValues();
    const initial = await read();
    await data.range('A1').setValues([['Fail']]);
    const error = await read();
    await data.range('A1').setValues([['pAiD']]);
    const paid = await read();
    await data.insertRows(0);
    const moved = await read();
    await book.undo();
    await book.undo();
    const undone = await read();
    await book.redo();
    await book.redo();
    await app.open(book.id);
    const range = app.getWorkbook().getSheets()[0].range('A1:A2');
    return {
      initial,
      error,
      paid,
      moved,
      undone,
      reopened: await range.getValues(),
      formulas: await range.getFormulas(),
    };
  });
  const withLiteral = (value: unknown) => [[value], ['SWITCH(']];
  const movedFormula = `SWITCH('Data'!A2,"Draft",'Data'!B2,"Paid","Settled","Fail",'Data'!B3,"Unknown")`;
  expect(result).toEqual({
    initial: withLiteral('Pending'),
    error: withLiteral({ error: '#DIV/0!' }),
    paid: withLiteral('Settled'),
    moved: withLiteral('Settled'),
    undone: withLiteral({ error: '#DIV/0!' }),
    reopened: withLiteral('Settled'),
    formulas: [[movedFormula], ['"SWITCH("']],
  });

  await page.locator('#export-xlsx').click();
  await expect(dialog).toContainText(warning);
  const download = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = testInfo.outputPath('statuses.xlsx');
  await (await download).saveAs(path);
  const buffer = readFileSync(path);
  const output = XLSX.read(buffer, { xlfn: true }).Sheets.Summary;
  expect([output.A1.f, output.A2.f]).toEqual([`_xlfn.${movedFormula}`, '"SWITCH("']);
  await importWorkbook(buffer);
  const recalculated = await page.evaluate(async () => {
    const [summary, data] = window.opensheet.getWorkbook().getSheets();
    await data.range('A2').setValues([['Draft']]);
    return summary.range('A1:A2').getValues();
  });
  expect(recalculated).toEqual(withLiteral('Pending'));
});
