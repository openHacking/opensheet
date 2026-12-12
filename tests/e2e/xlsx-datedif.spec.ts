import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import { createWorkbookFile } from '@opensheetjs/core';
import * as XLSX from 'xlsx';

for (const dateSystem of ['1900', '1904'] as const) {
  test(`DATEDIF recalculates across sheets, history and XLSX conversion (${dateSystem})`, async ({
    page,
  }) => {
    const formulas = ['D', 'M', 'Y', 'MD', 'YM', 'YD'].map(
      (unit) => `DATEDIF(Inputs!A1,Inputs!B1,"${unit}")`,
    );
    const snapshot = JSON.stringify({
      ...createWorkbookFile({ sheets: [{ name: 'Periods' }, { name: 'Inputs' }] }),
      dateSystem,
    });

    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
    const history = await page.evaluate(
      async ({ snapshot, formulas }) => {
        const app = window.opensheet;
        await app.loadJSON(snapshot);
        const book = app.getWorkbook();
        const [periods, inputs] = book.getSheets();
        const range = periods.range('A1:A6');
        await inputs.range('A1:B1').setValues([['2024-01-31', '2024-03-01']]);
        await range.setFormulas(formulas.map((formula) => [formula]));
        const initial = await range.getValues();
        await inputs.range('B1').setValues([['2025-02-28']]);
        const changed = await range.getValues();
        await book.undo();
        const undone = await range.getValues();
        await book.redo();
        await app.open(book.id);
        const reopened = await app.getWorkbook().getSheets()[0].range('A1:A6').getValues();
        return { initial, changed, undone, reopened, sourceId: book.id };
      },
      { snapshot, formulas },
    );
    const initial = [[30], [1], [0], [-1], [1], [30]];
    const changed = [[394], [12], [1], [28], [0], [28]];
    expect(history).toMatchObject({ initial, changed, undone: initial, reopened: changed });

    const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
    const warning = 'Other readers can calculate DATEDIF differently';
    await page.locator('#export-xlsx').click();
    await expect(dialog).toContainText(warning);
    const download = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
    const buffer = readFileSync(await (await download).path());
    const output = XLSX.read(buffer, { xlfn: true });
    expect(Boolean(output.Workbook?.WBProps?.date1904)).toBe(dateSystem === '1904');
    expect(formulas.map((_, index) => output.Sheets.Periods[`A${index + 1}`].f)).toEqual(formulas);

    await page.locator('#file').setInputFiles({
      name: 'periods.xlsx',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer,
    });
    await expect(dialog).toContainText(warning);
    await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
    await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, history.sourceId);
    const result = await page.evaluate(async () => {
      const [periods, inputs] = window.opensheet.getWorkbook().getSheets();
      const range = periods.range('A1:A6');
      const reopened = await range.getValues();
      await inputs.range('B1').setValues([['2024-01-30']]);
      return { reopened, reversed: await range.getValues() };
    });
    expect(result).toEqual({
      reopened: changed,
      reversed: formulas.map(() => [{ error: '#NUM!' }]),
    });
  });
}
