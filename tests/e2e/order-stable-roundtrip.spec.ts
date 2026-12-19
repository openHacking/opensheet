import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { expect, test, type Page } from '@playwright/test';

function readOrders(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [orders, summary] = book.getSheets();
    return {
      names: [orders.name, summary.name],
      rows: await orders.range('A2:E4').getValues(),
      formulas: await orders.range('D2:E4').getFormulas(),
      prices: await orders.range('C2:C4').getDisplayValues(),
      total: await summary.range('A1').getValues(),
      sum: await summary.range('A1').getFormulas(),
      merges: book.sheetData(orders.id).merges,
      title: await orders.range('G1').getValues(),
    };
  });
}

for (const [folder, name, quantity, total] of [
  ['order-stable-reader-2026-12-02', 'calc-baseline.xlsx', 4, 164.5],
  ['order-stable-reader-2026-12-02', 'calc-edited.xlsx', 6, 189.5],
  ['order-calc-ui-2026-12-02', 'calc-ui-orders.xlsx', 6, 189.5],
] as const) {
  test(`saved order workload reimports, recalculates and reopens from ${name}`, async ({
    page,
  }) => {
    const directory = new URL(`../../benchmarks/${folder}/`, import.meta.url);
    const evidence = JSON.parse(readFileSync(new URL('report.json', directory), 'utf8'));
    if (folder === 'order-calc-ui-2026-12-02') {
      const ods = readFileSync(new URL('calc-ui-orders.ods', directory));
      expect(createHash('sha256').update(ods).digest('hex')).toBe(
        evidence.artifacts['calc-ui-orders.ods'].sha256,
      );
    }
    const buffer = readFileSync(new URL(name, directory));
    expect(createHash('sha256').update(buffer).digest('hex')).toBe(evidence.artifacts[name].sha256);
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    await page.locator('#file').setInputFiles({
      name,
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer,
    });
    const preview = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(preview).toContainText('Worksheet print settings imported');
    const accept = preview.getByRole('button', { name: 'Import converted workbook' });
    if (await accept.isVisible()) await accept.click();
    else await preview.press('Escape');
    await expect(page.getByRole('tab', { name: 'Orders', exact: true })).toBeVisible();
    await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');
    const imported = await readOrders(page);
    expect(imported).toEqual({
      names: ['Orders', 'Summary'],
      rows: [
        ['0003', 1, 100, true, 100],
        ['0002', 2, 7.25, false, 14.5],
        ['0001', quantity, 12.5, true, quantity * 12.5],
      ],
      formulas: [
        ['TRUE()', '(B2*C2)'],
        ['FALSE()', '(B3*C3)'],
        ['TRUE()', '(B4*C4)'],
      ],
      prices: [['100.00'], ['7.25'], ['12.50']],
      total: [[total]],
      sum: [['SUM(Orders!E2:E4)']],
      merges: [{ startRow: 0, endRow: 1, startColumn: 6, endColumn: 8 }],
      title: [['Orders']],
    });

    const hidden = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [orders] = book.getSheets();
      await orders.setFilter({
        mode: 'all',
        headerRows: 1,
        criteria: [{ column: 3, operator: 'eq', value: true }],
      });
      const hidden = book.filteredRows(orders.id).filter((row) => row < 4);
      await orders.setFilter(null);
      return hidden;
    });
    expect(hidden).toEqual([2]);

    const address = page.getByRole('textbox', { name: 'Cell address' });
    await address.fill('B4');
    await address.press('Enter');
    const formula = page.getByRole('combobox', { name: 'Formula bar' });
    await expect(formula).toHaveValue(String(quantity));
    const revision = await page.evaluate(() => window.opensheet.getWorkbook().revision);
    await formula.fill('7');
    await formula.press('Enter');
    await expect
      .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
      .toBe(revision + 1);
    const edited = await readOrders(page);
    expect(edited.rows[2]).toEqual(['0001', 7, 12.5, true, 87.5]);
    expect(edited.total).toEqual([[202]]);
    await page.evaluate(() => window.opensheet.getWorkbook().undo());
    expect(await readOrders(page)).toEqual(imported);
    await page.evaluate(() => window.opensheet.getWorkbook().redo());
    expect(await readOrders(page)).toEqual(edited);
    await page.reload();
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    expect(await readOrders(page)).toEqual(edited);
  });
}
