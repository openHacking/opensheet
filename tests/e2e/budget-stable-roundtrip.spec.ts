import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { expect, test, type Page } from '@playwright/test';

const references = [
  "'Launch budget'!$D2*'Launch budget'!E$2",
  "'Launch budget'!$D$2+'Launch budget'!E$2",
];

async function openBudget(page: Page) {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
}

function readBudget(page: Page) {
  return page.evaluate(async () => {
    const [budget, notes] = window.opensheet.getWorkbook().getSheets();
    return {
      quantity: await budget.range('D2').getValues(),
      total: await budget.range('F11').getValues(),
      line: await budget.range('F2').getValues(),
      references: await notes.range('D2:E2').getValues(),
      referencesDisplay: await notes.range('D2:E2').getDisplayValues(),
      formulas: await notes.range('D2:E2').getFormulas(),
      copied: await notes.range('E3:F3').getFormulas(),
      copiedValues: await notes.range('E3:F3').getValues(),
    };
  });
}

test('downloads the budget with mixed references after compatibility review', async ({
  page,
}, info) => {
  await openBudget(page);
  await page.evaluate(async (formulas) => {
    const [, notes] = window.opensheet.getWorkbook().getSheets();
    await notes.range('D2:E2').setFormulas([formulas]);
  }, references);
  const original = await readBudget(page);
  expect(original.total).toEqual([[13097]]);
  expect(original.references).toEqual([[2400, 2401]]);
  expect(original.referencesDisplay).toEqual([['2400', '2401']]);
  expect(original.formulas).toEqual([references]);
  const downloads: string[] = [];
  page.on('download', (file) => downloads.push(file.suggestedFilename()));
  await page.locator('#export-xlsx').click();
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(report).toContainText('Formula result requires recalculation');
  expect(downloads).toEqual([]);
  const downloading = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  await (await downloading).saveAs(info.outputPath('budget.xlsx'));
});

for (const [name, quantity, total] of [
  ['calc-initial.xlsx', 1, 13097],
  ['calc-edited.xlsx', 3, 17897],
] as const) {
  test(`budget reimport preserves mixed reference anchors from ${name}`, async ({ page }) => {
    const directory = new URL('../../benchmarks/budget-stable-reader-2026-12-02/', import.meta.url);
    const evidence = JSON.parse(readFileSync(new URL('report.json', directory), 'utf8'));
    const buffer = readFileSync(new URL(name, directory));
    expect(createHash('sha256').update(buffer).digest('hex')).toBe(evidence.artifacts[name].sha256);
    await openBudget(page);
    await page.locator('#file').setInputFiles({
      name,
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer,
    });
    const report = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(report).toContainText('Worksheet print settings imported');
    const accept = report.getByRole('button', { name: 'Import converted workbook' });
    if (await accept.isVisible()) await accept.click();
    else await report.press('Escape');
    await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');
    const original = await readBudget(page);
    expect(original).toMatchObject({
      quantity: [[quantity]],
      line: [[quantity * 2400]],
      total: [[total]],
      references: [[quantity * 2400, quantity + 2400]],
      formulas: [references],
    });
    expect(original.referencesDisplay).toEqual([
      quantity === 1 ? ['$2,400.00', '$2,401.00'] : ['$7,200.00', '$2,403.00'],
    ]);

    await page.getByRole('tab', { name: 'Launch budget', exact: true }).click();
    const address = page.getByRole('textbox', { name: 'Cell address' });
    await address.fill('D2');
    await address.press('Enter');
    const formula = page.getByRole('combobox', { name: 'Formula bar' });
    await expect(formula).toHaveValue(String(quantity));
    const revision = await page.evaluate(() => window.opensheet.getWorkbook().revision);
    await formula.fill('2');
    await formula.press('Enter');
    await expect
      .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
      .toBe(revision + 1);
    const edited = await readBudget(page);
    expect(edited).toMatchObject({
      quantity: [[2]],
      line: [[4800]],
      total: [[15497]],
      references: [[4800, 2402]],
      formulas: [references],
    });
    await page.evaluate(() => window.opensheet.getWorkbook().undo());
    expect(await readBudget(page)).toEqual(original);
    await page.evaluate(() => window.opensheet.getWorkbook().redo());
    expect(await readBudget(page)).toEqual(edited);

    await page.evaluate(async () => {
      const [, notes] = window.opensheet.getWorkbook().getSheets();
      await notes.range('D2:E2').copyTo(notes.range('E3:F3'));
    });
    const copied = await readBudget(page);
    expect(copied.copied).toEqual([
      ["('Launch budget'!$D3*'Launch budget'!F$2)", "('Launch budget'!$D$2+'Launch budget'!F$2)"],
    ]);
    expect(copied.copiedValues).toEqual([[4800, 4802]]);
    await page.reload();
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    expect(await readBudget(page)).toEqual(copied);
  });
}
