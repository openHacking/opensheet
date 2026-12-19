import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';

test('publishes recovered literal entity text from a foreign XLSX and reopens it', async ({
  page,
}) => {
  const fixture = new URL(
    '../../benchmarks/xlsx-literal-entities-openpyxl-2026-12-03.xlsx',
    import.meta.url,
  );
  const bytes = readFileSync(fixture);
  const expected = JSON.parse(
    readFileSync(new URL(fixture.href.replace(/\.xlsx$/, '.json')), 'utf8'),
  );
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(expected.sha256);
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const original = await page.evaluate(() => window.opensheet.getWorkbook().id);
  await page.locator('#file').setInputFiles({
    name: 'literal-entities.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  });
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(report).toContainText('Literal entity text recovered from a verified XLSX cell');
  await expect(report.getByRole('button', { name: 'Import converted workbook' })).toHaveCount(0);
  await expect(page.locator('#save-state')).toContainText('Imported locally · Saved');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).not.toBe(original);
  await report.getByRole('button', { name: 'Close dialog' }).click();
  const values = () =>
    page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      return book.getSheets()[0].range('A1:E2').getValues();
    });
  expect(await values()).toEqual(expected.values);
  await page.reload();
  await expect(page.getByRole('tab', { name: expected.sheet, exact: true })).toBeVisible();
  expect(await values()).toEqual(expected.values);
});
