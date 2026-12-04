import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import * as XLSX from 'xlsx';
import type { SheetJSWorkbook } from '../../packages/adapter-sheetjs/src/types.js';

const source = readFileSync(
  new URL('../../benchmarks/xlsx-external-links-reader-2026-12-04/source.xlsx', import.meta.url),
);

test('reviews lost external workbook parts and preserves local values and hyperlinks', async ({
  page,
}, testInfo) => {
  const externalRequests: string[] = [];
  await page.route('https://example.invalid/**', async (route) => {
    externalRequests.push(route.request().url());
    await route.abort();
  });
  await page.goto('/#budget');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const current = () =>
    page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      return { id: book.id, revision: book.revision };
    });
  const before = await current();
  const choose = () =>
    page.locator('#file').setInputFiles({
      name: 'external-links.xlsx',
      mimeType: 'application/octet-stream',
      buffer: source,
    });
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await choose();
  await expect(dialog).toContainText('External workbook and data link parts are not imported');
  await expect(dialog).toContainText('1 omitted');
  expect(await current()).toEqual(before);
  await page.locator('#dialog-close').click();
  await expect(dialog).toBeHidden();
  expect(await current()).toEqual(before);
  await choose();
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Inventory', exact: true })).toBeVisible();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const id = app.getWorkbook().id;
    await app.open(id);
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    return {
      values: await sheet.range('A1:B2').getValues(),
      links: await sheet.range('A2').getLinks(),
      report: book.metadata.extensions['opensheet.importReport'],
    };
  });
  expect(result.values).toEqual([
    ['Item', 'Units'],
    ['Desk', 42],
  ]);
  expect(result.links[0][0]).toMatchObject({ target: 'https://example.invalid/guide' });
  expect(result.report).toMatchObject({
    summary: { dropped: 1 },
    issues: expect.arrayContaining([
      expect.objectContaining({ code: 'XLSX_EXTERNAL_LINK_PARTS_DROPPED', count: 1 }),
    ]),
  });
  const imported = await current();
  await page.locator('#export-xlsx').click();
  await expect(dialog).toContainText('External workbook and data link parts are not imported');
  const downloading = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const path = testInfo.outputPath('converted.xlsx');
  await (await downloading).saveAs(path);
  const output: XLSX.WorkBook & Pick<SheetJSWorkbook, 'files'> = XLSX.read(readFileSync(path), {
    bookFiles: true,
  });
  expect(Object.keys(output.files ?? {}).some((path) => /^xl\/externallinks\//i.test(path))).toBe(
    false,
  );
  expect(output.Sheets.Inventory.A2.l?.Target).toBe('https://example.invalid/guide');
  expect(output.Sheets.Inventory.B2.v).toBe(42);
  expect(await current()).toEqual(imported);
  expect(externalRequests).toEqual([]);
});
