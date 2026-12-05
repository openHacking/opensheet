import { readFileSync } from 'node:fs';
import { expect, test, type Page } from '@playwright/test';
import * as XLSX from 'xlsx';
import { fromSheetJS } from '@opensheetjs/adapter-sheetjs';

const fixtures = 'benchmarks/xlsx-text-filter-2026-12-05';
const predicates = [
  [{ column: 0, operator: 'contains', value: 'A*?~' }],
  [{ column: 0, operator: 'startsWith', value: 'North' }],
  [{ column: 0, operator: 'endsWith', value: 'Q4' }],
  [{ column: 0, operator: 'notContains', value: 'draft' }],
  [
    { column: 0, operator: 'startsWith', value: 'North' },
    { column: 0, operator: 'endsWith', value: 'Q4' },
  ],
  [
    { column: 0, operator: 'startsWith', value: 'North' },
    { column: 1, operator: 'gte', value: 10 },
  ],
];
const filteredRows = [
  [2, 3, 4, 5, 7, 8, 9],
  [2, 3, 5, 6, 8, 9],
  [2, 4, 5, 6, 8, 9],
  [2, 8, 9],
  [2, 5, 6, 8, 9],
  [2, 3, 5, 6, 7, 8, 9],
];

function readFilters(page: Page) {
  return page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    return book.getSheets().map(({ id }) => {
      const sheet = book.sheetData(id);
      return {
        filter: sheet.filter,
        excluded: book.filteredRows(id),
        storedHidden: sheet.rows[sheet.rowOrder[1]]?.hidden,
      };
    });
  });
}

for (const author of ['openpyxl', 'calc'] as const) {
  test(`round-trips supported text filters from ${author}`, async ({ page }, info) => {
    const filters = predicates.map((criteria, i) =>
      i === 0 && author === 'calc'
        ? null
        : {
            mode: i === 4 ? 'any' : 'all',
            headerRows: 1,
            range: { startRow: 0, startColumn: 0, endRow: 10, endColumn: 2 },
            criteria,
          },
    );
    const expected = filters.map((filter, index) => ({
      filter,
      excluded: filter ? filteredRows[index] : [],
      storedHidden: true,
    }));
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const name = author === 'openpyxl' ? 'source.xlsx' : 'source-calc.xlsx';
    await page.locator('#file').setInputFiles({
      name,
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer: readFileSync(`${fixtures}/${name}`),
    });
    const report = page.getByRole('dialog', { name: 'Compatibility report' });
    await expect(report).toContainText('Starts: A1: Worksheet filter imported');
    await expect(report).toContainText(
      author === 'calc'
        ? 'Contains: A1: Worksheet filter range and criteria are not imported'
        : 'Contains: A1: Worksheet filter imported',
    );
    await report.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'And Amount', exact: true })).toBeVisible();
    await expect.poll(() => readFilters(page)).toEqual(expected);

    const history = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const starts = book.getSheets()[1];
      await starts.range('A3').setValues([['North accepted']]);
      const edited = book.filteredRows(starts.id);
      const undone = await book.undo();
      const afterUndo = book.filteredRows(starts.id);
      await starts.setFilter(null);
      const cleared = book.filteredRows(starts.id);
      const sheet = book.sheetData(starts.id);
      const manuallyHidden = sheet.rows[sheet.rowOrder[1]]?.hidden;
      const restored = await book.undo();
      return { edited, undone, afterUndo, cleared, manuallyHidden, restored };
    });
    expect(history).toEqual({
      edited: [3, 5, 6, 8, 9],
      undone: true,
      afterUndo: filteredRows[1],
      cleared: [],
      manuallyHidden: true,
      restored: true,
    });
    await page.reload();
    await expect(page.getByRole('tab', { name: 'And Amount', exact: true })).toBeVisible();
    await expect.poll(() => readFilters(page)).toEqual(expected);

    await page.locator('#export-xlsx').click();
    await expect(report).toContainText('Worksheet filter written with hidden row flags');
    const download = page.waitForEvent('download');
    await report.getByRole('button', { name: 'Download converted XLSX' }).click();
    const output = info.outputPath(`text-filters-${author}.xlsx`);
    await (await download).saveAs(output);
    const parsed = XLSX.read(readFileSync(output), { bookFiles: true, cellStyles: true });
    expect(fromSheetJS(parsed).file.sheets.map((sheet) => sheet.filter)).toEqual(filters);
    for (const [index, sheetName] of parsed.SheetNames.entries()) {
      const hidden =
        parsed.Sheets[sheetName]['!rows']?.flatMap((row, i) => (row?.hidden ? [i] : [])) ?? [];
      expect(hidden).toEqual([1, ...expected[index].excluded]);
    }
  });
}
