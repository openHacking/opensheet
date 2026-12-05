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

async function openFilterFixture(page: Page, folder: string, name: string) {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.locator('#file').setInputFiles({
    name,
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: readFileSync(`${folder}/${name}`),
  });
  return page.getByRole('dialog', { name: 'Compatibility report' });
}

async function readFilterDownload(page: Page, output: string) {
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await page.locator('#export-xlsx').click();
  await expect(report).toContainText('Worksheet filter written with hidden row flags');
  const download = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  await (await download).saveAs(output);
  return XLSX.read(readFileSync(output), { bookFiles: true, cellStyles: true });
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
    const name = author === 'openpyxl' ? 'source.xlsx' : 'source-calc.xlsx';
    const report = await openFilterFixture(page, fixtures, name);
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

    const parsed = await readFilterDownload(page, info.outputPath(`text-filters-${author}.xlsx`));
    expect(fromSheetJS(parsed).file.sheets.map((sheet) => sheet.filter)).toEqual(filters);
    for (const [index, sheetName] of parsed.SheetNames.entries()) {
      const hidden =
        parsed.Sheets[sheetName]['!rows']?.flatMap((row, i) => (row?.hidden ? [i] : [])) ?? [];
      expect(hidden).toEqual([1, ...expected[index].excluded]);
    }
  });
}

for (const author of ['openpyxl', 'calc'] as const) {
  test(`round-trips custom equality filters from ${author}`, async ({ page }, info) => {
    const criteria = [
      [{ column: 1, operator: 'eq', value: 42 }],
      [{ column: 1, operator: 'neq', value: 42 }],
      [
        { column: 1, operator: 'neq', value: 42 },
        { column: 1, operator: 'gte', value: 7 },
      ],
      [{ column: 0, operator: 'eq', value: 'North' }],
      [{ column: 0, operator: 'neq', value: 'North' }],
      [
        { column: 0, operator: 'eq', value: 'South' },
        { column: 0, operator: 'startsWith', value: 'North' },
      ],
      [{ column: 0, operator: 'eq', value: 'A*?~' }],
      [],
    ];
    const excluded = [
      [2, 3, 4, 6, 7, 8, 9],
      [1, 5, 7, 8],
      [1, 2, 4, 5, 6, 7, 8],
      [3, 4, 5, 6, 7, 8, 9],
      [1, 2, 7, 8],
      [5, 6, 7, 8, 9],
      [1, 2, 3, 4, 6, 7, 8, 9],
      [],
    ];
    if (author === 'calc') {
      criteria[0] = [];
      excluded[0] = [];
      criteria[5].pop();
      excluded[5] = [1, 2, 4, 5, 6, 7, 8, 9];
      criteria[6][0].value = 'A~.*~.~~';
      criteria[7] = [{ column: 0, operator: 'eq', value: 'N.rth' }];
      excluded[6] = excluded[7] = [1, 2, 3, 4, 5, 6, 7, 8, 9];
    }
    const filters = criteria.map((terms, index) =>
      terms.length
        ? {
            mode: index === 5 && terms.length > 1 ? 'any' : 'all',
            headerRows: 1,
            range: { startRow: 0, startColumn: 0, endRow: 10, endColumn: 2 },
            criteria: terms,
          }
        : null,
    );
    const expected = filters.map((filter, index) => ({
      filter,
      excluded: excluded[index],
      storedHidden: true,
    }));
    const name = author === 'openpyxl' ? 'source.xlsx' : 'source-calc.xlsx';
    const report = await openFilterFixture(page, 'benchmarks/xlsx-exact-filter-2026-12-05', name);
    await expect(report).toContainText('Numeric Pair: A1: Worksheet filter imported');
    await expect(report).toContainText(
      `${author === 'calc' ? 'Numeric Equals' : 'Unsupported Pattern'}: A1: Worksheet filter range and criteria are not imported`,
    );
    await report.getByRole('button', { name: 'Import converted workbook' }).click();
    const numericPair = page.getByRole('tab', { name: 'Numeric Pair', exact: true });
    await expect(numericPair).toBeVisible();
    await expect.poll(() => readFilters(page)).toEqual(expected);

    const result = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [, sheet] = book.getSheets();
      await sheet.range('B3').setValues([[42]]);
      const afterEdit = book.filteredRows(sheet.id);
      const undone = await book.undo();
      return { afterEdit, undone };
    });
    expect(result).toEqual({ afterEdit: [1, 2, 5, 7, 8], undone: true });
    await page.reload();
    await expect(numericPair).toBeVisible();
    await expect.poll(() => readFilters(page)).toEqual(expected);

    const parsed = await readFilterDownload(page, info.outputPath(`exact-filters-${author}.xlsx`));
    expect(fromSheetJS(parsed).file.sheets.map((sheet) => sheet.filter)).toEqual(filters);
    for (const [index, sheetName] of parsed.SheetNames.entries()) {
      const hidden =
        parsed.Sheets[sheetName]['!rows']?.flatMap((row, i) => (row?.hidden ? [i] : [])) ?? [];
      expect(hidden).toEqual([...new Set([1, ...excluded[index]])]);
    }
  });
}
