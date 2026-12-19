import { expect, test } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';
import * as XLSX from 'xlsx';
import { fromSheetJSWithRules } from '@opensheetjs/adapter-sheetjs';
import { createWorkbookFile } from '@opensheetjs/core';
import { exportPrint } from '@opensheetjs/formats';

const fixture = new URL(
  '../../benchmarks/xlsx-print-layout-2026-12-05/source.xlsx',
  import.meta.url,
);

test('changes printed cell errors without changing formulas or error diagnostics', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-cell-errors-2026-12-20/source.xlsx');
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Worksheet print settings imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Checks', exact: true })).toBeVisible();
  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  const mode = dialog.getByRole('combobox', { name: 'Print cell errors as' });
  const open = async () => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const print = async (filename: string, replacement?: string) => {
    const download = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download print layout' }).click();
    const path = info.outputPath(`${filename}.html`);
    await (await download).saveAs(path);
    const output = await page.context().newPage();
    await output.goto(pathToFileURL(path).href);
    const sheets = output.locator('.page');
    await expect(sheets).toHaveCount(2);
    await expect(output.locator('footer')).toHaveText(['Page 1 of 2', 'Page 2 of 2']);
    await expect(output.locator('.controls')).toContainText(
      '3 cells contain spreadsheet errors: B1, B2, B5.',
    );
    await expect(sheets.nth(0).locator('[data-cell]')).toHaveText(
      replacement
        ? ['Check', replacement, 'Feed', replacement, '#DIV/0!']
        : ['Check', 'Feed', '#DIV/0!'],
    );
    await expect(sheets.nth(1).locator('[data-cell]')).toHaveText(
      replacement
        ? ['Check', replacement, 'Dispatch', replacement, '13']
        : ['Check', 'Dispatch', '13'],
    );
    if (browserName === 'chromium')
      await output.pdf({ path: info.outputPath(`${filename}.pdf`), preferCSSPageSize: true });
    await output.close();
  };
  await open();
  await expect(mode).toHaveValue('dash');
  await print('dash', '--');
  await open();
  await mode.selectOption('blank');
  await dialog.getByRole('button', { name: 'Save settings' }).click();
  await expect(dialog).toBeHidden();
  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      await book.undo();
      const before = book.getSheets()[0].getPrintSettings()?.cellErrors;
      await book.redo();
      await app.open(book.id);
      const sheet = app.getWorkbook().getSheets()[0];
      return [before, sheet.getPrintSettings()?.cellErrors, await sheet.range('B1:C2').getValues()];
    }),
  ).toEqual([
    'dash',
    'blank',
    [
      [{ error: '#DIV/0!' }, null],
      [{ error: '#NUM!' }, '#DIV/0!'],
    ],
  ]);
  await open();
  await expect(mode).toHaveValue('blank');
  await print('blank');
  await open();
  await mode.selectOption('NA');
  await print('na', '#N/A');
  const download = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('Worksheet print settings written to XLSX');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const xlsx = info.outputPath('edited.xlsx');
  await (await download).saveAs(xlsx);
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(xlsx), { bookFiles: true }));
  expect(file.sheets[0].printSettings?.cellErrors).toBe('blank');
});

test('edits custom print page limits and round-trips them through XLSX', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-page-limits-2026-12-20/source.xlsx');
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Print page limits imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Depot', exact: true })).toBeVisible();
  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  const wide = dialog.getByRole('textbox', { name: 'Pages wide' });
  const tall = dialog.getByRole('textbox', { name: 'Pages tall' });
  const open = async () => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const print = async (name: string, markers: string[][]) => {
    const download = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download print layout' }).click();
    const path = info.outputPath(`${name}.html`);
    await (await download).saveAs(path);
    const output = await page.context().newPage();
    await output.goto(pathToFileURL(path).href);
    const papers = output.locator('.page');
    await expect(papers).toHaveCount(markers.length);
    for (const [index, values] of markers.entries()) {
      await expect(papers.nth(index).locator('[data-cell]')).toHaveText(['Depot map', ...values]);
      await expect(papers.nth(index).locator('footer')).toHaveText(
        `Page ${index + 1} of ${markers.length}`,
      );
    }
    await expect(output.locator('#overflow')).toHaveAttribute('data-count', '0');
    if (browserName === 'chromium')
      await output.pdf({ path: info.outputPath(`${name}.pdf`), preferCSSPageSize: true });
    await output.close();
  };
  await open();
  await expect(wide).toHaveValue('2');
  await expect(tall).toHaveValue('2');
  await print('source', [['Receiving'], ['Packing'], ['Dispatch'], ['Returns']]);
  await open();
  await wide.fill('2000');
  const save = dialog.getByRole('button', { name: 'Save settings' });
  await save.click();
  await expect(dialog.getByRole('alert')).toContainText('Enter page limits from 1 to 200');
  await wide.fill('1');
  await save.click();
  await expect(dialog).toBeHidden();
  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      await book.undo();
      const before = book.getSheets()[0].getPrintSettings()?.scale;
      await book.redo();
      await app.open(book.id);
      return [before, app.getWorkbook().getSheets()[0].getPrintSettings()];
    }),
  ).toEqual([
    { pagesWide: 2, pagesTall: 2 },
    expect.objectContaining({
      scale: { pagesWide: 1, pagesTall: 2 },
      rowBreaks: [25],
      columnBreaks: [5],
    }),
  ]);
  await open();
  await expect(wide).toHaveValue('1');
  await print('edited', [
    ['Receiving', 'Packing'],
    ['Dispatch', 'Returns'],
  ]);
  const download = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('XLSX print page limits may scale or paginate differently');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const xlsx = info.outputPath('edited.xlsx');
  await (await download).saveAs(xlsx);
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(xlsx), { bookFiles: true }));
  expect(file.sheets[0].printSettings).toMatchObject({
    scale: { pagesWide: 1, pagesTall: 2 },
    rowBreaks: [25],
    columnBreaks: [5],
    repeatRows: [0, 1],
    repeatColumns: [0, 1],
  });
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-page-limits-2026-12-20/edited-calc-saved.xlsx');
  await expect(review).toContainText('Print page limits imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('textbox', { name: 'Workbook name' })).toHaveValue(
    'edited-calc-saved',
  );
  expect(
    await page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].getPrintSettings()),
  ).toMatchObject({
    scale: { pagesWide: 1, pagesTall: 2 },
    repeatRows: [0, 1],
    repeatColumns: [0, 1],
  });
});

test('fits every row on each horizontal page and round-trips the scaling mode', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-fit-height-2026-12-20/source.xlsx');
  const review = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(review).toContainText('Fit to height imported');
  await review.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Schedule', exact: true })).toBeVisible();
  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  const scaling = dialog.getByRole('combobox', { name: 'Scaling', exact: true });
  const open = async () => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const save = async () => {
    await dialog.getByRole('button', { name: 'Save settings' }).click();
    await expect(dialog).toBeHidden();
  };
  await open();
  await expect(scaling).toHaveValue('fit-height');
  await scaling.selectOption('fit-width');
  await save();
  await open();
  await scaling.selectOption('fit-height');
  await save();
  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      await book.undo();
      const undone = book.getSheets()[0].getPrintSettings()?.scale;
      await book.redo();
      await app.open(book.id);
      return [undone, app.getWorkbook().getSheets()[0].getPrintSettings()];
    }),
  ).toEqual([
    'fit-width',
    expect.objectContaining({ scale: 'fit-height', rowBreaks: [31], columnBreaks: [4] }),
  ]);
  await open();
  await expect(scaling).toHaveValue('fit-height');
  const layoutDownload = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download print layout' }).click();
  const html = info.outputPath('fit-height.html');
  await (await layoutDownload).saveAs(html);
  const output = await page.context().newPage();
  await output.goto(pathToFileURL(html).href);
  const papers = output.locator('.page');
  await expect(papers).toHaveCount(2);
  await expect(output.locator('footer')).toHaveText(['Page 1 of 2', 'Page 2 of 2']);
  await expect(papers.nth(0).locator('[data-cell]')).toHaveText([
    'Local time',
    'Departures',
    'End of shift',
    'Last boarding',
  ]);
  await expect(papers.nth(1).locator('[data-cell]')).toHaveText([
    'Local time',
    'Arrivals',
    'End of shift',
    'Last arrival',
  ]);
  await expect(output.locator('#overflow')).toHaveAttribute('data-count', '0');
  if (browserName === 'chromium')
    await output.pdf({ path: info.outputPath('fit-height.pdf'), preferCSSPageSize: true });
  await output.close();
  const xlsxDownload = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(review).toContainText('XLSX fit to height may scale or paginate differently');
  await review.getByRole('button', { name: 'Download converted XLSX' }).click();
  const xlsx = info.outputPath('fit-height.xlsx');
  await (await xlsxDownload).saveAs(xlsx);
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(xlsx), { bookFiles: true }));
  expect(file.sheets[0].printSettings).toMatchObject({
    scale: 'fit-height',
    repeatColumns: [0, 1],
    rowBreaks: [31],
    columnBreaks: [4],
  });
});

test('fits a worksheet on one page and preserves the saved manual breaks', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-fit-page-2026-12-20/source.xlsx');
  const compatibility = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(compatibility).toContainText('Worksheet print settings imported');
  await compatibility.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Inventory', exact: true })).toBeVisible();
  await expect(compatibility).toBeHidden();

  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  const scaling = dialog.getByRole('combobox', { name: 'Scaling', exact: true });
  const open = async () => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const print = async (name: string, expectedPages: number) => {
    const download = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download print layout' }).click();
    const path = info.outputPath(`${name}.html`);
    await (await download).saveAs(path);
    const output = await page.context().newPage();
    await output.goto(pathToFileURL(path).href);
    await expect(output.locator('.page')).toHaveCount(expectedPages);
    await expect(output.locator('footer')).toHaveText(
      Array.from({ length: expectedPages }, (_, index) => `Page ${index + 1} of ${expectedPages}`),
    );
    for (const marker of ['Inventory', 'Right edge', 'Last row', 'Last cell'])
      await expect(output.getByText(marker, { exact: true })).toBeVisible();
    await expect(output.getByText(/Hidden row|Hidden column|Outside area/)).toHaveCount(0);
    await expect(output.locator('#overflow')).toHaveAttribute('data-count', '0');
    if (browserName === 'chromium')
      await output.pdf({ path: info.outputPath(`${name}.pdf`), preferCSSPageSize: true });
    await output.close();
  };

  await open();
  await expect(scaling).toHaveValue('fixed');
  await print('fixed', 4);
  await open();
  await scaling.selectOption('fit-page');
  await expect(dialog.getByLabel('Scale (%)', { exact: true })).toBeHidden();
  await dialog.getByRole('button', { name: 'Save settings' }).click();
  await expect(dialog).toBeHidden();
  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      await book.undo();
      const original = book.getSheets()[0].getPrintSettings()?.scale;
      await book.redo();
      await app.open(book.id);
      return [original, app.getWorkbook().getSheets()[0].getPrintSettings()];
    }),
  ).toEqual([
    100,
    expect.objectContaining({ scale: 'fit-page', rowBreaks: [29], columnBreaks: [4] }),
  ]);
  await open();
  await expect(scaling).toHaveValue('fit-page');
  await print('fit-page', 1);

  const download = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(compatibility).toContainText('XLSX fit to one page may scale differently');
  await compatibility.getByRole('button', { name: 'Download converted XLSX' }).click();
  const xlsx = info.outputPath('fit-page.xlsx');
  await (await download).saveAs(xlsx);
  const parsed = fromSheetJSWithRules(XLSX.read(readFileSync(xlsx), { bookFiles: true }));
  expect(parsed.file.sheets[0].printSettings).toMatchObject({
    scale: 'fit-page',
    rowBreaks: [29],
    columnBreaks: [4],
  });
  await page.locator('#file').setInputFiles(xlsx);
  await expect(compatibility).toContainText('Fit to one page imported');
  await compatibility.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(compatibility).toBeHidden();
  await expect(page.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('fit-page');
  await open();
  await expect(scaling).toHaveValue('fit-page');
  await scaling.selectOption('fixed');
  await print('fixed-again', 4);
});

test('changes the first page number without changing first-page and even-page placement', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-start-number-2026-12-20/source.xlsx');
  const compatibility = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(compatibility).toContainText('Worksheet print settings imported');
  await expect(page.getByRole('tab', { name: 'Dispatch', exact: true })).toBeVisible();
  await compatibility.press('Escape');

  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  const firstNumber = dialog.getByLabel('First page number', { exact: true });
  const save = dialog.getByRole('button', { name: 'Save settings' });
  const open = async () => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const print = async (label: string, start: number) => {
    const download = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download print layout' }).click();
    const path = info.outputPath(`${label}.html`);
    await (await download).saveAs(path);
    const output = await page.context().newPage();
    await output.goto(pathToFileURL(path).href);
    const printed = output.locator('.page');
    await expect(printed).toHaveCount(4);
    for (const [index, marker] of ['Load', 'Transit', 'Arrival', 'Receipt'].entries()) {
      const paper = output.getByRole('region', { name: `Page ${start + index}`, exact: true });
      const header = ['Start & confirm', 'Handoff Dispatch', 'Dispatch report', 'Handoff Dispatch'][
        index
      ];
      await expect(paper.locator('[data-cell]')).toHaveText([marker]);
      await expect(paper.locator('header')).toHaveText(header);
      if (index === 0) await expect(paper.locator('footer')).toHaveText(`Opening ${start} of 4`);
      else if (index === 2)
        await expect(paper.locator('footer')).toHaveText(`Page ${start + 2} of 4`);
      else await expect(paper.locator('footer')).toHaveCount(0);
    }
    if (browserName === 'chromium')
      await output.pdf({ path: info.outputPath(`${label}.pdf`), preferCSSPageSize: true });
    await output.close();
  };

  await open();
  await expect(firstNumber).toHaveValue('6');
  await print('source', 6);
  await open();
  await firstNumber.fill('6.5');
  await save.click();
  await expect(dialog.getByRole('alert')).toContainText('Enter a whole first page number');
  await firstNumber.fill('11');
  await save.click();
  await expect(dialog).toBeHidden();
  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      await book.undo();
      const old = book.getSheets()[0].getPrintSettings()?.firstPageNumber;
      await book.redo();
      await app.open(book.id);
      return [old, app.getWorkbook().getSheets()[0].getPrintSettings()?.firstPageNumber];
    }),
  ).toEqual([6, 11]);
  await open();
  await expect(firstNumber).toHaveValue('11');
  await print('edited', 11);

  await open();
  await firstNumber.clear();
  await save.click();
  await expect(dialog).toBeHidden();
  await open();
  await expect(firstNumber).toHaveValue('');
  await print('automatic', 1);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());

  const download = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(compatibility).toContainText('Worksheet print settings written to XLSX');
  await compatibility.getByRole('button', { name: 'Download converted XLSX' }).click();
  const xlsx = info.outputPath('edited.xlsx');
  await (await download).saveAs(xlsx);
  const parsed = fromSheetJSWithRules(XLSX.read(readFileSync(xlsx), { bookFiles: true }), {
    unsupported: 'strict',
  });
  expect(parsed.file.sheets[0].printSettings?.firstPageNumber).toBe(11);
});

test('prints first-page and even-page headers and keeps disabled text for reuse', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-page-variants-2026-12-20/source.xlsx');
  const compatibility = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(compatibility).toContainText('Worksheet print settings imported');
  await expect(page.getByRole('tab', { name: 'Dispatch', exact: true })).toBeVisible();
  await compatibility.press('Escape');

  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  const first = dialog.getByRole('checkbox', { name: 'Different first page' });
  const even = dialog.getByRole('checkbox', { name: 'Different even pages' });
  const evenHeader = dialog.getByLabel('Even page right header', { exact: true });
  const open = async () => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const save = async () => {
    await dialog.getByRole('button', { name: 'Save settings' }).click();
    await expect(dialog).toBeHidden();
  };
  const print = async (label: string, headers: string[], footers: string[]) => {
    const download = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download print layout' }).click();
    const output = info.outputPath(`${label}.html`);
    await (await download).saveAs(output);
    const preview = await page.context().newPage();
    await preview.goto(pathToFileURL(output).href);
    const pages = preview.locator('.page');
    await expect(pages).toHaveCount(4);
    for (const [index, marker] of ['Load', 'Transit', 'Arrival', 'Receipt'].entries()) {
      const printed = pages.nth(index);
      await expect(printed.locator('[data-cell]')).toHaveText([marker]);
      await expect(printed.locator('header')).toHaveText(headers[index]);
      if (footers[index]) await expect(printed.locator('footer')).toHaveText(footers[index]);
      else await expect(printed.locator('footer')).toHaveCount(0);
    }
    if (browserName === 'chromium')
      await preview.pdf({ path: info.outputPath(`${label}.pdf`), preferCSSPageSize: true });
    await preview.close();
  };

  await open();
  await expect(first).toBeChecked();
  await expect(even).toBeChecked();
  await expect(evenHeader).toHaveValue('Handoff &A');
  const enabledFooters = ['Opening 1 of 4', '', 'Page 3 of 4', ''];
  await print(
    'source',
    ['Start & confirm', 'Handoff Dispatch', 'Dispatch report', 'Handoff Dispatch'],
    enabledFooters,
  );

  await open();
  await dialog.getByLabel('First page left header', { exact: true }).fill('Release &A');
  await even.uncheck();
  await expect(evenHeader).toBeHidden();
  await save();
  const history = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await book.undo();
    const undone = sheet.getPrintSettings()?.headerFooter?.even;
    await book.redo();
    await app.open(book.id);
    return {
      undone,
      reopened: app.getWorkbook().getSheets()[0].getPrintSettings()?.headerFooter?.even,
    };
  });
  expect(history).toEqual({
    undone: { enabled: true, header: { right: 'Handoff &A' } },
    reopened: { enabled: false, header: { right: 'Handoff &A' } },
  });
  await open();
  await print(
    'disabled',
    ['Release Dispatch', 'Dispatch report', 'Dispatch report', 'Dispatch report'],
    ['Opening 1 of 4', 'Page 2 of 4', 'Page 3 of 4', 'Page 4 of 4'],
  );

  await open();
  await even.check();
  await expect(evenHeader).toHaveValue('Handoff &A');
  await save();
  await open();
  await print(
    'edited',
    ['Release Dispatch', 'Handoff Dispatch', 'Dispatch report', 'Handoff Dispatch'],
    enabledFooters,
  );

  const pending = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(compatibility).toContainText('Worksheet print settings written to XLSX');
  await compatibility.getByRole('button', { name: 'Download converted XLSX' }).click();
  const file = info.outputPath('edited.xlsx');
  await (await pending).saveAs(file);
  const parsed = XLSX.read(readFileSync(file), { bookFiles: true });
  expect(
    fromSheetJSWithRules(parsed, { unsupported: 'strict' }).file.sheets[0].printSettings
      ?.headerFooter,
  ).toEqual({
    header: { center: 'Dispatch report' },
    footer: { right: 'Page &P of &N' },
    first: { enabled: true, header: { left: 'Release &A' }, footer: { right: 'Opening &P of &N' } },
    even: { enabled: true, header: { right: 'Handoff &A' } },
  });
});

test('edits printable headers and footers and preserves the page fields after reopening', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-header-footer-2026-12-20/source.xlsx');
  const compatibility = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(compatibility).toContainText('Worksheet print settings imported');
  await expect(page.getByRole('tab', { name: 'Register', exact: true })).toBeVisible();
  await compatibility.press('Escape');

  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  const open = async () => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const preview = async (name: string, right: string) => {
    const pending = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download print layout' }).click();
    const file = info.outputPath(`${name}.html`);
    await (await pending).saveAs(file);
    const output = await page.context().newPage();
    await output.goto(pathToFileURL(file).href);
    const pages = output.locator('.page');
    await expect(pages).toHaveCount(2);
    for (const [index, body] of ['Opening', 'Closing'].entries()) {
      const printed = pages.nth(index);
      await expect(printed.locator('header span')).toHaveText([
        'Sales & Support',
        'Register',
        right,
      ]);
      await expect(printed.locator('footer span')).toHaveText([
        'Verified',
        '',
        `Page ${index + 1} of 2`,
      ]);
      await expect(printed.locator('[data-cell]')).toHaveText([body]);
      expect(
        await printed.evaluate((element) => {
          const header = element.querySelector('header')!.getBoundingClientRect();
          const grid = element.querySelector('.grid')!.getBoundingClientRect();
          const footer = element.querySelector('footer')!.getBoundingClientRect();
          return header.bottom < grid.top && footer.top > grid.bottom;
        }),
      ).toBe(true);
    }
    if (browserName === 'chromium')
      await output.pdf({ path: info.outputPath(`${name}.pdf`), preferCSSPageSize: true });
    await output.close();
  };

  await open();
  const right = dialog.getByLabel('Right header', { exact: true });
  await expect(right).toHaveValue('Internal <Copy>');
  await expect(dialog.getByLabel('Right footer', { exact: true })).toHaveValue('Page &P of &N');
  await preview('source', 'Internal <Copy>');

  await open();
  await right.fill('&F');
  const save = dialog.getByRole('button', { name: 'Save settings' });
  await save.click();
  await expect(dialog.getByRole('alert')).toContainText('Use a single line');
  await right.fill('Approved <Q4>');
  await save.click();
  await expect(dialog).toBeHidden();
  const history = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await book.undo();
    const undone = sheet.getPrintSettings()?.headerFooter?.header?.right;
    await book.redo();
    await app.open(book.id);
    return { undone, reopened: app.getWorkbook().getSheets()[0].getPrintSettings()?.headerFooter };
  });
  expect(history).toEqual({
    undone: 'Internal <Copy>',
    reopened: {
      header: { left: 'Sales && Support', center: '&A', right: 'Approved <Q4>' },
      footer: { left: 'Verified', right: 'Page &P of &N' },
      scaleWithDoc: false,
    },
  });
  await open();
  await preview('edited', 'Approved <Q4>');

  const pending = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(compatibility).toContainText('Worksheet print settings written to XLSX');
  await compatibility.getByRole('button', { name: 'Download converted XLSX' }).click();
  const file = info.outputPath('edited.xlsx');
  await (await pending).saveAs(file);
  const parsed = XLSX.read(readFileSync(file), { bookFiles: true });
  expect(fromSheetJSWithRules(parsed).file.sheets[0].printSettings?.headerFooter).toEqual(
    history.reopened,
  );
});

test('prints worksheet headings, centering and gridlines after saving and reopening', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-appearance-2026-12-20/source.xlsx');
  const compatibility = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(compatibility).toContainText('Worksheet print settings imported');
  const accept = compatibility.getByRole('button', { name: 'Import converted workbook' });
  if (await accept.isVisible()) await accept.click();
  else await compatibility.press('Escape');
  await expect(page.getByRole('tab', { name: 'Centered', exact: true })).toBeVisible();

  const options = page.getByRole('dialog', { name: 'Print layout' });
  const gridLines = options.getByRole('checkbox', { name: 'Gridlines', exact: true });
  const headings = options.getByRole('checkbox', { name: 'Row and column headings' });
  const horizontal = options.getByRole('checkbox', { name: 'Center horizontally' });
  const vertical = options.getByRole('checkbox', { name: 'Center vertically' });
  const openLayout = async () => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const print = async (name: string, withGrid: boolean, centerVertically: boolean) => {
    const pending = page.waitForEvent('download');
    await options.getByRole('button', { name: 'Download print layout' }).click();
    const html = info.outputPath(`${name}.html`);
    await (await pending).saveAs(html);
    const preview = await page.context().newPage();
    await preview.goto(pathToFileURL(html).href);
    const sheets = preview.locator('.page');
    await expect(sheets).toHaveCount(2);
    for (const [index, rows] of [
      ['2', '3', '5'],
      ['6', '7', '8'],
    ].entries()) {
      const sheet = sheets.nth(index);
      await expect(sheet.locator('[data-print-heading="column"]')).toHaveText(['B', 'D', 'E']);
      await expect(sheet.locator('[data-print-heading="row"]')).toHaveText(rows);
      const positions = await sheet.evaluate((element) => {
        const body = element.querySelector('.page-body')!.getBoundingClientRect();
        const grid = element.querySelector('.grid')!.getBoundingClientRect();
        return {
          x: grid.left - body.left - (body.width - grid.width) / 2,
          y: grid.top - body.top,
          yCenter: (body.height - grid.height) / 2,
        };
      });
      expect(Math.abs(positions.x)).toBeLessThan(1);
      expect(Math.abs(positions.y - (centerVertically ? positions.yCenter : 0))).toBeLessThan(1);
    }
    await expect(preview.getByText('HiddenColumn', { exact: true })).toHaveCount(0);
    await expect(preview.getByText('HiddenRow', { exact: true })).toHaveCount(0);
    await expect(preview.locator('[data-cell="B2"]')).toHaveCSS(
      'border-right-color',
      'rgb(204, 51, 68)',
    );
    await expect(preview.locator('[data-cell="D5"]')).toHaveCSS(
      'border-right-width',
      withGrid ? '1px' : '0px',
    );
    if (browserName === 'chromium')
      await preview.pdf({
        path: info.outputPath(`${name}.pdf`),
        preferCSSPageSize: true,
        printBackground: true,
      });
    await preview.close();
  };

  await openLayout();
  await expect(gridLines).not.toBeChecked();
  await expect(headings).toBeChecked();
  await expect(horizontal).toBeChecked();
  await expect(vertical).toBeChecked();
  await print('centered', false, true);

  await openLayout();
  await gridLines.check();
  await vertical.uncheck();
  await options.getByRole('button', { name: 'Save settings' }).click();
  await expect(options).toBeHidden();
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await book.undo();
    if (sheet.getPrintSettings()?.appearance?.gridLines !== false)
      throw new Error('Undo did not restore the disabled gridlines');
    await book.redo();
    await app.open(book.id);
  });
  await openLayout();
  await expect(gridLines).toBeChecked();
  await expect(vertical).not.toBeChecked();
  await print('edited', true, false);

  const pending = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(compatibility).toContainText('Worksheet print settings written to XLSX');
  await compatibility.getByRole('button', { name: 'Download converted XLSX' }).click();
  const xlsx = info.outputPath('edited.xlsx');
  await (await pending).saveAs(xlsx);
  const parsed = XLSX.read(readFileSync(xlsx), { bookFiles: true });
  expect(
    fromSheetJSWithRules(parsed).file.sheets.map(({ printSettings }) => printSettings?.appearance),
  ).toEqual([
    { gridLines: true, headings: true, horizontalCentered: true, verticalCentered: false },
    { gridLines: true, headings: false, horizontalCentered: false, verticalCentered: false },
  ]);
});

test('prints both XLSX page orders and restores an edited order after reopening', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page
    .locator('#file')
    .setInputFiles('benchmarks/xlsx-print-page-order-2026-12-20/source.xlsx');
  const compatibility = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(compatibility).toContainText('Worksheet print settings imported');
  await expect(page.getByRole('tab', { name: 'Down first' })).toBeVisible();
  await compatibility.press('Escape');

  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  const openLayout = async (sheet: string) => {
    await page.getByRole('tab', { name: sheet, exact: true }).click();
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const pageOrder = dialog.getByLabel('Page order');
  const print = async (label: string, expected: string[]) => {
    const pending = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download print layout' }).click();
    const html = info.outputPath(`${label}.html`);
    await (await pending).saveAs(html);
    const preview = await page.context().newPage();
    await preview.goto(pathToFileURL(html).href);
    const pages = preview.locator('.page');
    await expect(pages).toHaveCount(4);
    for (const [index, marker] of expected.entries())
      await expect(pages.nth(index).locator('[data-cell]')).toHaveText([marker]);
    if (browserName === 'chromium')
      await preview.pdf({ path: info.outputPath(`${label}.pdf`), preferCSSPageSize: true });
    await preview.close();
  };

  await openLayout('Down first');
  await expect(pageOrder).toHaveValue('downThenOver');
  await print('down-first', ['D-NW', 'D-SW', 'D-NE', 'D-SE']);
  await openLayout('Across first');
  await expect(pageOrder).toHaveValue('overThenDown');
  await print('across-first', ['A-NW', 'A-NE', 'A-SW', 'A-SE']);
  await openLayout('Default order');
  await expect(pageOrder).toHaveValue('downThenOver');
  await print('default-order', ['O-NW', 'O-SW', 'O-NE', 'O-SE']);

  await openLayout('Down first');
  await pageOrder.selectOption('overThenDown');
  await dialog.getByRole('button', { name: 'Save settings' }).click();
  await expect(dialog).toBeHidden();
  expect(
    await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await book.undo();
      const undone = sheet.getPrintSettings()?.pageOrder;
      await book.redo();
      const redone = sheet.getPrintSettings()?.pageOrder;
      await app.open(book.id);
      return { undone, redone };
    }),
  ).toEqual({ undone: 'downThenOver', redone: 'overThenDown' });
  await openLayout('Down first');
  await expect(pageOrder).toHaveValue('overThenDown');
  await print('edited-order', ['D-NW', 'D-NE', 'D-SW', 'D-SE']);

  const pending = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(compatibility).toContainText('Worksheet print settings written to XLSX');
  await compatibility.getByRole('button', { name: 'Download converted XLSX' }).click();
  const xlsx = info.outputPath('edited-order.xlsx');
  await (await pending).saveAs(xlsx);
  const parsed = XLSX.read(readFileSync(xlsx), { bookFiles: true });
  const sheets = fromSheetJSWithRules(parsed).file.sheets;
  expect(sheets.map((sheet) => sheet.printSettings?.pageOrder)).toEqual([
    'overThenDown',
    'overThenDown',
    'downThenOver',
  ]);
  for (const sheet of sheets)
    expect(sheet.printSettings).toMatchObject({ paper: 'A4', orientation: 'portrait', scale: 100 });
});

test('edits imported print margins and keeps pagination and XLSX settings after reopening', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.locator('#file').setInputFiles('benchmarks/xlsx-print-margins-2026-12-20/source.xlsx');
  const compatibility = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(compatibility).toContainText('Worksheet print settings imported');
  await expect(page.getByRole('tab', { name: 'Margins', exact: true })).toBeVisible();
  await compatibility.press('Escape');

  const openLayout = async () => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  };
  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  const previewLayout = async (name: string) => {
    const pending = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Download print layout' }).click();
    const html = info.outputPath(`${name}.html`);
    await (await pending).saveAs(html);
    const preview = await page.context().newPage();
    await preview.goto(pathToFileURL(html).href);
    return preview;
  };
  await openLayout();
  const left = dialog.getByLabel('Left margin (in)');
  await expect(left).toHaveValue('0.25');
  await expect(dialog.getByLabel('Right margin (in)')).toHaveValue('0');
  const original = await previewLayout('original-margins');
  await expect(original.locator('.page')).toHaveCount(1);
  await expect(original.locator('.page')).toHaveCSS('padding-left', '24px');
  await expect(original.locator('.page')).toHaveCSS('padding-top', '12px');
  await original.close();

  await openLayout();
  await left.fill('12');
  await dialog.getByRole('button', { name: 'Download print layout' }).click();
  await expect(dialog.getByRole('alert')).toHaveText(
    'Print margins leave no space on the selected paper',
  );
  await left.fill('2.625');
  await dialog.getByRole('button', { name: 'Save settings' }).click();
  await expect(dialog).toBeHidden();
  const { undone, redone } = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await book.undo();
    const undone = sheet.getPrintSettings()?.margins?.left;
    await book.redo();
    const redone = sheet.getPrintSettings()?.margins?.left;
    await app.open(book.id);
    return { undone, redone };
  });
  expect({ undone, redone }).toEqual({ undone: 0.25, redone: 2.625 });
  await openLayout();
  await expect(left).toHaveValue('2.625');
  const edited = await previewLayout('edited-margins');
  const pages = edited.locator('.page');
  await expect(pages).toHaveCount(2);
  await expect(pages.nth(0)).toHaveCSS('padding-left', '252px');
  await expect(pages.nth(0).locator('[data-cell]')).toHaveText(['Order', 'Day', 'Amount', 'Units']);
  await expect(pages.nth(1).locator('[data-cell]')).toHaveText(['Status', 'Total']);
  if (browserName === 'chromium')
    await edited.pdf({ path: info.outputPath('edited-margins.pdf'), preferCSSPageSize: true });
  await edited.close();

  const pending = page.waitForEvent('download');
  await page.locator('#export-xlsx').click();
  await expect(compatibility).toContainText('Worksheet page margins written to XLSX');
  await compatibility.getByRole('button', { name: 'Download converted XLSX' }).click();
  const xlsx = info.outputPath('edited-margins.xlsx');
  await (await pending).saveAs(xlsx);
  const parsed = XLSX.read(readFileSync(xlsx), { bookFiles: true });
  expect(fromSheetJSWithRules(parsed).file.sheets[0].printSettings?.margins).toEqual({
    top: 0.125,
    right: 0,
    bottom: 0.25,
    left: 2.625,
    header: 0.1,
  });
});

test('prints only visible order rows after applying a saved filter', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const file = createWorkbookFile({ sheets: [{ name: 'Order summary', rows: 15, columns: 4 }] });
  const fixtureState = await page.evaluate(async (snapshot) => {
    const app = window.opensheet;
    await app.loadJSON(snapshot);
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:C9').setValues([
      ['Order', 'Status', 'Amount'],
      ['Order 10', 'READY', 10],
      ['Pending order', 'pending', 12],
      ['Manually hidden', 'ready', 15],
      ['Order 21', 'ready', null],
      ['Numeric text', 'ready', '30'],
      ['Error amount', 'ready', null],
      ['Order 30', 'ready', 30],
      ['Outside filter', 'pending', 99],
    ]);
    await sheet.range('D5').setValues([[7]]);
    await sheet.range('D1').setValues([[20]]);
    await sheet.range('C5').setFormulas([['D5*3']]);
    await sheet.range('C7').setFormulas([['1/0']]);
    await book.setNamedRanges([
      {
        id: 'minimum',
        name: 'PrintThreshold',
        scopeSheetId: null,
        target: { sheetId: sheet.id, range: sheet.range('D1').bounds },
      },
    ]);
    await sheet.setConditionalFormats([
      {
        id: 'above-minimum',
        range: sheet.range('A2:A8').bounds,
        condition: { kind: 'formula', expression: '$C2>=PrintThreshold' },
        style: { background: '#92d689' },
        stopIfTrue: true,
      },
      {
        id: 'other-ready',
        range: sheet.range('A2:A8').bounds,
        condition: { kind: 'formula', expression: '$B2="ready"' },
        style: { background: '#ffdf89' },
        stopIfTrue: false,
      },
      {
        id: 'heading',
        range: sheet.range('A1').bounds,
        condition: { kind: 'text', operator: 'equals', value: 'Order', caseSensitive: true },
        style: { bold: true, background: '#b6d7fa' },
        stopIfTrue: false,
      },
    ]);
    await sheet.setRowHidden(3, true);
    await sheet.setFilter({
      mode: 'all',
      headerRows: 1,
      criteria: [
        { column: 1, operator: 'eq', value: 'ready' },
        { column: 2, operator: 'gte', value: 10 },
      ],
      range: sheet.range('A1:C8').bounds,
    });
    await sheet.setPrintSettings({
      range: sheet.range('A1:A9').bounds,
      repeatRows: [0, 1],
      rowBreaks: [4],
    });
    return { id: book.id, revision: book.revision, excluded: book.filteredRows(sheet.id) };
  }, JSON.stringify(file));
  expect(fixtureState.excluded).toEqual([2, 5, 6]);
  const downloadLayout = async (label: string) => {
    await page.getByRole('tab', { name: 'Code export' }).click();
    await page.getByRole('button', { name: 'Print layout', exact: true }).click();
    const ready = page.waitForEvent('download');
    await page.getByRole('button', { name: 'Download print layout' }).click();
    const path = info.outputPath(`${label}.html`);
    await (await ready).saveAs(path);
    const markup = readFileSync(path, 'utf8');
    expect(markup).not.toMatch(/Manually hidden|Numeric text|Error amount/);
    const preview = await page.context().newPage();
    await preview.goto(pathToFileURL(path).href);
    await expect(preview.locator('#overflow')).toHaveAttribute('data-count', '0');
    return { preview, markup };
  };
  const { preview, markup } = await downloadLayout('filtered-orders');
  expect(markup).not.toContain('Pending order');
  const pages = preview.locator('.page');
  await expect(pages).toHaveCount(2);
  await expect(pages.nth(0).locator('[data-cell]')).toHaveText(['Order', 'Order 10']);
  await expect(pages.nth(1).locator('[data-cell]')).toHaveText([
    'Order',
    'Order 21',
    'Order 30',
    'Outside filter',
  ]);
  for (const header of await preview.getByText('Order', { exact: true }).all()) {
    await expect(header).toHaveCSS('background-color', 'rgb(182, 215, 250)');
    await expect(header).toHaveCSS('font-weight', '700');
  }
  await expect(preview.getByText('Order 10', { exact: true })).toHaveCSS(
    'background-color',
    'rgb(255, 223, 137)',
  );
  for (const order of ['Order 21', 'Order 30']) {
    await expect(preview.getByText(order, { exact: true })).toHaveCSS(
      'background-color',
      'rgb(146, 214, 137)',
    );
  }
  if (browserName === 'chromium')
    await preview.pdf({
      path: info.outputPath('filtered-orders.pdf'),
      preferCSSPageSize: true,
      printBackground: true,
    });
  await preview.close();
  await page.evaluate(async ({ id, revision }) => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    if (book.revision !== revision) throw new Error('Printing changed the workbook revision');
    const [sheet] = book.getSheets();
    await sheet.range('D5').setValues([[0]]);
    await sheet.range('B3').setValues([['ready']]);
    await sheet.range('D1').setValues([[40]]);
    await app.open(id);
  }, fixtureState);
  const restored = await downloadLayout('reopened-orders');
  expect(restored.markup).not.toContain('Order 21');
  await expect(restored.preview.locator('.page').nth(0).locator('[data-cell]')).toHaveText([
    'Order',
    'Order 10',
    'Pending order',
  ]);
  await expect(restored.preview.locator('.page').nth(1).locator('[data-cell]')).toHaveText([
    'Order',
    'Order 30',
    'Outside filter',
  ]);
  await expect(restored.preview.getByText('Order 30', { exact: true })).toHaveCSS(
    'background-color',
    'rgb(255, 223, 137)',
  );
});

test('prints four pages with repeated titles and both manual break axes', async ({
  page,
  browserName,
}, info) => {
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(fixture), { bookFiles: true }));
  const { text, report } = exportPrint(file, {
    sheetId: file.sheets[0].id,
    range: 'A1:D20',
    layout: {
      paper: 'A5',
      orientation: 'landscape',
      scale: 75,
      repeatRows: [0, 1],
      repeatColumns: [0, 1],
      rowBreaks: [11],
      columnBreaks: [2],
    },
  });
  expect(report).toMatchObject({ pages: 4, scale: 75, errorCells: 0 });
  await page.setContent(text);
  const pages = page.locator('.page');
  await expect(pages).toHaveCount(4);
  for (const sheetPage of await pages.all()) {
    await expect(sheetPage.getByText('Repeat key', { exact: true })).toBeVisible();
    await expect(sheetPage.getByText('excluded 22')).toHaveCount(0);
  }
  await expect(pages.nth(0).getByText('item 11')).toBeVisible();
  await expect(pages.nth(1).getByText('Amount')).toBeVisible();
  await expect(pages.nth(2).getByText('item 12')).toBeVisible();
  await expect(pages.nth(3).getByText('row 20')).toBeVisible();
  await expect(page.locator('#overflow')).toHaveAttribute('data-count', '0');
  if (browserName === 'chromium') {
    await page.pdf({
      path: info.outputPath('print-layout.pdf'),
      preferCSSPageSize: true,
      printBackground: true,
    });
  }
});

test('downloads a standalone layout from the playground and reports clipped cells', async ({
  page,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(fixture), { bookFiles: true }));
  const sourceState = await page.evaluate(async (snapshot) => {
    const app = window.opensheet;
    await app.loadJSON(snapshot);
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1').setValues([['Long cell '.repeat(20)]]);
    await sheet.range('A1').setStyle({ align: 'right' });
    await sheet.setColumnWidth(0, 32);
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:D20').bounds });
    return { id: book.id, revision: book.revision };
  }, JSON.stringify(file));
  await page.getByRole('tab', { name: 'Code export' }).click();
  await page.getByRole('checkbox', { name: 'Selected cells only' }).check();
  await page.getByRole('button', { name: 'Print layout', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  await expect(dialog.getByLabel('Print area')).toHaveValue('A1:D20');
  const downloadReady = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download print layout' }).click();
  const download = await downloadReady;
  expect(download.suggestedFilename()).toMatch(/-print\.html$/);
  expect(
    await page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      return { id: book.id, revision: book.revision };
    }),
  ).toEqual(sourceState);
  const html = info.outputPath('downloaded-print.html');
  await download.saveAs(html);
  const output = await page.context().newPage();
  await output.goto(pathToFileURL(html).href);
  await expect(output.getByRole('button', { name: 'Print / Save as PDF' })).toBeVisible();
  await expect(output.locator('#overflow')).toContainText('A1');
  await expect(output.locator('[data-cell="A1"]')).toContainText('Long cell');
  await expect(output.getByText('excluded 22')).toHaveCount(0);
});

test('saves print settings per worksheet and uses them after reopening', async ({
  page,
  browserName,
}, info) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const { file } = fromSheetJSWithRules(XLSX.read(readFileSync(fixture), { bookFiles: true }));
  await page.evaluate((snapshot) => window.opensheet.loadJSON(snapshot), JSON.stringify(file));
  await page.getByRole('tab', { name: 'Code export' }).click();
  const button = page.getByRole('button', { name: 'Print layout', exact: true });
  const dialog = page.getByRole('dialog', { name: 'Print layout' });
  await button.click();
  await dialog.getByLabel('Print area').fill('A1:D20');
  await dialog.getByLabel('Paper').selectOption('A5');
  await dialog.getByLabel('Orientation').selectOption('landscape');
  await dialog.getByLabel('Scale (%)', { exact: true }).fill('75');
  await dialog.getByLabel('Repeat rows').fill('1');
  await dialog.getByLabel('Repeat columns').fill('A');
  await dialog.getByLabel('Break before rows').fill('12');
  await dialog.getByLabel('Break before columns').fill('E');
  const save = dialog.getByRole('button', { name: 'Save settings' });
  await save.click();
  await expect(dialog.getByRole('alert')).toContainText('Page breaks must be between cells');
  await dialog.getByLabel('Break before columns').fill('C');
  await save.click();
  await expect(dialog).toBeHidden();
  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.open(app.getWorkbook().id);
  });
  // Reopening can rebuild the results pane while its tab is being opened.
  await expect(async () => {
    if (await dialog.isVisible()) return;
    if (!(await button.isVisible()))
      await page.getByRole('tab', { name: 'Code export' }).click({ timeout: 1000 });
    await button.click({ timeout: 1000 });
    await expect(dialog).toBeVisible({ timeout: 1000 });
  }).toPass({ timeout: 10000 });
  await expect(dialog.getByLabel('Print area')).toHaveValue('A1:D20');
  await expect(dialog.getByLabel('Repeat columns')).toHaveValue('A:A');
  await expect(dialog.getByLabel('Break before rows')).toHaveValue('12');
  const downloaded = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download print layout' }).click();
  const path = info.outputPath('saved-print-layout.html');
  await (await downloaded).saveAs(path);
  const preview = await page.context().newPage();
  await preview.goto(pathToFileURL(path).href);
  await expect(preview.locator('.page')).toHaveCount(4);
  await expect(preview.getByText('Repeat key', { exact: true })).toHaveCount(4);
  await expect(preview.getByText('excluded 22')).toHaveCount(0);
  await expect(preview.locator('#overflow')).toHaveAttribute('data-count', '0');
  if (browserName === 'chromium')
    await preview.pdf({
      path: info.outputPath('saved-print-layout.pdf'),
      preferCSSPageSize: true,
      printBackground: true,
    });

  await button.click();
  await dialog.getByLabel('Paper').selectOption('letter');
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('E22').setValues([['New revision']]);
  });
  await save.click();
  await expect(dialog.getByRole('alert')).toContainText('Workbook changed');
  await expect
    .poll(() =>
      page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].getPrintSettings()?.paper),
    )
    .toBe('A5');
});
