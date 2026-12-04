import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import * as XLSX from 'xlsx';
import type { SheetJSWorkbook } from '@opensheetjs/adapter-sheetjs';

test.beforeEach(async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(() => {
    const NativeWorker = window.Worker;
    window.Worker = new Proxy(NativeWorker, {
      construct(target, args) {
        const worker = Reflect.construct(target, args) as Worker;
        if (String(args[0]).includes('xlsx-export.worker')) {
          (window as any).exportTestWorker = worker;
          const terminate = worker.terminate.bind(worker);
          worker.terminate = () => {
            (window as any).exportWorkerTerminated = true;
            terminate();
          };
          worker.addEventListener('message', (event) => {
            event.stopImmediatePropagation();
            (window as any).releaseExport = () => worker.onmessage?.call(worker, event);
            (window as any).releaseLargeExport = () =>
              worker.onmessage?.call(
                worker,
                new MessageEvent('message', {
                  data: { ...event.data, buffer: new ArrayBuffer(20 * 1024 * 1024 + 1) },
                }),
              );
          });
        }
        return worker;
      },
    });
  });
});

test('warns before downloading an XLSX larger than the playground import limit', async ({
  page,
}) => {
  await page.locator('#export-xlsx').click();
  await expect
    .poll(() => page.evaluate(() => typeof (window as any).releaseLargeExport))
    .toBe('function');
  await page.evaluate(() => (window as any).releaseLargeExport());
  await expect(page.getByRole('dialog', { name: 'Compatibility report' })).toContainText(
    'exceeds the 20 MiB import limit of this playground and cannot be reopened here',
  );
});

test('downloads supported validation after reviewing XLSX rule losses', async ({ page }) => {
  await page.evaluate(async () => {
    const [sheet] = window.opensheet.getWorkbook().getSheets();
    await sheet.range('A1').setValues([[42]]);
    await sheet.range('B1:C1').setValues([['Open, pending', null]]);
    await sheet.setValidationRules([
      {
        id: 'quantity',
        range: sheet.range('A1').bounds,
        rule: { kind: 'number', operator: 'gt', first: 0, allowBlank: false, policy: 'reject' },
      },
      {
        id: 'status',
        range: sheet.range('B1').bounds,
        rule: { kind: 'list', values: ['Open, pending'], allowBlank: true, policy: 'warn' },
      },
      {
        id: 'empty-option',
        range: sheet.range('C1').bounds,
        rule: { kind: 'list', values: [''], allowBlank: true, policy: 'warn' },
      },
    ]);
  });
  await page.locator('#export-xlsx').click();
  await expect
    .poll(() => page.evaluate(() => typeof (window as any).releaseExport))
    .toBe('function');
  await page.evaluate(() => (window as any).releaseExport());
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Numeric validation rules written as XLSX decimal rules');
  await expect(dialog).toContainText('Typed options use a hidden worksheet');
  await expect(dialog).toContainText(
    'XLSX export requires supported, non-overlapping worksheet validation rules',
  );
  const download = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const file = await download;
  const parsed: SheetJSWorkbook = XLSX.read(await readFile((await file.path())!), {
    type: 'buffer',
    bookFiles: true,
  });
  const xml = new TextDecoder().decode(parsed.files!['xl/worksheets/sheet1.xml'].content);
  expect(xml).toContain('<dataValidations count="2">');
  expect(xml).toContain(
    'operator="greaterThan" allowBlank="0" showErrorMessage="1" errorStyle="stop" sqref="A1"><formula1>0</formula1>',
  );
  expect(xml).toContain('sqref="B1"');
  expect(xml).not.toContain('sqref="C1"');
  expect(parsed.Sheets['OpenSheet Lists'].A1.v).toBe('Open, pending');
  expect(parsed.Sheets[parsed.SheetNames[0]].A1.v).toBe(42);
});

test('downloads numeric and text conditional formatting and discloses unsupported rules', async ({
  page,
}) => {
  const revision = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A2').setValues([[42], ['Open']]);
    await sheet.setConditionalFormats([
      {
        id: 'quantity',
        range: sheet.range('A1:A2').bounds,
        condition: { kind: 'number', operator: 'gt', first: 0 },
        style: { background: '#aa5577', bold: true },
        stopIfTrue: true,
      },
      {
        id: 'status',
        range: sheet.range('A2').bounds,
        condition: { kind: 'text', operator: 'equals', value: 'Open', caseSensitive: true },
        style: { italic: true },
        stopIfTrue: false,
      },
      {
        id: 'formula',
        range: sheet.range('B2').bounds,
        condition: { kind: 'formula', expression: 'Other!B2>0' },
        style: { italic: true },
        stopIfTrue: false,
      },
    ]);
    return book.revision;
  });
  await page.locator('#export-xlsx').click();
  await page.waitForFunction(() => typeof (window as any).releaseExport === 'function');
  await page.evaluate(() => (window as any).releaseExport());
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('XLSX includes stop-if-true, but LibreOffice can remove it');
  await expect(dialog).toContainText(
    'XLSX export omitted conditional rules with unsupported predicates',
  );
  await expect(dialog).toContainText('Text conditional formatting uses XLSX text functions');
  const download = page.waitForEvent('download');
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  const file = await download;
  const parsed: SheetJSWorkbook = XLSX.read(await readFile((await file.path())!), {
    type: 'buffer',
    bookFiles: true,
  });
  const xml = (path: string) => new TextDecoder().decode(parsed.files![path].content);
  expect(xml('xl/worksheets/sheet1.xml')).toContain(
    '<conditionalFormatting sqref="A1:A2"><cfRule type="expression" dxfId="0" priority="1" stopIfTrue="1"><formula>IF(AND(ISNUMBER(A1),NOT(ISLOGICAL(A1))),A1&gt;0,FALSE())</formula></cfRule></conditionalFormatting>',
  );
  expect(xml('xl/worksheets/sheet1.xml')).toContain(
    '<formula>IF(ISTEXT(A2),EXACT(A2,"Open"),FALSE())</formula>',
  );
  expect(xml('xl/worksheets/sheet1.xml')).not.toContain('sqref="B2"');
  expect(xml('xl/styles.xml')).toContain('<bgColor rgb="FFAA5577"/>');
  const [sheetName] = parsed.SheetNames;
  expect(parsed.Sheets[sheetName].A1.v).toBe(42);
  expect(parsed.Sheets[sheetName].A2.v).toBe('Open');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
});

test('rejects a completed export when the workbook changed during worker processing', async ({
  page,
}) => {
  const downloads: string[] = [];
  page.on('download', (download) => downloads.push(download.suggestedFilename()));
  await page.locator('#export-xlsx').click();
  await expect
    .poll(() => page.evaluate(() => typeof (window as any).releaseExport))
    .toBe('function');
  await expect(page.locator('#export-xlsx')).toBeDisabled();
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([['new value']]);
    (window as any).releaseExport();
  });
  await expect(page.locator('#notice')).toContainText('Workbook changed; export again');
  await expect(page.locator('#export-xlsx')).toBeEnabled();
  expect(downloads).toEqual([]);
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
    ),
  ).toEqual([['new value']]);
});

test('rejects a reviewed export when the workbook changes before download', async ({ page }) => {
  const downloads: string[] = [];
  page.on('download', (download) => downloads.push(download.suggestedFilename()));
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([['']]);
  });
  await page.locator('#export-xlsx').click();
  await expect
    .poll(() => page.evaluate(() => typeof (window as any).releaseExport))
    .toBe('function');
  await page.evaluate(() => (window as any).releaseExport());
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Empty text may be lost');
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([['new value']]);
  });
  await dialog.getByRole('button', { name: 'Download converted XLSX' }).click();
  await expect(page.locator('#notice')).toContainText('Workbook changed; export again');
  expect(downloads).toEqual([]);
});

for (const [type, message] of [
  ['error', 'Could not prepare XLSX'],
  ['messageerror', 'Could not receive XLSX'],
] as const) {
  test(`recovers the export control after a worker ${type}`, async ({ page }) => {
    await page.locator('#export-xlsx').click();
    await expect
      .poll(() => page.evaluate(() => typeof (window as any).exportTestWorker?.onmessage))
      .toBe('function');
    await page.evaluate((type) => {
      const worker = (window as any).exportTestWorker as Worker;
      if (type === 'messageerror') worker.dispatchEvent(new MessageEvent(type));
      else worker.dispatchEvent(new ErrorEvent(type));
    }, type);
    await expect(page.locator('#notice')).toContainText(message);
    await expect(page.locator('#export-xlsx')).toBeEnabled();
    expect(await page.evaluate(() => (window as any).exportWorkerTerminated)).toBe(true);
  });
}
