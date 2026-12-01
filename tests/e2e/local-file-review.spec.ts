import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { expect, test, type Page } from '@playwright/test';
import * as XLSX from 'xlsx';

const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const sourceName = 'interop-reader-2026-10-23-type-probe.authored.xlsx';
const sourceURL = new URL(`../../benchmarks/${sourceName}`, import.meta.url);

function currentWorkbook(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    return { id: book.id, revision: book.revision, file: await book.toJSON() };
  });
}

function inspectFile(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [data, other] = book.getSheets();
    return {
      names: book.getSheets().map((sheet) => sheet.name),
      values: await data.range('A1:F2').getValues(),
      crossSheet: await other.range('A1').getValues(),
      formulas: [
        (await data.range('F1:G1').getFormulas())[0],
        (await other.range('A1').getFormulas())[0],
      ],
      merges: book.sheetData(data.id).merges,
      note: await data.range('C2').getNotes(),
      link: (await data.range('C2').getLinks())[0][0]?.target,
    };
  });
}

test('reviews a local XLSX before replacing the workbook and round-trips supported edits', async ({
  page,
}, testInfo) => {
  const source = await readFile(sourceURL);
  const sourceHash = '1799a73906b450ed6475e2e95a6b343189e725e416013a568e398b503836c65a';
  expect(createHash('sha256').update(source).digest('hex')).toBe(sourceHash);
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await currentWorkbook(page);
  const input = page.locator('#file');
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const confirmImport = report.getByRole('button', { name: 'Import converted workbook' });
  const inputSource = () => input.setInputFiles({ name: sourceName, mimeType, buffer: source });

  await inputSource();
  await expect(report).toContainText('Rich text flattened to plain text');
  await expect(report.locator('li', { hasText: 'Data: G1:' })).toContainText(
    'Formula uses a function that OpenSheet does not support',
  );
  await expect(confirmImport).toBeVisible();
  expect(await currentWorkbook(page)).toEqual(before);
  await report.getByRole('button', { name: 'Close dialog' }).click();
  await expect(report).toBeHidden();
  expect(await currentWorkbook(page)).toEqual(before);

  await input.setInputFiles({ name: 'broken.xlsx', mimeType, buffer: Buffer.from([80, 75, 3, 4]) });
  await expect(page.locator('#notice')).toContainText('Invalid ZIP');
  expect(await currentWorkbook(page)).toEqual(before);

  await inputSource();
  await confirmImport.click();
  await expect(page.getByRole('tab', { name: 'Other', exact: true })).toBeVisible();
  const initial = {
    names: ['Data', 'Other'],
    values: [
      ['0001', 42, true, 45293, 0.125, 50],
      ['你好\nsecond line', 8, 'Source', null, null, null],
    ],
    crossSheet: [[84]],
    formulas: [['SUM(B1:B2)', 'TYPE(C1)'], ['Data!B1*2']],
    merges: [{ startRow: 2, endRow: 3, startColumn: 0, endColumn: 2 }],
    note: [['Public note']],
    link: 'https://example.com/source',
  };
  expect(await inspectFile(page)).toEqual(initial);
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  const address = page.getByRole('textbox', { name: 'Cell address' });
  await address.fill('B1');
  await address.press('Enter');
  const formulaBar = page.getByRole('combobox', { name: 'Formula bar' });
  await expect(formulaBar).toHaveValue('42');
  const initialRevision = (await currentWorkbook(page)).revision;
  await formulaBar.fill('43');
  await formulaBar.press('Enter');
  const edited = {
    ...initial,
    values: [['0001', 43, true, 45293, 0.125, 51], initial.values[1]],
    crossSheet: [[86]],
  };
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBeGreaterThan(initialRevision);
  expect(await inspectFile(page)).toEqual(edited);

  const downloads: string[] = [];
  page.on('download', (download) => downloads.push(download.suggestedFilename()));
  await page.locator('#export-xlsx').click();
  await expect(report).toContainText('Rich text flattened to plain text');
  expect(downloads).toEqual([]);
  const downloaded = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const download = await downloaded;
  const output = testInfo.outputPath('reviewed.xlsx');
  await download.saveAs(output);
  const bytes = await readFile(output);
  const {
    Sheets: { Data, Other },
  } = XLSX.read(bytes, { type: 'buffer', cellNF: true });
  expect(Data.A1).toMatchObject({ t: 's', v: '0001' });
  expect(Data.C1).toMatchObject({ t: 'b', v: true });
  expect(Data.D1).toMatchObject({ t: 'n', v: 45293 });
  expect(Data['!merges']).toEqual([{ s: { r: 2, c: 0 }, e: { r: 2, c: 1 } }]);
  expect(Data.F1.f).toBe('SUM(B1:B2)');
  expect(Other.A1.f).toBe('Data!B1*2');

  const editedId = (await currentWorkbook(page)).id;
  await input.setInputFiles({ name: 'reviewed.xlsx', mimeType, buffer: bytes });
  await expect(report.locator('li', { hasText: 'Data: G1:' })).toContainText(
    'Formula uses a function that OpenSheet does not support',
  );
  await confirmImport.click();
  await expect.poll(async () => (await currentWorkbook(page)).id).not.toBe(editedId);
  expect(await inspectFile(page)).toEqual(edited);
  expect(
    createHash('sha256')
      .update(await readFile(sourceURL))
      .digest('hex'),
  ).toBe(sourceHash);
});

test('cancels a pending XLSX read, ignores late results and can retry the same file', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await currentWorkbook(page);
  const cancel = page.getByRole('button', { name: 'Cancel import', exact: true });
  const open = page.getByRole('button', { name: 'Import file', exact: true });
  await expect(cancel).toBeHidden();
  await page.evaluate(() => {
    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(url: URL | string, options?: WorkerOptions) {
        super(url, options);
        if (!String(url).includes('file.worker')) return;
        window.Worker = NativeWorker;
        const terminate = this.terminate.bind(this);
        this.postMessage = () => {
          const deliver = this.onmessage?.bind(this);
          const terminateCount = { value: 0 };
          this.terminate = () => {
            terminateCount.value++;
            terminate();
          };
          Object.assign(window, { deliverLateImport: deliver, terminateCount });
        };
      }
    };
  });
  const selectFile = () => page.locator('#file').setInputFiles(fileURLToPath(sourceURL));
  await selectFile();
  await expect(cancel).toBeVisible();
  await expect.poll(() => page.evaluate(() => 'deliverLateImport' in window)).toBe(true);
  await cancel.focus();
  await cancel.press('Enter');
  await expect(cancel).toBeHidden();
  await expect(open).toBeFocused();
  await expect(page.locator('#notice')).toContainText('Import cancelled.');
  expect(await page.evaluate(() => (window as any).terminateCount.value)).toBe(1);
  await page.evaluate(
    (json) =>
      (window as any).deliverLateImport(
        new MessageEvent('message', { data: { file: JSON.parse(json) } }),
      ),
    JSON.stringify(before.file),
  );
  await expect(page.getByRole('dialog', { name: 'Compatibility report' })).toBeHidden();
  expect(await currentWorkbook(page)).toEqual(before);
  await selectFile();
  await page.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Other', exact: true })).toBeVisible();
  await expect(cancel).toBeHidden();
});
