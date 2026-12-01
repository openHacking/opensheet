import { expect } from '@playwright/test';
import { test } from './scene-reference-fixture.js';
import * as XLSX from 'xlsx';

test('rejects an XLSX worksheet that the parser silently drops for an uncached date formula', async ({
  page,
}) => {
  const source = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    source,
    { '!ref': 'A1', A1: { t: 'n', f: 'DATE(2024,1,2)' } },
    'Dates',
  );
  const archive = XLSX.CFB.read(XLSX.write(source, { type: 'buffer', bookType: 'xlsx' }), {
    type: 'buffer',
  });
  const index = archive.FullPaths.findIndex((path: string) =>
    path.endsWith('worksheets/sheet1.xml'),
  );
  expect(index).toBeGreaterThanOrEqual(0);
  const xml = Buffer.from(archive.FileIndex[index].content).toString('utf8');
  expect(xml).toContain('r="A1" t="e"');
  archive.FileIndex[index].content = Buffer.from(xml.replace('r="A1" t="e"', 'r="A1" t="d"'));
  const buffer = XLSX.CFB.write(archive, { type: 'buffer', fileType: 'zip' });
  const parsed = XLSX.read(buffer, {
    type: 'buffer',
    cellNF: true,
    dense: true,
    cellFormula: true,
    sheetStubs: true,
    cellStyles: true,
    bookVBA: true,
    bookFiles: true,
  });
  expect(parsed.SheetNames).toEqual(['Dates']);
  expect(parsed.Sheets.Dates).toBeUndefined();
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 20_000 });
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook(),
      sheet = book.getSheets()[0];
    await sheet.range('A1').setValues([[7]]);
    await sheet.range('A1').setValues([[8]]);
  });
  const readState = () =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const file = await book.toJSON();
      const { bytes } = await book.storageStats();
      const read = <T>(request: IDBRequest<T>) =>
        new Promise<T>((resolve, reject) => {
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
      const db = await read(indexedDB.open('opensheet'));
      const stores = ['heads', 'records', 'sizes', 'scratch'];
      try {
        const tx = db.transaction(stores);
        const [keys, heads] = await Promise.all([
          Promise.all(stores.map((name) => read(tx.objectStore(name).getAllKeys()))),
          read(tx.objectStore('heads').getAll()),
        ]);
        return {
          id: book.id,
          revision: book.revision,
          scene: await window.sceneReferences.read('budget'),
          file,
          keys,
          heads,
          bytes,
        };
      } finally {
        db.close();
      }
    });
  const { bytes: bytesBefore, ...before } = await readState();
  await page.locator('#file').setInputFiles({
    name: 'uncached-date.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer,
  });
  await expect(page.locator('#notice')).toContainText('Missing worksheet "Dates"', {
    timeout: 20_000,
  });
  await expect(page.locator('#notice')).toContainText('the parser could not read it');
  const { bytes: bytesAfter, ...after } = await readState();
  expect(after).toEqual(before);
  // Idle compression replaces page bytes in place without changing the head or record keys.
  expect(bytesAfter).toBeLessThanOrEqual(bytesBefore);

  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook(),
      sheet = book.getSheets()[0];
    const unchanged = await sheet.range('A1').getValues();
    const undo = await book.undo(),
      undone = await sheet.range('A1').getValues();
    const redo = await book.redo(),
      redone = await sheet.range('A1').getValues();
    await app.open(book.id);
    book = app.getWorkbook();
    sheet = book.getSheets()[0];
    return { unchanged, undo, undone, redo, redone, reopened: await sheet.range('A1').getValues() };
  });
  expect(result.unchanged).toEqual([[8]]);
  expect(result.undo).toBe(true);
  expect(result.undone).toEqual([[7]]);
  expect(result.redo).toBe(true);
  expect(result.redone).toEqual([[8]]);
  expect(result.reopened).toEqual([[8]]);
});
