import { mkdir, writeFile } from 'node:fs/promises';
import { dirname } from 'node:path';
import { expect, test } from '@playwright/test';
import * as XLSX from 'xlsx';
import { MAX_FOREIGN_FILE_BYTES } from '../../apps/playground/src/file-limits.js';

function storedWorkbookOfSize(bytes: number) {
  const sheet = XLSX.utils.aoa_to_sheet([[42]]);
  const seed = XLSX.write(XLSX.utils.book_new(sheet, 'Boundary'), {
    type: 'buffer',
    bookType: 'xlsx',
  });
  const archive = XLSX.CFB.read(seed, { type: 'buffer' });
  const entry = '/xl/media/fixture-padding.bin';
  const write = () =>
    XLSX.CFB.write(archive, { type: 'buffer', fileType: 'zip', compression: false });
  XLSX.CFB.utils.cfb_add(archive, entry, Buffer.alloc(1));
  const paddingLength = bytes - write().length + 1;
  XLSX.CFB.utils.cfb_add(archive, entry, Buffer.alloc(paddingLength));
  return write();
}

test('imports a valid XLSX at exactly 20 MiB and rejects one byte more', async ({
  page,
}, testInfo) => {
  const saveWorkbook = async (name: string, size: number) => {
    const path = testInfo.outputPath(name);
    await mkdir(dirname(path), { recursive: true });
    const bytes = storedWorkbookOfSize(size);
    expect(bytes.length).toBe(size);
    await writeFile(path, bytes);
    return path;
  };
  const overLimit = await saveWorkbook('over-limit.xlsx', MAX_FOREIGN_FILE_BYTES + 1);
  const exactLimit = await saveWorkbook('exact-limit.xlsx', MAX_FOREIGN_FILE_BYTES);
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const identity = () =>
    page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      return { id: book.id, revision: book.revision };
    });
  const initial = await identity();
  const workers: string[] = [];
  page.on('worker', (worker) => {
    if (/\/file\.worker(?:\.ts|-.*\.js)(?:\?|$)/.test(worker.url())) workers.push(worker.url());
  });
  await page.locator('#file').setInputFiles(overLimit);
  await expect(page.locator('#notice')).toContainText(
    'Files larger than 20 MiB cannot be imported.',
  );
  expect(await identity()).toEqual(initial);
  expect(workers).toHaveLength(0);

  await page.locator('#file').setInputFiles(exactLimit);
  const dialog = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(dialog).toContainText('Embedded media');
  expect(await identity()).toEqual(initial);
  await dialog.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');
  expect(workers).toHaveLength(1);
  const value = () =>
    page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues());
  expect(await value()).toEqual([[42]]);
  const imported = await identity();
  await page.reload();
  await expect(page.getByRole('tab', { name: 'Boundary', exact: true })).toBeVisible();
  expect(await identity()).toEqual(imported);
  expect(await value()).toEqual([[42]]);
});
