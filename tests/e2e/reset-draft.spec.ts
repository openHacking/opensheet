import { expect } from '@playwright/test';
import { test } from './scene-reference-fixture.js';
import { openBudget, openRecovery, readAttachedWorkbook } from './workbook-candidate-fixture.js';

test('reset warns about saved edits after reload and accepts a fresh demo without a warning', async ({
  page,
}) => {
  await openBudget(page);
  await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    await sheet.range('A40').setValues([[27]]);
    await sheet.range('B40').setFormulas([['A40*2']]);
  });
  const original = await readAttachedWorkbook(page);
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await readAttachedWorkbook(page)).toEqual(original);

  const reset = page.getByRole('button', { name: 'Reset demo' });
  let confirmation: string | undefined;
  page.once('dialog', async (dialog) => {
    confirmation = dialog.message();
    await dialog.dismiss();
  });
  await reset.click();
  await expect(reset).toBeEnabled();
  expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(original.id);
  expect(confirmation).toContain('Download JSON first');
  expect(await readAttachedWorkbook(page)).toEqual(original);

  page.once('dialog', (dialog) => dialog.accept());
  await reset.click();
  await expect(reset).toBeEnabled();
  const replacement = await readAttachedWorkbook(page);
  expect(replacement.id).not.toBe(original.id);
  expect(replacement.values).toEqual([[null, null]]);
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await readAttachedWorkbook(page)).toEqual(replacement);
  // An unexpected confirmation is dismissed automatically and leaves the old ID in place.
  await reset.click();
  await expect(reset).toBeEnabled();
  const fresh = await readAttachedWorkbook(page);
  expect(fresh.id).not.toBe(replacement.id);
  expect(fresh.values).toEqual([[null, null]]);

  await page.evaluate((id) => window.opensheet.open(id), original.id);
  expect(await readAttachedWorkbook(page)).toEqual(original);
});

test('a backup restored as another workbook still requires reset confirmation', async ({
  page,
  context,
}) => {
  await openBudget(page);
  const original = await readAttachedWorkbook(page);
  // A backup of an untouched demo includes its original creation metadata.
  const snapshot = await page.evaluate(async () =>
    JSON.stringify(await window.opensheet.getWorkbook().toJSON()),
  );
  const recovery = await openRecovery(context, original.id);
  await recovery.locator('#restore-backup-file').setInputFiles({
    name: 'demo.json',
    mimeType: 'application/json',
    buffer: Buffer.from(snapshot),
  });
  await expect(recovery.locator('#scene-title')).toHaveText('Budget Simulator');
  const restored = await readAttachedWorkbook(recovery);
  expect(restored.id).not.toBe(original.id);
  expect(restored.revision).toBe(original.revision);
  await recovery.reload();
  await expect(recovery.locator('#scene-title')).toHaveText('Budget Simulator');

  let confirmation: string | undefined;
  recovery.once('dialog', async (dialog) => {
    confirmation = dialog.message();
    await dialog.dismiss();
  });
  const reset = recovery.getByRole('button', { name: 'Reset demo' });
  await reset.click();
  await expect(reset).toBeEnabled();
  expect(await recovery.evaluate(() => window.sceneReferences.read('budget'))).toBe(restored.id);
  expect(confirmation).toContain('Download JSON first');
  expect(await readAttachedWorkbook(recovery)).toEqual(restored);
});

test('a read-only tab asks before resetting the writer’s saved demo', async ({ page, context }) => {
  await openBudget(page);
  const original = await readAttachedWorkbook(page);
  const reader = await context.newPage();
  await openBudget(reader);
  expect(await readAttachedWorkbook(reader)).toEqual({ ...original, writable: false });
  let confirmation: string | undefined;
  reader.once('dialog', async (dialog) => {
    confirmation = dialog.message();
    await dialog.dismiss();
  });
  const reset = reader.getByRole('button', { name: 'Reset demo' });
  await reset.click();
  await expect(reset).toBeEnabled();
  expect(confirmation).toContain('Download JSON first');
  expect(await reader.evaluate(() => window.sceneReferences.read('budget'))).toBe(original.id);
  expect(await readAttachedWorkbook(page)).toEqual(original);
});

test('reset refuses an existing draft without creating or publishing a candidate', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => window.opensheet.getWorkbook().id);
  const formula = page.getByRole('combobox', { name: 'Formula bar' });
  await formula.fill('unfinished draft');
  await page.evaluate(() => document.querySelector<HTMLButtonElement>('#reset-demo')!.click());
  await expect(page.locator('#notice')).toContainText('Finish or cancel editing');
  expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(original);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(original);
  await expect(formula).toHaveValue('unfinished draft');
  expect(await page.evaluate(() => window.opensheet.hasDraft)).toBe(true);
});

test('a draft started during reset prevents candidate publication and remains editable', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const original = await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    const prototype = Object.getPrototypeOf(book);
    const ready = prototype.ready;
    prototype.ready = async function () {
      const result = await ready.call(this);
      if (this !== book) {
        prototype.ready = ready;
        (window as any).resetDraftCandidate = this.id;
        await new Promise<void>((resolve) => ((window as any).resumeResetDraft = resolve));
      }
      return result;
    };
    return book.id;
  });
  await page.getByRole('button', { name: 'Reset demo' }).click();
  await expect
    .poll(() => page.evaluate(() => Boolean((window as any).resumeResetDraft)))
    .toBe(true);
  const formula = page.getByRole('combobox', { name: 'Formula bar' });
  await formula.fill('unfinished reset draft');
  await page.evaluate(() => (window as any).resumeResetDraft());
  await expect(page.locator('#notice')).toContainText('Workbook changed during reset');
  expect(await page.evaluate(() => window.sceneReferences.read('budget'))).toBe(original);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().id)).toBe(original);
  await expect(formula).toHaveValue('unfinished reset draft');
  expect(await page.evaluate(() => window.opensheet.hasDraft)).toBe(true);
  const candidateAbsent = await page.evaluate(async () => {
    const request = indexedDB.open('opensheet');
    const db = await new Promise<IDBDatabase>((resolve, reject) => {
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    const read = db
      .transaction('heads')
      .objectStore('heads')
      .get((window as any).resetDraftCandidate);
    const result = await new Promise((resolve, reject) => {
      read.onsuccess = () => resolve(read.result);
      read.onerror = () => reject(read.error);
    });
    db.close();
    return result === undefined;
  });
  expect(candidateAbsent).toBe(true);
  await formula.press('Enter');
  await expect.poll(() => page.evaluate(() => window.opensheet.hasDraft)).toBe(false);
  await expect
    .poll(() =>
      page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues()),
    )
    .toEqual([['unfinished reset draft']]);
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1').getValues(),
    ),
  ).toEqual([['unfinished reset draft']]);
});
