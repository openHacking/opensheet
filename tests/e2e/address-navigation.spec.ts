import { expect, test } from '@playwright/test';

test('navigates qualified ranges and rejects invalid targets before switching sheets', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const ids = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const original = book.getSheets()[0].id;
    const target = await book.addSheet("O'Brien ! Q1", { rows: 10, columns: 10 });
    return { original, target: target.id };
  });
  const box = page.getByRole('textbox', { name: 'Cell address' });
  const initial = await page.evaluate(() => window.opensheet.selection.get());
  await box.fill("'O''Brien ! Q1'!A100");
  await box.press('Enter');
  await expect(page.locator('.os-toast')).toContainText('Range exceeds sheet dimensions');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(initial);
  await box.fill("'O''Brien ! Q1'!$B$2:$D$4");
  await box.press('Enter');
  await expect
    .poll(() => page.evaluate(() => window.opensheet.selection.get()))
    .toEqual({ sheetId: ids.target, startRow: 1, endRow: 4, startColumn: 1, endColumn: 4 });
  await expect(box).toHaveValue('B2:D4');
  await box.fill('unfinished');
  await box.press('Escape');
  await expect(box).toHaveValue('B2:D4');
  await expect(page.getByRole('grid', { name: 'Spreadsheet', exact: true })).toBeFocused();
});

test('keeps an address draft during data refresh and ignores composing Enter', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const box = page.getByRole('textbox', { name: 'Cell address' });
  await box.fill('C10');
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([['refresh']]);
    const input = document.querySelector<HTMLInputElement>('.os-namebox')!;
    input.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Enter', isComposing: true, bubbles: true }),
    );
  });
  await expect(box).toHaveValue('C10');
  expect(await page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(0);
  await box.press('Enter');
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(9);
});

test('address navigation waits for an active composition to finish', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const target = await page.evaluate(async () => {
    const sheet = await window.opensheet.getWorkbook().addSheet('预算表', { rows: 10, columns: 8 });
    return sheet.id;
  });
  const initial = await page.evaluate(() => window.opensheet.selection.get());
  const box = page.getByRole('textbox', { name: 'Cell address' });
  const address = "'预算表'!C3";
  await box.fill(address);
  await box.dispatchEvent('compositionstart');
  await box.press('Enter');
  await box.press('Escape');
  await expect(box).toBeFocused();
  await expect(box).toHaveValue(address);
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(initial);

  await box.dispatchEvent('compositionend');
  await box.press('Enter');
  await expect(box).toHaveValue('C3');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual({
    sheetId: target,
    startRow: 2,
    endRow: 3,
    startColumn: 2,
    endColumn: 3,
  });

  await box.fill('D4');
  await box.dispatchEvent('compositionstart');
  await page.getByRole('combobox', { name: 'Formula bar' }).focus();
  await expect(box).toHaveValue('C3');
  await box.fill('D4');
  await box.press('Enter');
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(3);
});

test('the address box selects whole rows and columns within the target sheet', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(async () => {
    const { opensheet: app } = window;
    const book = app.getWorkbook();
    const target = await book.addSheet("O'Brien ! Q1", { rows: 12, columns: 8 });
    return { id: target.id, revision: book.revision, selection: app.selection.get() };
  });
  const box = page.getByRole('textbox', { name: 'Cell address' });
  for (const address of ["'O''Brien ! Q1'!1:13", "'O''Brien ! Q1'!H:I", "'O''Brien ! Q1'!B:3"]) {
    await box.fill(address);
    await box.press('Enter');
    await expect(page.locator('.os-toast')).toBeVisible();
    expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(before.selection);
    await expect(box).toHaveValue(address);
  }

  await box.fill("'O''Brien ! Q1'!$5 : $3");
  await box.press('Enter');
  await expect(box).toHaveValue('A3:H5');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual({
    sheetId: before.id,
    startRow: 2,
    endRow: 5,
    startColumn: 0,
    endColumn: 8,
  });
  await expect(page.getByRole('tab', { name: "O'Brien ! Q1", exact: true })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  await box.fill('$d : $b');
  await box.press('Enter');
  await expect(box).toHaveValue('B1:D12');
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual({
    sheetId: before.id,
    startRow: 0,
    endRow: 12,
    startColumn: 1,
    endColumn: 4,
  });
  await expect(page.getByRole('grid', { name: 'Spreadsheet', exact: true })).toBeFocused();
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(before.revision);
});
