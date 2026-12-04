import { expect, test } from '@playwright/test';

test('both formula editors complete scoped names without submitting the draft', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [origin] = book.getSheets();
    const remote = await book.addSheet("O'Brien", { rows: 5, columns: 5 });
    await origin.range('A1:A3').setValues([[11], [17], [23]]);
    const target = (address: string) => ({
      sheetId: origin.id,
      range: origin.range(address).bounds,
    });
    await book.setNamedRanges([
      { id: 'target-global', name: 'TARGETRATE', scopeSheetId: null, target: target('A1') },
      { id: 'target-local', name: 'TargetRate', scopeSheetId: origin.id, target: target('A2') },
      { id: 'longer-local', name: 'TargetRateLong', scopeSheetId: origin.id, target: target('A3') },
      { id: 'target-remote', name: 'TargetRemote', scopeSheetId: remote.id, target: target('A3') },
      { id: 'missing-global', name: 'TargetBroken', scopeSheetId: null, target: target('A1') },
      { id: 'missing-local', name: 'TargetBroken', scopeSheetId: origin.id, target: null },
    ]);
    app.selection.set({ sheetId: origin.id, ...origin.range('D4').bounds });
    return book.revision;
  });
  const revision = () => page.evaluate(() => window.opensheet.getWorkbook().revision);
  const bar = page.getByRole('combobox', { name: 'Formula bar', exact: true });
  await bar.fill('=SUM(Tar)');
  await bar.press('ArrowLeft');
  const options = page.getByRole('listbox', { name: 'Formula suggestions' }).getByRole('option');
  await expect(options).toHaveText(['TargetRate', 'TargetRateLong']);
  await bar.press('Enter');
  await expect(bar).toHaveValue('=SUM(TargetRate)');
  expect(await revision()).toBe(before);
  await bar.press('Enter');
  await expect.poll(revision).toBe(before + 1);
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('D4').getValues(),
    ),
  ).toEqual([[17]]);

  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('D5').bounds });
  });
  await page.getByRole('grid', { name: 'Spreadsheet', exact: true }).press('F2');
  const cell = page.getByRole('textbox', { name: 'Edit cell', exact: true });
  await cell.fill("='O''Brien'!Tar");
  await expect(options).toHaveText(['TargetRemote']);
  await cell.press('Tab');
  await expect(cell).toHaveValue("='O''Brien'!TargetRemote");
  expect(await revision()).toBe(before + 1);
  await cell.press('Enter');
  await expect.poll(revision).toBe(before + 2);
  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('D6').bounds });
  });
  await bar.fill('=TargetRate');
  await expect(options).toHaveCount(0);
  await bar.press('Enter');
  await expect.poll(revision).toBe(before + 3);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    await app.open(app.getWorkbook().id);
    const [sheet] = app.getWorkbook().getSheets();
    return {
      values: await sheet.range('D4:D6').getValues(),
      source: await sheet.range('A1:A3').getValues(),
    };
  });
  expect(result).toEqual({ values: [[17], [23], [17]], source: [[11], [17], [23]] });
});

test('delayed names cannot replace suggestions for a newer revision or appear inside quotes', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    const target = { sheetId: sheet.id, range: sheet.range('B2').bounds };
    await book.setNamedRanges([{ id: 'old', name: 'TargetOld', scopeSheetId: null, target }]);
    const read = book.getNamedRanges.bind(book);
    book.getNamedRanges = async () => {
      book.getNamedRanges = read;
      const result = await read();
      document.body.dataset.namedCompletion = 'pending';
      await new Promise<void>((resolve) =>
        document.addEventListener('release-names', () => resolve(), { once: true }),
      );
      document.body.dataset.namedCompletion = 'returned';
      return result;
    };
  });
  const bar = page.getByRole('combobox', { name: 'Formula bar', exact: true });
  const options = page.getByRole('listbox', { name: 'Formula suggestions' }).getByRole('option');
  await bar.fill('=Tar');
  await expect(page.locator('body')).toHaveAttribute('data-named-completion', 'pending');
  await bar.fill('="Tar');
  await expect(options).toHaveCount(0);
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    const target = { sheetId: sheet.id, range: sheet.range('C3').bounds };
    await book.setNamedRanges([{ id: 'new', name: 'TargetNew', scopeSheetId: null, target }]);
  });
  await bar.fill('=Tar');
  await expect(options).toHaveText(['TargetNew']);
  await page.evaluate(() => document.dispatchEvent(new Event('release-names')));
  await expect(page.locator('body')).toHaveAttribute('data-named-completion', 'returned');
  await expect(options).toHaveText(['TargetNew']);
  await bar.press('Escape');
  await expect(bar).toHaveValue('=Tar');
  await expect(options).toHaveCount(0);
  await bar.fill('="Tar');
  await expect(options).toHaveCount(0);
});
