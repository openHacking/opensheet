import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`round-trips referenced time validation from ${fixture}`, async ({ page }, testInfo) => {
    const source = readFileSync(
      new URL(`../../benchmarks/xlsx-referenced-time-2026-12-05/${fixture}`, import.meta.url),
    );
    await page.goto('/#budget');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const review = page.getByRole('dialog', { name: 'Compatibility report' });
    const importWorkbook = async (buffer: Buffer, expectLoss: boolean) => {
      const previous = await page.evaluate(() => window.opensheet.getWorkbook().id);
      await page.locator('#file').setInputFiles({
        name: fixture,
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        buffer,
      });
      await expect(review).toContainText(
        'Time validation with cell references imported as formulas',
      );
      if (expectLoss)
        await expect(review).toContainText('Some data validation rules are not imported');
      else await expect(review).not.toContainText('Some data validation rules are not imported');
      await review.getByRole('button', { name: 'Import converted workbook' }).click();
      await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, previous);
      await expect(page.getByRole('tab', { name: 'Schedule', exact: true })).toBeVisible();
    };
    const exercise = () =>
      page.evaluate(async () => {
        const book = window.opensheet.getWorkbook();
        const [sheet] = book.getSheets();
        const revision = book.revision;
        const attempt = (address: string, value: number | boolean | string) =>
          sheet
            .range(address)
            .setValues([[value]])
            .then(
              () => 'accepted',
              (error: { code: string }) => error.code,
            );
        const failures = [
          await attempt('A2', 1.25),
          await attempt('C3', '12:00'),
          await attempt('E2', -0.125),
          await attempt('I1', 1.25),
          await attempt('J1', true),
          await attempt('H3', 0.875),
          await attempt('D2', 1.5),
        ];
        return {
          failures,
          unchanged: book.revision === revision,
          rules: (await sheet.getValidationRules()).length,
          elapsed: await sheet.range('A6').getValues(),
        };
      });
    const rejected = {
      failures: [
        'VALIDATION_REJECTED',
        'VALIDATION_REJECTED',
        'VALIDATION_REJECTED',
        'VALIDATION_REJECTED',
        'VALIDATION_REJECTED',
        'VALIDATION_WARNING',
        'VALIDATION_WARNING',
      ],
      unchanged: true,
      rules: 4,
      elapsed: [[1.25]],
    };

    await importWorkbook(source, true);
    expect(await exercise()).toEqual(rejected);
    const history = await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      const state = async () => [
        (await sheet.range('A2').getValues())[0][0],
        (await sheet.range('I1').getValues())[0][0],
      ];
      await book.transaction({}, async (transaction) => {
        const [target] = transaction.getSheets();
        await target.range('I1').setValues([[0.5]]);
        await target.range('A2').setValues([[0.5]]);
      });
      const edited = await state();
      const undo = await book.undo();
      const undone = await state();
      const redo = await book.redo();
      await app.open(book.id);
      const [reopened] = app.getWorkbook().getSheets();
      return {
        edited,
        undo,
        undone,
        redo,
        reopened: [
          (await reopened.range('A2').getValues())[0][0],
          (await reopened.range('I1').getValues())[0][0],
        ],
      };
    });
    expect(history).toEqual({
      edited: [0.5, 0.5],
      undo: true,
      undone: [0.625, 0.75],
      redo: true,
      reopened: [0.5, 0.5],
    });
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Referenced time validation retains cell references');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const exported = testInfo.outputPath('referenced-time.xlsx');
    await (await download).saveAs(exported);
    await importWorkbook(readFileSync(exported), false);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Schedule', exact: true })).toBeVisible();
    expect(await exercise()).toEqual(rejected);
  });
}
