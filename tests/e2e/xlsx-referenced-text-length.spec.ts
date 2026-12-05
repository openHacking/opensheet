import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';

for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
  test(`round-trips referenced text length validation from ${fixture}`, async ({
    page,
  }, testInfo) => {
    const source = readFileSync(
      new URL(
        `../../benchmarks/xlsx-referenced-text-length-2026-12-05/${fixture}`,
        import.meta.url,
      ),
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
        'Text length validation with cell references imported as formulas',
      );
      if (expectLoss)
        await expect(review).toContainText('Some data validation rules are not imported');
      else await expect(review).not.toContainText('Some data validation rules are not imported');
      await review.getByRole('button', { name: 'Import converted workbook' }).click();
      await page.waitForFunction((id) => window.opensheet.getWorkbook().id !== id, previous);
      await expect(page.getByRole('tab', { name: 'Labels', exact: true })).toBeVisible();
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
          await attempt('A2', '👋🏽abc'),
          await attempt('C3', 12),
          await attempt('E2', 'Z'),
          await attempt('H1', 3.5),
          await attempt('H1', Number.MAX_SAFE_INTEGER + 1),
          await attempt('J1', true),
          await attempt('H3', 2),
          await attempt('D2', 'long'),
        ];
        return {
          failures,
          unchanged: book.revision === revision,
          rules: (await sheet.getValidationRules()).length,
          numericInput: await sheet.range('A6').getValues(),
        };
      });
    const rejected = {
      failures: [
        'VALIDATION_REJECTED',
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
      numericInput: [[123]],
    };

    await importWorkbook(source, true);
    expect(await exercise()).toEqual(rejected);
    const history = await page.evaluate(async () => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      const state = async () => [
        (await sheet.range('A2').getValues())[0][0],
        (await sheet.range('H1').getValues())[0][0],
      ];
      await book.transaction({}, async (transaction) => {
        const [target] = transaction.getSheets();
        await target.range('H1').setValues([[3]]);
        await target.range('A2').setValues([['😀xy']]);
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
          (await reopened.range('H1').getValues())[0][0],
        ],
      };
    });
    expect(history).toEqual({
      edited: ['😀xy', 3],
      undo: true,
      undone: ['😀abc', 4],
      redo: true,
      reopened: ['😀xy', 3],
    });
    await page.locator('#export-xlsx').click();
    await expect(review).toContainText('Referenced text length validation retains cell references');
    const download = page.waitForEvent('download');
    await review.getByRole('button', { name: 'Download converted XLSX' }).click();
    const exported = testInfo.outputPath('referenced-text-length.xlsx');
    await (await download).saveAs(exported);
    await importWorkbook(readFileSync(exported), false);
    await page.reload();
    await expect(page.getByRole('tab', { name: 'Labels', exact: true })).toBeVisible();
    expect(await exercise()).toEqual(rejected);
  });
}
