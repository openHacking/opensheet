import { expect, test } from '@playwright/test';

test('repeated cross-sheet ranges stay current with a small formula cache', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (moduleUrl) => {
    const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ moduleUrl);
    const options = { cacheBytes: 8192 };
    let book = await createWorkbook(
      { sheets: ['Source', 'Output'].map((name) => ({ name, rows: 4, columns: 1 })) },
      options,
    );
    try {
      const [source, output] = book.getSheets();
      await source.range('A1:A3').setValues([[2], [3], [7]]);
      const repeated = Array<string>(128).fill('Source!A1:A2').join(',');
      await output.range('A1').setFormulas([[`SUM(${repeated},Source!A2:A3)`]]);
      const value = async () => (await book.getSheets()[1].range('A1').getValues())[0][0];
      const values = [await value(), await value()];
      await source.range('A3').setValues([[8]]);
      values.push(await value());
      await source.range('A1').setValues([[3]]);
      values.push(await value());
      const undo = await book.undo();
      values.push(await value());
      const redo = await book.redo();
      values.push(await value());
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, options);
      values.push(await value());
      return { values, undo, redo };
    } finally {
      await book.deleteStorage();
      book.dispose();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result).toEqual({ values: [650, 650, 651, 779, 651, 779, 779], undo: true, redo: true });
});

for (const cacheBytes of [0, 4 * 1024 * 1024]) {
  test(`overlapping formulas preserve results and history with cache ${cacheBytes}`, async ({
    page,
  }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async ({ moduleUrl, cacheBytes }) => {
        const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ moduleUrl);
        let book = await createWorkbook(
          {
            sheets: [
              { name: 'Source', rows: 512, columns: 2 },
              { name: 'Output', rows: 512, columns: 2 },
            ],
          },
          { cacheBytes },
        );
        try {
          const [source, output] = book.getSheets();
          await source.range('A1:A32').setValues(Array.from({ length: 32 }, () => [1]));
          await output
            .range('A1:A512')
            .setFormulas(Array.from({ length: 512 }, (_, i) => [`SUM(Source!$A$1:$A$32)+${i}`]));
          const verify = async (expectedSource: number) => {
            const values = await book.getSheets()[1].range('A1:A512').getValues();
            for (let i = 0; i < values.length; i++)
              if (values[i][0] !== expectedSource + 31 + i)
                throw new Error(`Wrong result at ${i}: ${JSON.stringify(values[i])}`);
            return values.length;
          };
          const counts = [await verify(1)];
          await source.range('A1').setValues([[2]]);
          counts.push(await verify(2));
          const undo = await book.undo();
          counts.push(await verify(1));
          const redo = await book.redo();
          counts.push(await verify(2));
          const id = book.id;
          await book.close();
          book = await openWorkbook(id, { cacheBytes });
          counts.push(await verify(2));
          return { counts, undo, redo };
        } finally {
          await book.deleteStorage();
          book.dispose();
        }
      },
      { moduleUrl: `/@fs${process.cwd()}/packages/core/src/index.ts`, cacheBytes },
    );
    expect(result).toEqual({ counts: [512, 512, 512, 512, 512], undo: true, redo: true });
  });
}
