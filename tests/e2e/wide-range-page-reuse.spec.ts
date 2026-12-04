import { expect, test } from '@playwright/test';

test('wide range reads reuse pages across rows with the Worker page cache disabled', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async (moduleUrl) => {
    const {
      BLOCK_ROWS,
      BLOCK_COLUMNS,
      createWorkbookFile,
      Workbook,
      openWorkbook,
    }: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ moduleUrl);
    const rows = BLOCK_ROWS * 2;
    const columns = BLOCK_COLUMNS * 2;
    const database = 'wide-range-reads-' + crypto.randomUUID();
    const file = createWorkbookFile({ sheets: [{ name: 'Wide', rows, columns }] });
    const original = await new Workbook(file, { database, cacheBytes: 0 }).ready();
    const source = original.getSheets()[0];
    const range = { startRow: 0, endRow: rows, startColumn: 0, endColumn: columns };
    const expected = Array.from({ length: rows }, (_, row) =>
      Array.from({ length: columns }, (_, column) =>
        row < BLOCK_ROWS || column < BLOCK_COLUMNS ? row * columns + column + 1 : null,
      ),
    );
    await source.range(range).setValues(expected);
    const id = original.id;
    await original.close();
    const timings: import('@opensheetjs/core').OperationTiming[] = [];
    const book = await openWorkbook(id, {
      database,
      cacheBytes: 0,
      onOperationTiming: (timing) => {
        if (timing.method === 'read') timings.push(timing);
      },
    });
    try {
      const sheet = book.getSheets()[0];
      const target = sheet.range(range);
      const before = book.revision;
      for (let pass = 0; pass < 2; pass++) {
        const values = await target.getValues();
        for (let row = 0; row < rows; row++)
          for (let column = 0; column < columns; column++)
            if (values[row][column] !== expected[row][column])
              throw new Error(`Unexpected value at ${row},${column} on pass ${pass}`);
      }
      const after = book.revision;
      const firstRows = { ...range, endRow: 3 };
      // The first physical page exceeds the temporary budget even in encoded form.
      const largeValues = Array.from({ length: firstRows.endRow }, (_, row) =>
        Array.from({ length: columns }, (_, column) =>
          row === 0 && column < BLOCK_COLUMNS ? `${column}:` + 'x'.repeat(20_000) : row + column,
        ),
      );
      const largeRange = sheet.range(firstRows);
      await largeRange.setValues(largeValues);
      const revised = await largeRange.getValues();
      return {
        timings: timings.map(({ read }) => read),
        before,
        after,
        edited: book.revision,
        revisedValuesMatch: JSON.stringify(revised) === JSON.stringify(largeValues),
      };
    } finally {
      await book.close();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.timings).toHaveLength(3);
  for (const timing of result.timings.slice(0, 2)) {
    expect(timing).toMatchObject({ cacheMisses: 3, cacheHits: 0, absentPages: 1 });
  }
  expect(result.timings[2]).toMatchObject({ cacheMisses: 4, cacheHits: 0, absentPages: 0 });
  expect(result.after).toBe(result.before);
  expect(result.edited).toBe(result.after + 1);
  expect(result.revisedValuesMatch).toBe(true);
});
