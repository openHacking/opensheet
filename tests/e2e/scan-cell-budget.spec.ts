import { expect, test } from '@playwright/test';
import type { CellCursor, CellData, CellField } from '@opensheetjs/core';

const coreUrl = `/@fs${process.cwd()}/packages/core/src/index.ts`;

test('scans long text at the exact boundary and resumes complete rich records across reopen', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (coreUrl) => {
    const { createWorkbookFile, encodeFileCells, Workbook, openWorkbook } = await import(
      /* @vite-ignore */ coreUrl
    );
    const storage = { database: 'scan-output-budget', cacheBytes: 0 };
    const textAt = (row: number) => `${row.toString().padStart(2, '0')}${'🦊'.repeat(16383)}`;
    const note = 'n'.repeat(32768);
    const numberFormat = '0.00';
    const link = { target: 'https://example.com/cell', tooltip: 'Source' };
    const fields: CellField[] = [
      'input',
      'value',
      'display',
      'note',
      'link',
      'numberFormat',
      'style',
    ];
    const file = createWorkbookFile({ sheets: [{ name: 'Data', rows: 65, columns: 3 }] });
    file.styles.push({ numberFormat });
    file.sheets[0].blocks = [
      {
        row: 0,
        column: 0,
        data: encodeFileCells(
          [
            { rowId: 0, columnId: 0, input: { type: 'string', value: note } },
            ...Array.from({ length: 33 }, (_, rowId) => ({
              rowId,
              columnId: 1,
              input: { type: 'string', value: textAt(rowId) },
              note,
              link,
              styleId: 'rich',
            })),
          ],
          new Map([['rich', 0]]),
        ),
      },
      {
        row: 1,
        column: 0,
        data: encodeFileCells(
          [{ rowId: 64, columnId: 1, input: { type: 'number', value: 42 } }],
          new Map(),
        ),
      },
    ];
    let book = await new Workbook(file, storage).ready();
    const [sheet] = book.getSheets();
    const id = sheet.id;
    const range = sheet.range('B1:B65').bounds;
    try {
      const inputs = await book.scanCells(id, { range, limit: 2048 });
      const first = await book.scanCells(id, { range, limit: 2048, fields });
      const workbookId = book.id;
      await book.close();
      book = await openWorkbook(workbookId, storage);

      async function summarize(
        initial: { cells: CellData[]; cursor?: CellCursor; revision: number },
        scanFields: CellField[],
      ) {
        const batches = [];
        let batch = initial;
        for (let read = 0; read < 8; read++) {
          const rich = scanFields.includes('display');
          const good = batch.cells.every((cell: CellData) => {
            if (cell.column !== 1) return false;
            if (cell.row === 64) return cell.input?.type === 'number' && cell.input.value === 42;
            const text = textAt(cell.row);
            return (
              cell.input?.type === 'string' &&
              cell.input.value === text &&
              (!rich ||
                (cell.value === text &&
                  cell.display === text &&
                  cell.note === note &&
                  cell.link?.target === link.target &&
                  cell.link?.tooltip === link.tooltip &&
                  cell.numberFormat === numberFormat &&
                  cell.style?.numberFormat === numberFormat))
            );
          });
          batches.push({
            good,
            rows: batch.cells.map((cell) => cell.row),
            sameRevision: batch.revision === book.revision,
          });
          const cursor: CellCursor | undefined = batch.cursor;
          if (!cursor) return batches;
          batch = await book.scanCells(id, { cursor, limit: 2048, fields: scanFields });
        }
        throw new Error('Scan did not finish');
      }
      return { inputs: await summarize(inputs, ['input']), rich: await summarize(first, fields) };
    } finally {
      await book.deleteStorage();
    }
  }, coreUrl);
  const rows = Array.from({ length: 33 }, (_, row) => row);
  const batch = (rows: number[]) => ({ rows, good: true, sameRevision: true });
  expect(result.inputs).toEqual([batch(rows.slice(0, 32)), batch([32]), batch([64])]);
  expect(result.rich).toEqual([
    batch(rows.slice(0, 7)),
    batch(rows.slice(7, 14)),
    batch(rows.slice(14, 21)),
    batch(rows.slice(21, 28)),
    batch(rows.slice(28)),
    batch([64]),
  ]);
});
