import { BLOCK_ROWS, createWorkbook, type Workbook } from '@opensheetjs/core';
import { readCompactionStorage } from './compaction-storage.js';

export const lastRow = BLOCK_ROWS + 1;
export const filter = {
  mode: 'all',
  headerRows: 1,
  criteria: [{ column: 0, operator: 'gt', value: 5 }],
} as const;
export const formula = `Data!A2+Data!A${lastRow}`;

export async function seedAxisVisibility(database: string, worker: Worker) {
  const book = await createWorkbook(
    {
      sheets: [
        { name: 'Data', rows: lastRow, columns: 3 },
        { name: 'Summary', rows: 1, columns: 2 },
      ],
    },
    { database, workerFactory: () => worker },
  );
  await book.transaction({}, async (tx) => {
    const [data, summary] = tx.getSheets();
    await data.range('A1:A3').setValues([['Amount'], [12], [1]]);
    await data.range(`A${lastRow}`).setValues([[8]]);
    await data.setRowHeight(1, 55);
    await data.setColumnWidth(1, 144);
    await data.setRowHidden(1, true);
    await data.setRowHidden(lastRow - 1, true);
    await data.setColumnHidden(1, true);
    await data.setFilter({ ...filter, criteria: [...filter.criteria] });
    await summary.range('A1').setFormulas([[formula]]);
  });
  const seededStorage = await readCompactionStorage(database, book.id);
  await book
    .getSheets()[1]
    .range('B1')
    .setValues([['previous redo']]);
  if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
  return { book, seededStorage };
}

export function changeAxisVisibility(book: Workbook) {
  return book.transaction({}, async (tx) => {
    const [data] = tx.getSheets();
    await data.setAllRowsHidden(false);
    await data.setAllColumnsHidden(true);
  });
}

export async function readAxisVisibility(book: Workbook) {
  const [data, summary] = book.getSheets();
  const sheet = book.sheetData(data.id);
  return {
    rowHidden: sheet.rowOrder.flatMap((id, index) => (sheet.rows[id]?.hidden ? [index] : [])),
    columnHidden: sheet.columnOrder.flatMap((id, index) =>
      sheet.columns[id]?.hidden ? [index] : [],
    ),
    rowHeight: sheet.rows[sheet.rowOrder[1]]?.size,
    columnWidth: sheet.columns[sheet.columnOrder[1]]?.size,
    filter: sheet.filter,
    filteredRows: book.filteredRows(data.id),
    values: [await data.range('A1:A3').getValues(), await data.range(`A${lastRow}`).getValues()],
    formula: await summary.range('A1').getFormulas(),
    total: await summary.range('A1').getValues(),
  };
}
