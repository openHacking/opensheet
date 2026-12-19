import { BLOCK_COLUMNS, BLOCK_ROWS, createWorkbook, type Workbook } from '@opensheetjs/core';

export const insertAt = BLOCK_COLUMNS - 1;
export const columnCount = BLOCK_COLUMNS + 3;
const last = BLOCK_ROWS + 1;
export const firstReference = 'SUM(Data!$AE1:AG$1)';
export const lastReference = `Data!$AG$${last}`;
export const note = 'Original column at the insertion point';

export async function seedColumnInsertion(database: string, worker: Worker) {
  const book = await createWorkbook(
    {
      sheets: [
        { name: 'Data', rows: last, columns: columnCount },
        { name: 'Summary', rows: last, columns: 2 },
      ],
    },
    { database, workerFactory: () => worker },
  );
  await book.transaction({}, async (tx) => {
    const [data, summary] = tx.getSheets();
    await data.range('AE1:AH1').setValues([[10, 20, 30, 40]]);
    await data.range(`AE${last}:AH${last}`).setValues([[1, 2, 3, 4]]);
    await data.range('AI1').setFormulas([['SUM($AE1:AG$1)']]);
    await data.range(`AI${last}`).setFormulas([[`SUM($AE${last}:AG$${last})`]]);
    await data.range('AF1').setNote(note);
    await data.range('AF2:AG2').merge();
    await data.setColumnWidth(insertAt, 144);
    await data.setColumnHidden(insertAt + 1, true);
    await data.setFilter({
      mode: 'all',
      headerRows: 0,
      criteria: [{ column: insertAt + 1, operator: 'gt', value: 5 }],
    });
    await tx.setNamedRanges([
      {
        id: 'tracked',
        name: 'Tracked',
        scopeSheetId: null,
        target: { sheetId: data.id, range: data.range('AE1:AG1').bounds },
      },
    ]);
    await summary.range('A1:B1').setFormulas([[firstReference, 'SUM(Tracked)']]);
    await summary.range(`A${last}`).setFormulas([[lastReference]]);
  });
  await book
    .getSheets()[1]
    .range('B2')
    .setValues([[91]]);
  if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
  return book;
}

export function insertAndFillColumns(book: Workbook) {
  return book.transaction({}, async (tx) => {
    const [data] = tx.getSheets();
    await data.insertColumns(insertAt, 2);
    await data.range('AF1:AG1').setValues([[7, 11]]);
    await data.range(`AF${last}:AG${last}`).setValues([[13, 17]]);
  });
}

export async function readColumnInsertion(book: Workbook) {
  const [data, summary] = book.getSheets();
  const { columnOrder, nextColumnId, columns, merges, filter } = book.sheetData(data.id);
  const inserted = columnOrder.length > columnCount;
  const end = inserted ? 'AK' : 'AI';
  const localFormula = await data.range(`${end}1`).getFormulas();
  const localTail = await data.range(`${end}${last}`).getFormulas();
  return {
    columnOrder,
    nextColumnId,
    columns,
    merges,
    filter,
    hidden: book.filteredRows(data.id),
    names: await book.getNamedRanges(),
    first: (await data.range(`AE1:${end}1`).getValues())[0],
    last: (await data.range(`AE${last}:${end}${last}`).getValues())[0],
    note: await data.range(inserted ? 'AH1' : 'AF1').getNotes(),
    localFormula,
    localTail,
    summary: (await summary.range('A1:B1').getValues())[0],
    summaryFormulas: (await summary.range('A1:B1').getFormulas())[0],
    summaryTail: await summary.range(`A${last}`).getValues(),
    summaryTailFormula: await summary.range(`A${last}`).getFormulas(),
  };
}
