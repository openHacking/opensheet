import { BLOCK_ROWS, createWorkbook, type PrintSettings, type Workbook } from '@opensheetjs/core';

const lastRow = BLOCK_ROWS + 1;
const inputAddresses = ['A1', `A${lastRow}`];
export const totalFormula = `Data!A1+Data!A${lastRow}`;
export const initialLayout: PrintSettings = {
  range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 },
  orientation: 'portrait',
  blackAndWhite: false,
};
export const reportLayout: PrintSettings = {
  range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 },
  orientation: 'landscape',
  repeatRows: [0, 1],
  rowBreaks: [2],
  margins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75 },
  blackAndWhite: true,
};

export async function seedSheetLayout(database: string, worker: Worker) {
  const book = await createWorkbook(
    {
      sheets: [
        { name: 'Data', rows: lastRow, columns: 1 },
        { name: 'Report', rows: 4, columns: 2 },
        { name: 'Archive', rows: 1, columns: 1 },
      ],
    },
    { database, workerFactory: () => worker },
  );
  await book.transaction({}, async (tx) => {
    const [data, report, archive] = tx.getSheets();
    await data.range(inputAddresses[0]).setValues([[5]]);
    await data.range(inputAddresses[1]).setValues([[7]]);
    await report.range('A1').setValues([['Total']]);
    await report.range('A2').setFormulas([[totalFormula]]);
    await report.setPrintSettings(initialLayout);
    await report.setHidden(true);
    await archive.range('A1').setValues([[99]]);
    await archive.setHidden('veryHidden');
  });
  await book
    .getSheetByName('Report')!
    .range('B2')
    .setValues([['previous redo']]);
  if (!(await book.undo()) || !book.canRedo) throw new Error('Missing redo branch');
  return book;
}

export function publishReport(book: Workbook) {
  return book.transaction({}, async (tx) => {
    const data = tx.getSheetByName('Data')!;
    const report = tx.getSheetByName('Report')!;
    await data.range(inputAddresses[0]).setValues([[20]]);
    await data.range(inputAddresses[1]).setValues([[30]]);
    await report.setHidden(false);
    await data.setHidden(true);
    await tx.moveSheet(report.id, 0);
    await report.setPrintSettings(reportLayout);
  });
}

export async function readSheetLayout(book: Workbook) {
  const data = book.getSheetByName('Data')!;
  const report = book.getSheetByName('Report')!;
  const archive = book.getSheetByName('Archive')!;
  return {
    tabs: book.getSheets().map((sheet) => ({
      id: sheet.id,
      name: sheet.name,
      visibility: sheet.getVisibility(),
    })),
    data: await Promise.all(inputAddresses.map((address) => data.range(address).getValues())),
    report: await report.range('A1:B2').getValues(),
    formula: await report.range('A2').getFormulas(),
    printSettings: report.getPrintSettings(),
    archive: await archive.range('A1').getValues(),
  };
}
