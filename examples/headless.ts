import { createWorkbook, openWorkbook, type WorkbookOptions } from '@opensheetjs/core';

// Run from a browser module. workerUrl points to the separately bundled engine Worker.
export async function runHeadlessExample(workerUrl: URL) {
  const database = 'opensheet-headless-example';
  const options: WorkbookOptions = {
    database,
    workerFactory: () => new Worker(workerUrl, { type: 'module' }),
  };
  const workbook = await createWorkbook(
    { sheets: [{ name: 'Revenue', rows: 4, columns: 2 }] },
    options,
  );
  const id = workbook.id;
  let revision: number;
  let total: number;
  try {
    const [sheet] = workbook.getSheets();
    await workbook.transaction({ label: 'Enter revenue' }, async (transaction) => {
      const revenue = transaction.getSheetById(sheet.id)!;
      await revenue.range('A1:B3').setValues([
        ['Month', 'Revenue'],
        ['Jan', 100],
        ['Feb', 200],
      ]);
      await revenue.range('B4').setFormulas([['SUM(B2:B3)']]);
    });
    revision = workbook.revision;
    const [[value]] = await sheet.range('B4').getValues();
    if (typeof value !== 'number') throw new Error('Expected a numeric revenue total');
    total = value;
  } finally {
    await workbook.close();
  }

  const reopened = await openWorkbook(id, options);
  try {
    const [sheet] = reopened.getSheets();
    const [[reopenedTotal]] = await sheet.range('B4').getValues();
    return {
      id,
      database,
      revision,
      total,
      reopenedRevision: reopened.revision,
      reopenedTotal,
      writable: !reopened.isReadOnly,
    };
  } finally {
    await reopened.close();
  }
}
