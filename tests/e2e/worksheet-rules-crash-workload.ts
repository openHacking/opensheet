import { BLOCK_ROWS, createWorkbook, type Workbook } from '@opensheetjs/core';

export const lastRow = BLOCK_ROWS + 1;
const firstCell = 'A1';
export const lastCell = `A${lastRow}`;
export const totalFormula = `Data!${firstCell}+Data!${lastCell}`;
const range = { startRow: 0, endRow: lastRow, startColumn: 0, endColumn: 1 };
export const originalValidation = {
  id: 'minimum',
  range,
  rule: { kind: 'number', operator: 'gte', first: 0, allowBlank: true, policy: 'reject' },
} as const;
export const updatedValidation = {
  ...originalValidation,
  rule: { ...originalValidation.rule, first: 25 },
} as const;
export const originalFormat = {
  id: 'amount-style',
  range,
  condition: { kind: 'number', operator: 'lte', first: 15 },
  style: { color: '#aa0000' },
  stopIfTrue: false,
} as const;
export const updatedFormat = {
  ...originalFormat,
  condition: { kind: 'formula', expression: 'Summary!$A$1>=70' },
  style: { color: '#007700', bold: true },
} as const;

export async function seedWorksheetRules(database: string, worker: Worker) {
  const book = await createWorkbook(
    {
      sheets: [
        { name: 'Data', rows: lastRow, columns: 1 },
        { name: 'Summary', rows: 1, columns: 2 },
      ],
    },
    { database, workerFactory: () => worker },
  );
  await book.transaction({}, async (tx) => {
    const [data, summary] = tx.getSheets();
    await data.range(firstCell).setValues([[10]]);
    await data.range(firstCell).setStyle({ italic: true });
    await data.range(lastCell).setValues([[20]]);
    await summary.range('A1').setFormulas([[totalFormula]]);
    await data.setValidationRules([originalValidation]);
    await data.setConditionalFormats([originalFormat]);
  });
  await book
    .getSheets()[1]
    .range('B1')
    .setValues([['previous redo']]);
  if (!(await book.undo()) || !book.canRedo) throw new Error('Missing previous redo branch');
  return book;
}

export function updateWorksheetRules(book: Workbook) {
  return book.transaction({}, async (tx) => {
    const [data] = tx.getSheets();
    await data.range(firstCell).setValues([[30]]);
    await data.range(lastCell).setValues([[40]]);
    await data.setValidationRules([updatedValidation]);
    await data.setConditionalFormats([updatedFormat]);
  });
}

export async function readWorksheetRules(book: Workbook) {
  const [data, summary] = book.getSheets();
  return {
    values: await data.range(`A1:${lastCell}`).getValues(),
    validation: await data.getValidationRules(),
    formats: await data.getConditionalFormats(),
    styles: [
      ...(await data.getConditionalStyles(firstCell)),
      ...(await data.getConditionalStyles(lastCell)),
    ],
    total: await summary.range('A1:B1').getValues(),
    formula: await summary.range('A1').getFormulas(),
  };
}
