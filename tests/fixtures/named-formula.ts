import { AsyncCalculation } from '../../packages/core/src/async-calculation.js';
import { FormulaCalculation } from '../../packages/core/src/calculation.js';
import { createSheet } from '../../packages/core/src/model.js';
import {
  createNamedRangeBinder,
  type NamedRange,
} from '../../packages/core/src/named-range-model.js';
import { key, type CellInput } from '../../packages/core/src/types.js';

export function namedFormulaFixture() {
  const source = createSheet('Sources', 6, 4);
  const local = createSheet("Local's View", 6, 4);
  const sheets = [source, local];
  const geometry = sheets.map(({ id, name, rowOrder, columnOrder }) => ({
    id,
    name,
    rows: rowOrder.length,
    columns: columnOrder.length,
  }));
  const target = (
    sheetId: string,
    startRow: number,
    startColumn: number,
    rows = 1,
    columns = 1,
  ) => ({
    sheetId,
    range: { startRow, startColumn, endRow: startRow + rows, endColumn: startColumn + columns },
  });
  const names: NamedRange[] = [
    { id: 'sales', name: 'Sales', scopeSheetId: null, target: target(source.id, 0, 0, 2) },
    { id: 'local', name: 'sales', scopeSheetId: local.id, target: target(local.id, 0, 0) },
    { id: 'net', name: 'Net', scopeSheetId: null, target: target(source.id, 0, 1) },
    { id: 'loop', name: 'Loop', scopeSheetId: null, target: target(source.id, 2, 0) },
    { id: 'broken', name: 'Net', scopeSheetId: local.id, target: null },
  ];
  const bind = createNamedRangeBinder(names, geometry);
  const put = (sheet: typeof source, row: number, column: number, input: CellInput) => {
    const rowId = sheet.rowOrder[row],
      columnId = sheet.columnOrder[column];
    sheet.cells[key(rowId, columnId)] = { rowId, columnId, input };
  };
  const number = (value: number): CellInput => ({ type: 'number', value });
  const formula = (expression: string): CellInput => ({ type: 'formula', expression });
  put(source, 0, 0, number(3));
  put(source, 1, 0, number(6));
  put(source, 0, 1, number(10));
  put(source, 1, 1, number(20));
  put(source, 2, 0, formula('Loop'));
  put(local, 0, 0, number(11));
  const cases = [
    [source, 0, 2, 'SUM(Sales)', 9],
    [source, 1, 2, 'SUMIF(Sales,">4",Net)', 20],
    [source, 2, 2, 'INDEX(Sales,2)', 6],
    [source, 3, 2, 'Sales+1', { error: '#VALUE!' }],
    [source, 4, 2, "'local''s view'!Sales+1", 12],
    [source, 5, 2, 'Sources!Sales', { error: '#NAME?' }],
    [local, 0, 2, 'sales+1', 12],
    [local, 1, 2, 'SUMIF(Net,">0")', { error: '#REF!' }],
    [local, 2, 2, 'SUM(Gone)', { error: '#NAME?' }],
    [local, 3, 2, 'IF(FALSE,Missing,Sales)', 11],
    [local, 4, 2, 'Missing!Sales', { error: '#REF!' }],
    [local, 5, 2, 'Loop', { error: '#CYCLE!' }],
  ] as const;
  for (const [sheet, row, column, expression] of cases)
    put(sheet, row, column, formula(expression));
  const readSheet = (id: string) => sheets.find((sheet) => sheet.id === id)!;
  const find = (name: string) =>
    sheets.find((sheet) => sheet.name.toLowerCase() === name.toLowerCase())?.id;
  const sync = new FormulaCalculation(readSheet, find, '1900', bind);
  const async = new AsyncCalculation(
    async (id, row, column) => {
      const sheet = readSheet(id);
      return sheet.cells[key(sheet.rowOrder[row], sheet.columnOrder[column])];
    },
    find,
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
    bind,
  );
  const updateProjectedValue = () => {
    put(source, 1, 1, number(45));
    async.invalidate([
      { sheetId: source.id, startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 },
    ]);
    sync.clear();
  };
  const updateLocalValue = () => {
    put(local, 0, 0, number(40));
    async.invalidate([{ sheetId: local.id, startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }]);
    sync.clear();
  };
  return { cases, source, local, sync, async, updateProjectedValue, updateLocalValue };
}
