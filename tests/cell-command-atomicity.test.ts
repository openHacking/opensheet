import { expect, it } from 'vitest';
import { createSnapshot } from '../packages/core/src/model.js';
import { reduceCommand, validateCommand } from '../packages/core/src/commands.js';

it('scopes snapshot replacement by visible axes and calculated filters', () => {
  const snapshot = createSnapshot({ sheets: [{ name: 'Filter', rows: 4, columns: 2 }] });
  const [sheet] = snapshot.sheets;
  sheet.rows[2] = { size: 0 };
  sheet.filter = {
    mode: 'all',
    headerRows: 0,
    criteria: [{ column: 1, operator: 'eq', value: 1 }],
  };
  for (let row = 0; row < 4; row++) {
    sheet.cells[`${row}:0`] = { rowId: row, columnId: 0, input: { type: 'string', value: 'a' } };
    sheet.cells[`${row}:1`] = {
      rowId: row,
      columnId: 1,
      input: { type: 'formula', expression: row === 1 ? '1-1' : '1' },
    };
  }
  reduceCommand(snapshot, {
    type: 'core.cells.replace',
    payload: { sheetId: sheet.id, query: 'a', replacement: 'b', visibleOnly: true },
  });
  expect(Array.from({ length: 4 }, (_, row) => sheet.cells[`${row}:0`].input)).toEqual(
    ['b', 'a', 'a', 'b'].map((value) => ({ type: 'string', value })),
  );
});

it('fixes workbook replacement visibility before editing cross-sheet filter inputs', () => {
  const snapshot = createSnapshot({
    sheets: [
      { name: 'Source', rows: 1, columns: 1 },
      { name: 'Report', rows: 2, columns: 2 },
      { name: 'Hidden', rows: 1, columns: 1 },
    ],
  });
  const [source, report, hidden] = snapshot.sheets;
  const text = { type: 'string' as const, value: 'old' };
  source.cells['0:0'] = { rowId: 0, columnId: 0, input: text };
  hidden.hidden = true;
  hidden.cells['0:0'] = { rowId: 0, columnId: 0, input: text };
  report.filter = {
    mode: 'all',
    headerRows: 0,
    criteria: [{ column: 1, operator: 'eq', value: 1 }],
  };
  for (let row = 0; row < 2; row++) {
    report.cells[`${row}:0`] = { rowId: row, columnId: 0, input: text };
    report.cells[`${row}:1`] = {
      rowId: row,
      columnId: 1,
      input: { type: 'formula', expression: `IF(Source!A1="old",${1 - row},${row})` },
    };
  }
  const payload = {
    sheetId: source.id,
    scope: 'visibleWorksheets',
    visibleOnly: true,
    query: 'old',
    replacement: 'new',
  };
  expect(() =>
    validateCommand({
      type: 'core.cells.replace',
      payload: { ...payload, range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 } },
    }),
  ).toThrow('Invalid core.cells.replace payload');
  reduceCommand(snapshot, validateCommand({ type: 'core.cells.replace', payload }));
  expect(
    [source.cells['0:0'], report.cells['0:0'], report.cells['1:0'], hidden.cells['0:0']].map(
      ({ input }) => input,
    ),
  ).toEqual(['new', 'new', 'old', 'old'].map((value) => ({ type: 'string', value })));
});

it.each(['paste', 'replace'])('%s leaves the snapshot intact on a late error', (kind) => {
  const snapshot = createSnapshot({ sheets: [{ name: 'Sheet', rows: 2, columns: 3 }] });
  const sheet = snapshot.sheets[0];
  sheet.cells['0:1'] = { rowId: 0, columnId: 1, input: { type: 'string', value: 'a' } };
  sheet.cells['0:2'] = {
    rowId: 0,
    columnId: 2,
    input: { type: 'string', value: kind === 'replace' ? 'a'.repeat(32768) : 'protected' },
  };
  const command =
    kind === 'paste'
      ? {
          type: 'core.cells.paste',
          payload: {
            sheetId: sheet.id,
            cells: [
              { row: 0, column: 0, input: { type: 'string', value: 'changed' } },
              { row: 5, column: 0, input: { type: 'blank' } },
            ],
          },
        }
      : {
          type: 'core.cells.replace',
          payload: { sheetId: sheet.id, query: 'a', replacement: 'aa' },
        };
  const before = structuredClone(snapshot);
  expect(() => reduceCommand(snapshot, command)).toThrow();
  expect(snapshot).toEqual(before);
});

it('rejects a later merged paste destination before creating cells or styles', () => {
  const snapshot = createSnapshot({ sheets: [{ name: 'Sheet', rows: 2, columns: 3 }] });
  const sheet = snapshot.sheets[0];
  sheet.merges.push({ startRow: 0, endRow: 1, startColumn: 1, endColumn: 3 });
  const before = structuredClone(snapshot);
  expect(() =>
    reduceCommand(snapshot, {
      type: 'core.cells.paste',
      payload: {
        sheetId: sheet.id,
        cells: [
          { row: 0, column: 0, style: { bold: true } },
          { row: 0, column: 2, input: { type: 'blank' } },
        ],
      },
    }),
  ).toThrow();
  expect(snapshot).toEqual(before);
});
