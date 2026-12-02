import { describe, expect, it, vi } from 'vitest';
import { createWorkbook, openWorkbook, key } from '@opensheetjs/core';
import { compareSortValues } from '../packages/core/src/sort-values.js';
import { createSnapshot } from '../packages/core/src/model.js';
import { reduceCommand } from '../packages/core/src/commands.js';
import { Engine, type Progress } from '../packages/core/src/engine.js';
import { Database, encodedBytes, request } from '../packages/core/src/storage.js';

describe('revision-bound formula sorting', () => {
  it('sorts mixed-direction keys with calculated secondary values and stable ties across runs', async () => {
    let book = await createWorkbook({ sheets: [{ name: 'Data', rows: 600 }] });
    try {
      const sheet = book.getSheets()[0];
      const rows = Array.from({ length: 600 }, (_, i) => [i % 3, i % 7, i]);
      await sheet.range('A1:C600').setValues(rows);
      await sheet.range('D1:D600').setFormulas(rows.map((_, i) => [`B${i + 1}*2`]));
      const ids = [...book.sheetData(sheet.id).rowOrder];
      await sheet.sort('A1:D600', [
        { column: 0, direction: 'asc' },
        { column: 3, direction: 'desc' },
      ]);
      const expected = rows
        .map((row) => [...row, row[1] * 2])
        .sort((a, b) => a[0] - b[0] || b[3] - a[3] || a[2] - b[2]);
      expect(await sheet.range('A1:D600').getValues()).toEqual(expected);
      expect(book.sheetData(sheet.id).rowOrder).toEqual(ids);
      await book.undo();
      expect(await sheet.range('A1:C600').getValues()).toEqual(rows);
      await book.redo();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, { cacheBytes: 0 });
      expect(await book.getSheets()[0].range('A1:D600').getValues()).toEqual(expected);
    } finally {
      await book.close();
    }
  }, 30000);

  it('merges large rows through the bounded fallback without losing wide payloads', async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Wide', rows: 17, columns: 512 }] });
    try {
      const sheet = book.getSheets()[0];
      const payload = 'x'.repeat(8192);
      await sheet
        .range({ startRow: 0, endRow: 1, startColumn: 0, endColumn: 201 })
        .setValues([[2, ...Array(200).fill(payload)]]);
      await sheet
        .range({ startRow: 16, endRow: 17, startColumn: 0, endColumn: 201 })
        .setValues([[1, ...Array(200).fill(payload + 'y')]]);
      await sheet.sort({ startRow: 0, endRow: 17, startColumn: 0, endColumn: 512 }, 0);
      expect(await sheet.range('A1:B3').getValues()).toEqual([
        [1, payload + 'y'],
        [2, payload],
        [null, null],
      ]);
      await book.undo();
      expect(await sheet.range('A17:B17').getValues()).toEqual([[1, payload + 'y']]);
    } finally {
      await book.close();
    }
  }, 30000);

  it('splits runs by serialized working size before the row count is reached', async () => {
    const rows = 256;
    const snapshot = createSnapshot({
      sheets: [
        { name: 'Data', rows, columns: 4 },
        { name: 'Rates', rows: 2, columns: 2 },
      ],
    });
    const [sheet, rates] = snapshot.sheets;
    rates.cells['0:0'] = { rowId: 0, columnId: 0, input: { type: 'number', value: 1 } };
    const text = 'x'.repeat(12000);
    for (let row = 0; row < rows; row++) {
      sheet.cells[key(row, 0)] = {
        rowId: row,
        columnId: 0,
        input: { type: 'formula', expression: `${row + 1}*Rates!$A$1` },
      };
      for (let column = 1; column < 4; column++)
        sheet.cells[key(row, column)] = {
          rowId: row,
          columnId: column,
          input: { type: 'string', value: `${text}${row}/${column}` },
        };
    }
    const db = await Database.open(`wide-sort-runs-${crypto.randomUUID()}`);
    const engine = new Engine(db, snapshot.workbookId, 0);
    try {
      await engine.open(snapshot);
      const stages: Array<{ rows: number; bytes: number }> = [];
      const write = db.write.bind(db);
      vi.spyOn(db, 'write').mockImplementation(async (...args) => {
        const [store, records] = args;
        if (store === 'scratch' && String(records[0]?.[0]).includes('/sort/0/')) {
          stages.push({
            rows: records.length,
            bytes: encodedBytes(records.map(([, row]) => row)) * 4,
          });
        }
        await write(...args);
      });
      await engine.execute([
        {
          type: 'core.cells.set',
          payload: {
            sheetId: rates.id,
            cells: [{ row: 0, column: 0, input: { type: 'number', value: -1 } }],
          },
        },
        {
          type: 'core.sheet.sort',
          payload: {
            sheetId: sheet.id,
            range: { startRow: 0, endRow: rows, startColumn: 0, endColumn: 4 },
            column: 0,
            direction: 'asc',
          },
        },
      ]);
      const budget = 32 * 1024 * 1024;
      expect(stages.length).toBeGreaterThan(1);
      expect(stages.reduce((sum, run) => sum + run.rows, 0)).toBe(rows);
      expect(stages.reduce((sum, run) => sum + run.bytes, 0)).toBeGreaterThan(budget);
      expect(stages.every(({ bytes }) => bytes <= budget)).toBe(true);
      // Keys and payloads meet across the run boundary without moving physical row IDs.
      const cells = await engine.read(
        sheet.id,
        { startRow: 0, endRow: rows, startColumn: 0, endColumn: 1 },
        true,
      );
      expect(Object.values(cells.calculated)).toEqual(
        Array.from({ length: rows }, (_, row) => row - rows),
      );
      expect(engine.view().snapshot.sheets[0].rowOrder).toEqual(sheet.rowOrder);
      for (const row of [0, 63, 64, 127, rows - 1])
        expect((await engine.cell(sheet.id, row, 3))?.input).toEqual({
          type: 'string',
          value: `${text}${rows - row - 1}/3`,
        });
      expect(
        await db.hasAny(
          'scratch',
          IDBKeyRange.bound(snapshot.workbookId, `${snapshot.workbookId}/\uffff`),
        ),
      ).toBe(false);
      await engine.history(false);
      expect((await engine.cell(sheet.id, 0, 3))?.input).toEqual({
        type: 'string',
        value: `${text}0/3`,
      });
      expect((await engine.cell(rates.id, 0, 0))?.input).toEqual({ type: 'number', value: 1 });
    } finally {
      engine.close();
    }
  }, 30000);

  it('buffers output pages across inserted row identities without touching columns outside the range', async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Data', rows: 140, columns: 5 }] });
    try {
      const sheet = book.getSheets()[0];
      const original = Array.from({ length: 140 }, (_, i) => [
        i,
        i,
        i % 7,
        (i % 7) * 2,
        `keep-${i}`,
      ]);
      await sheet.range('A1:E140').setValues(original);
      await sheet.range('D1:D140').setFormulas(original.map((_, i) => [`C${i + 1}*2`]));
      await sheet.insertRows(33);
      await sheet.range('A34:E34').setValues([[999, 999, 2, 4, 'inserted']]);
      await sheet.range('D34').setFormulas([['C34*2']]);
      original.splice(33, 0, [999, 999, 2, 4, 'inserted']);
      const ids = [...book.sheetData(sheet.id).rowOrder];
      const middle = original
        .slice(1)
        .map((row) => row.slice(1, 4))
        .sort((a, b) => Number(b[1]) - Number(a[1]) || Number(a[0]) - Number(b[0]));
      await sheet.sort('B2:D141', [
        { column: 2, direction: 'desc' },
        { column: 1, direction: 'asc' },
      ]);
      const expected = original.map((row, i) =>
        i === 0 ? row : [row[0], ...middle[i - 1], row[4]],
      );
      expect(await sheet.range('A1:E141').getValues()).toEqual(expected);
      expect(book.sheetData(sheet.id).rowOrder).toEqual(ids);
      await book.undo();
      expect(await sheet.range('A1:E141').getValues()).toEqual(original);
    } finally {
      await book.close();
    }
  });

  it('releases buffered output rows when an adjacent large page needs the budget', async () => {
    const rows = 130;
    const snapshot = createSnapshot({ sheets: [{ name: 'Wide page', rows, columns: 32 }] });
    const sheet = snapshot.sheets[0];
    const longText = 'x'.repeat(32768);
    const lastKey = 'sort-key'.repeat(2048);
    for (let row = 0; row < rows; row++)
      sheet.cells[key(row, 0)] = {
        rowId: row,
        columnId: 0,
        input:
          row === rows - 1
            ? { type: 'string', value: lastKey }
            : { type: 'number', value: rows - row - 1 },
      };
    for (let index = 0; index < 204; index++) {
      const rowId = Math.floor(index / 31);
      const columnId = 1 + (index % 31);
      sheet.cells[key(rowId, columnId)] = {
        rowId,
        columnId,
        input: { type: 'string', value: longText },
      };
    }
    const db = await Database.open(`sort-output-budget-${crypto.randomUUID()}`);
    const engine = new Engine(db, snapshot.workbookId);
    try {
      await engine.open(snapshot);
      const batches = vi.spyOn(db, 'readScratchBatch');
      const scalar = vi.spyOn(db, 'get');
      await engine.execute([
        {
          type: 'core.sheet.sort',
          payload: {
            sheetId: sheet.id,
            range: { startRow: 0, endRow: rows, startColumn: 0, endColumn: 1 },
            column: 0,
            direction: 'asc',
          },
        },
      ]);
      expect(batches.mock.calls.length).toBeGreaterThan(1);
      expect(batches.mock.calls.every(([ids]) => ids.length > 1 && ids.length <= 64)).toBe(true);
      expect(
        scalar.mock.calls.some(
          ([store, id]) => store === 'scratch' && String(id).endsWith('/00000001'),
        ),
      ).toBe(true);
      for (let row = 0; row < rows; row++)
        expect((await engine.cell(sheet.id, row, 0))?.input).toEqual(
          row === rows - 1
            ? { type: 'string', value: lastKey }
            : { type: 'number', value: row + 1 },
        );
      expect((await engine.cell(sheet.id, 0, 1))?.input).toEqual({
        type: 'string',
        value: longText,
      });
      await engine.history(false);
      expect((await engine.cell(sheet.id, 0, 0))?.input).toEqual({
        type: 'number',
        value: rows - 1,
      });
    } finally {
      engine.close();
    }
  }, 30000);

  it('reports measured sort phases and detaches progress listeners', async () => {
    const book = await createWorkbook();
    try {
      const sheet = book.getSheets()[0];
      await sheet.range('A1:A3').setValues([[3], [1], [2]]);
      await sheet.range('A2').setFormulas([['1']]);
      const events: Progress[] = [];
      const stop = book.onProgress((progress) => events.push(progress));
      await sheet.sort('A1:A3', 0);
      expect(events.map((event) => event.phase)).toEqual([
        'sort-runs',
        'sort-merge',
        'sort-output',
      ]);
      expect(
        events.every((event) => Number.isFinite(event.elapsedMs) && event.elapsedMs! >= 0),
      ).toBe(true);
      expect(events[0].sortKeyCalculation?.count).toBe(1);
      expect(events[0].sortKeyCalculation?.elapsedMs).toBeGreaterThanOrEqual(0);
      expect(events[0].sortKeyCalculation?.elapsedMs).toBeLessThanOrEqual(events[0].elapsedMs!);
      expect(events.slice(1).every((event) => event.sortKeyCalculation === undefined)).toBe(true);
      stop();
      await sheet.sort('A1:A3', 0, 'desc');
      expect(events).toHaveLength(3);
    } finally {
      await book.close();
    }
  });

  it('includes hidden rows while retaining row visibility and rejects merged ranges atomically', async () => {
    const book = await createWorkbook();
    try {
      const sheet = book.getSheets()[0];
      await sheet.range('A1:B3').setValues([
        [2, 1],
        [1, 2],
        [1, 1],
      ]);
      await sheet.setRowHidden(1, true);
      await sheet.sort('A1:B3', [
        { column: 0, direction: 'asc' },
        { column: 1, direction: 'asc' },
      ]);
      expect(await sheet.range('A1:B3').getValues()).toEqual([
        [1, 1],
        [1, 2],
        [2, 1],
      ]);
      const rowId = book.sheetData(sheet.id).rowOrder[1];
      expect(book.sheetData(sheet.id).rows[rowId].hidden).toBe(true);
      await sheet.range('B1').setValues([[null]]);
      await sheet.range('A1:B1').merge();
      const revision = book.revision;
      await expect(sheet.sort('A1:B3', [{ column: 0, direction: 'asc' }])).rejects.toMatchObject({
        code: 'INVALID_RANGE',
      });
      expect(book.revision).toBe(revision);
    } finally {
      await book.close();
    }
  });

  it('rejects invalid or ambiguous keys without publishing a revision', async () => {
    const book = await createWorkbook();
    try {
      const sheet = book.getSheets()[0];
      await sheet.range('A1:B2').setValues([
        [2, 1],
        [1, 2],
      ]);
      const revision = book.revision;
      for (const payload of [
        { keys: [] },
        {
          keys: [
            { column: 0, direction: 'asc' },
            { column: 0, direction: 'desc' },
          ],
        },
        { keys: [{ column: 2, direction: 'asc' }] },
        { keys: [{ column: 0, direction: 'sideways' }] },
        { keys: [{ column: 0, direction: 'asc' }], column: 0, direction: 'asc' },
      ]) {
        await expect(
          book.execute({
            type: 'core.sheet.sort',
            payload: {
              sheetId: sheet.id,
              range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 },
              ...payload,
            },
          }),
        ).rejects.toThrow();
        expect(book.revision).toBe(revision);
        expect(await sheet.range('A1:B2').getValues()).toEqual([
          [2, 1],
          [1, 2],
        ]);
      }
    } finally {
      await book.close();
    }
  });

  it('applies multi-key priority in the materialized reducer', () => {
    const snapshot = createSnapshot();
    const sheet = snapshot.sheets[0];
    for (const [row, values] of [
      [2, 1],
      [1, 1],
      [1, 3],
      [1, 3],
    ].entries())
      for (const [column, value] of [...values, row].entries())
        sheet.cells[key(row, column)] = {
          rowId: row,
          columnId: column,
          input: { type: 'number', value },
        };
    reduceCommand(snapshot, {
      type: 'core.sheet.sort',
      payload: {
        sheetId: sheet.id,
        range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 3 },
        keys: [
          { column: 0, direction: 'asc' },
          { column: 1, direction: 'desc' },
        ],
      },
    });
    expect([0, 1, 2, 3].map((row) => sheet.cells[key(row, 2)].input)).toEqual(
      [2, 3, 1, 0].map((value) => ({ type: 'number', value })),
    );
  });

  it('freezes pre-sort keys even when absolute references recalculate differently after movement', async () => {
    const book = await createWorkbook();
    try {
      const sheet = book.getSheets()[0];
      await sheet.range('A1:A3').setValues([[3], [1], [2]]);
      await sheet.range('B1:B3').setFormulas([['$A$1'], ['$A$2'], ['$A$3']]);
      await sheet.sort('A1:B3', 1);
      expect(await sheet.range('A1:B3').getValues()).toEqual([
        [1, 2],
        [2, 3],
        [3, 1],
      ]);
    } finally {
      await book.close();
    }
  });
  it('keeps signed zero with its row through sort scratch, undo and redo', async () => {
    const book = await createWorkbook();
    try {
      const [sheet] = book.getSheets();
      const range = sheet.range('A1:B3');
      await range.setValues([
        [-0, -0],
        [0, 0],
        [-1, 2],
      ]);
      await sheet.sort('A1:B3', 0);
      const sorted = [
        [-1, 2],
        [-0, -0],
        [0, 0],
      ];
      expect(await range.getValues()).toEqual(sorted);
      await book.undo();
      expect(await range.getValues()).toEqual([
        [-0, -0],
        [0, 0],
        [-1, 2],
      ]);
      await book.redo();
      expect(await range.getValues()).toEqual(sorted);
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });
  it('aborts rather than sorting exhausted calculation budgets as ordinary errors', async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Data', rows: 200 }] });
    try {
      const sheet = book.getSheets()[0];
      await sheet
        .range('B1:B140')
        .setFormulas(Array.from({ length: 140 }, (_, i) => [i === 139 ? '1' : `B${i + 2}`]));
      await sheet.range('A1').setFormulas([['B1']]);
      await sheet.range('A2').setValues([[0]]);
      const revision = book.revision;
      await expect(sheet.sort('A1:A2', 0)).rejects.toMatchObject({ code: 'LIMIT_EXCEEDED' });
      expect(book.revision).toBe(revision);
      expect(await sheet.range('A2').getValues()).toEqual([[0]]);
    } finally {
      await book.close();
    }
  });
  it('uses staged cross-sheet inputs and preserves formula movement/history/identities', async () => {
    let book = await createWorkbook({ sheets: [{ name: 'Data' }, { name: 'Other' }] });
    try {
      const [data, other] = book.getSheets();
      await data.range('A1:B3').setValues([
        ['three', 3],
        ['one', 1],
        ['two', 3],
      ]);
      await other.range('A1').setValues([[1]]);
      await data
        .range('C1:C3')
        .setFormulas([['B1*Other!$A$1'], ['B2*Other!$A$1'], ['B3*Other!$A$1']]);
      const ids = [...book.sheetData(data.id).rowOrder];
      const revision = book.revision;
      await book.transaction({}, async (tx) => {
        await tx
          .getSheets()[1]
          .range('A1')
          .setValues([[-1]]);
        await tx.getSheets()[0].sort('A1:C3', 0, 'desc');
        await tx.getSheets()[0].sort('A1:C3', 2);
      });
      const sorted = [
        ['two', 3, -3],
        ['three', 3, -3],
        ['one', 1, -1],
      ];
      expect(await data.range('A1:C3').getValues()).toEqual(sorted);
      expect(book.sheetData(data.id).rowOrder).toEqual(ids);
      await expect(
        book.execute({
          protocolVersion: 1,
          commandId: 'stale-sort',
          workbookId: book.id,
          baseRevision: revision,
          type: 'core.sheet.sort',
          payload: {
            sheetId: data.id,
            range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 3 },
            column: 2,
            direction: 'asc',
          },
        }),
      ).rejects.toMatchObject({ code: 'REVISION_CONFLICT' });
      expect(book.revision).toBe(revision + 1);
      expect(await data.range('A1:C3').getValues()).toEqual(sorted);
      await book.undo();
      expect(await data.range('A1:A3').getValues()).toEqual([['three'], ['one'], ['two']]);
      expect(await other.range('A1').getValues()).toEqual([[1]]);
      await book.redo();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, { cacheBytes: 0 });
      expect(await book.getSheets()[0].range('A1:C3').getValues()).toEqual(sorted);
    } finally {
      await book.close();
    }
  });

  it('defines a transitive mixed-type order with blanks always last', () => {
    const values = [
      -2,
      2,
      10,
      '',
      '10',
      'a',
      'A',
      false,
      true,
      { error: '#DIV/0!' },
      { error: '#REF!' },
      null,
    ];
    for (const direction of ['asc', 'desc'] as const) {
      for (const a of values)
        for (const b of values)
          for (const c of values) {
            const ab = compareSortValues(a, b, direction),
              bc = compareSortValues(b, c, direction);
            if (ab <= 0 && bc <= 0)
              expect(compareSortValues(a, c, direction)).toBeLessThanOrEqual(0);
          }
      expect([...values].sort((a, b) => compareSortValues(a, b, direction)).at(-1)).toBeNull();
    }
  });

  it('sorts formula errors and equal keys in the materialized reducer', () => {
    const snapshot = createSnapshot();
    const sheet = snapshot.sheets[0];
    for (const [row, expression] of ['2', '1/0', '1+1', '1'].entries())
      sheet.cells[key(row, 0)] = {
        rowId: row,
        columnId: 0,
        input: { type: 'formula', expression },
      };
    reduceCommand(snapshot, {
      type: 'core.sheet.sort',
      payload: {
        sheetId: sheet.id,
        range: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 1 },
        column: 0,
        direction: 'asc',
      },
    });
    expect([0, 1, 2, 3].map((row) => sheet.cells[key(row, 0)].input)).toEqual(
      ['1', '2', '(1+1)', '(1/0)'].map((expression) => ({ type: 'formula', expression })),
    );
    expect(sheet.cells[key(4, 0)]).toBeUndefined();
  });

  it.each(['scratch', 'merge-read', 'merge', 'records'] as const)(
    'cancels %s staging without publishing rows or retaining scratch records',
    async (phase) => {
      const snapshot = createSnapshot({ sheets: [{ name: 'Data', rows: 300, columns: 2 }] });
      const sheet = snapshot.sheets[0];
      for (let row = 0; row < 300; row++)
        sheet.cells[key(row, 0)] = {
          rowId: row,
          columnId: 0,
          input: { type: 'formula', expression: String(300 - row) },
        };
      const db = await Database.open(`sort-cancel-${crypto.randomUUID()}`);
      const engine = new Engine(db, snapshot.workbookId);
      await engine.open(snapshot);
      const readBatch = db.readScratchBatch.bind(db);
      const readSpy = vi.spyOn(db, 'readScratchBatch').mockImplementation(async (...args) => {
        const batch = await readBatch(...args);
        if (phase === 'merge-read') engine.cancel();
        return batch;
      });
      const write = db.write.bind(db);
      const spy = vi.spyOn(db, 'write').mockImplementation(async (...args) => {
        await write(...args);
        if (
          args[1].length &&
          (phase === 'merge'
            ? args[0] === 'scratch' && String(args[1][0][0]).includes('/sort/1/')
            : args[0] === phase)
        )
          engine.cancel();
      });
      try {
        await expect(
          engine.execute([
            {
              type: 'core.sheet.sort',
              payload: {
                sheetId: sheet.id,
                range: { startRow: 0, endRow: 300, startColumn: 0, endColumn: 1 },
                column: 0,
                direction: 'asc',
              },
            },
          ]),
        ).rejects.toMatchObject({ code: 'ABORTED' });
        expect(engine.view().snapshot.revision).toBe(0);
        engine.begin();
        expect((await engine.cell(sheet.id, 0, 0))?.input).toEqual({
          type: 'formula',
          expression: '300',
        });
        const scratch = [];
        for await (const records of db.scan(
          'scratch',
          IDBKeyRange.bound(`${snapshot.workbookId}/`, `${snapshot.workbookId}/\uffff`),
        ))
          scratch.push(...records);
        expect(scratch).toEqual([]);
      } finally {
        spy.mockRestore();
        readSpy.mockRestore();
        engine.close();
      }
    },
  );

  it.each([
    [0, -1],
    [0, 0],
    [1, -1],
    [1, 0],
  ])(
    'keeps sort scratch within the storage budget at pass %i and boundary offset %i',
    async (pass, offset) => {
      const rows = 300;
      const snapshot = createSnapshot({ sheets: [{ name: 'Data', rows, columns: 2 }] });
      const sheet = snapshot.sheets[0];
      for (let row = 0; row < rows; row++)
        sheet.cells[key(row, 0)] = {
          rowId: row,
          columnId: 0,
          input: { type: 'formula', expression: String(rows - row) },
        };
      const sort = {
        type: 'core.sheet.sort',
        payload: {
          sheetId: sheet.id,
          range: { startRow: 0, endRow: rows, startColumn: 0, endColumn: 1 },
          column: 0,
          direction: 'asc',
        },
      };
      const range = IDBKeyRange.bound(`${snapshot.workbookId}/`, `${snapshot.workbookId}/\uffff`);
      const readRaw = (db: Database, store: string) =>
        request<Uint8Array[]>(db.db.transaction(store).objectStore(store).getAll(range));
      async function setup(budget: number) {
        const name = `sort-budget-${crypto.randomUUID()}`;
        const db = await Database.open(name);
        const engine = new Engine(db, snapshot.workbookId);
        try {
          await engine.open(snapshot, budget);
          for (const value of [1, 2])
            await engine.execute([
              {
                type: 'core.cells.set',
                payload: {
                  sheetId: sheet.id,
                  cells: [{ row: 0, column: 1, input: { type: 'number', value } }],
                },
              },
            ]);
          await engine.history(false);
          return { name, db, engine };
        } catch (error) {
          await engine.close();
          throw error;
        }
      }
      function observeScratch(db: Database) {
        const write = db.write.bind(db);
        const writes: Array<{ key: string; bytes: number }> = [];
        vi.spyOn(db, 'write').mockImplementation(async (...args) => {
          await write(...args);
          if (args[0] === 'scratch' && args[1].length) {
            const bytes = (await readRaw(db, 'scratch')).reduce(
              (total, record) => total + record.byteLength,
              0,
            );
            writes.push({ key: String(args[1][0][0]), bytes });
          }
        });
        return writes;
      }
      const calibrationBudget = 1_000_000;
      const control = await setup(calibrationBudget);
      let budget: number;
      let scratchBytes: number;
      try {
        const before = control.engine.view().bytes;
        const writes = observeScratch(control.db);
        await control.engine.execute([sort]);
        const target = writes.find(({ key }) => key.includes(`/sort/${pass}/`));
        expect(target).toBeDefined();
        scratchBytes = target!.bytes;
        const threshold = before + scratchBytes + offset;
        // The encoded head contains the decimal budget, whose width can change on setup.
        budget = threshold + String(threshold).length - String(calibrationBudget).length;
      } finally {
        await control.engine.close();
      }

      const limited = await setup(budget);
      try {
        const stores = ['records', 'sizes', 'scratch'];
        const capture = async () => ({
          head: await request(
            limited.db.db.transaction('heads').objectStore('heads').get(snapshot.workbookId),
          ),
          values: await Promise.all(stores.map((store) => readRaw(limited.db, store))),
        });
        const before = limited.engine.view();
        expect(before.bytes + scratchBytes + offset).toBe(budget);
        expect(before.canUndo && before.canRedo).toBe(true);
        const stored = await capture();
        const writes = observeScratch(limited.db);
        await expect(limited.engine.execute([sort])).rejects.toMatchObject({
          code: 'STORAGE_BUDGET',
          message:
            pass === 0
              ? 'Sort staging exceeds the storage budget'
              : 'Sort merge exceeds the storage budget',
        });
        expect(writes.length).toBe((pass === 0 ? 0 : 2) + (offset === 0 ? 1 : 0));
        expect(writes.every(({ bytes }) => before.bytes + bytes <= budget)).toBe(true);
        if (offset === 0) expect(before.bytes + writes.at(-1)!.bytes).toBe(budget);
        expect(await capture()).toEqual(stored);
        expect(limited.engine.view()).toEqual(before);
      } finally {
        await limited.engine.close();
      }

      const reopened = new Engine(await Database.open(limited.name), snapshot.workbookId);
      try {
        const view = await reopened.open();
        expect(view.canUndo && view.canRedo).toBe(true);
        for (let row = 0; row < rows; row++)
          expect((await reopened.cell(sheet.id, row, 0))?.input).toEqual({
            type: 'formula',
            expression: String(rows - row),
          });
        await reopened.history(true);
        expect((await reopened.cell(sheet.id, 0, 1))?.input).toEqual({ type: 'number', value: 2 });
      } finally {
        await reopened.close();
      }
    },
  );
});
