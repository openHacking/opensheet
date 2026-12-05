import { expect, it, vi } from 'vitest';
import { AsyncCalculation } from '../packages/core/src/async-calculation.js';
import { ReferenceIndex } from '../packages/core/src/reference-index.js';
import { OpenSheetError } from '../packages/core/src/types.js';

it('shares one sheet lookup across both a range and scalar reference in a formula', async () => {
  const find = vi.fn((name: string) => (name === 'Source' ? 'source' : undefined));
  const calculation = new AsyncCalculation(
    async (sheet, row, column) => ({
      rowId: row,
      columnId: column,
      input:
        sheet === 'source'
          ? { type: 'number', value: row * 2 + column + 1 }
          : { type: 'formula', expression: 'SUM(Source!B32:A1,Source!A1)' },
    }),
    find,
    0,
  );
  expect(await calculation.value('output', 0, 0)).toBe(2081);
  expect(find.mock.calls).toEqual([['Source']]);
});

it('refreshes read-session sheet mappings after removing or reusing a name', async () => {
  const names = new Map([['Source', 'first']]);
  const find = vi.fn((name: string) => names.get(name));
  const calculation = new AsyncCalculation(
    async (sheet, row, column) => ({
      rowId: row,
      columnId: column,
      input:
        sheet === 'output'
          ? { type: 'formula', expression: `SUM(Source!A1:A2)+${row}` }
          : { type: 'number', value: sheet === 'first' ? 3 : 7 },
    }),
    find,
  );
  const read = calculation.readSession();
  expect(await read('output', 0, 0)).toBe(6);
  expect(await read('output', 1, 0)).toBe(7);
  expect(find).toHaveBeenCalledTimes(1);
  names.delete('Source');
  calculation.clear();
  expect(await read('output', 0, 0)).toEqual({ error: '#REF!' });
  expect(await read('output', 1, 0)).toEqual({ error: '#REF!' });
  expect(find).toHaveBeenCalledTimes(2);
  names.set('Source', 'second');
  calculation.clear();
  expect(await read('output', 0, 0)).toBe(14);
  expect(await read('output', 1, 0)).toBe(15);
  expect(find).toHaveBeenCalledTimes(3);
  calculation.invalidate([
    { sheetId: 'second', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
  ]);
  expect(await read('output', 0, 0)).toBe(14);
  expect(find).toHaveBeenCalledTimes(4);
});

it('bounds unresolved sheet names in a read-session lookup cache', async () => {
  const find = vi.fn((_name: string) => undefined);
  const calculation = new AsyncCalculation(
    async (_sheet, row, column) => ({
      rowId: row,
      columnId: column,
      input: { type: 'formula', expression: `Sheet${row + 1}!A1` },
    }),
    find,
    0,
  );
  const read = calculation.readSession();
  for (let row = 0; row < 40; row++)
    expect(await read('output', row, 0)).toEqual({ error: '#REF!' });
  expect(find).toHaveBeenCalledTimes(40);
  expect(await read('output', 0, 0)).toEqual({ error: '#REF!' });
  expect(find).toHaveBeenCalledTimes(40);
  expect(await read('output', 39, 0)).toEqual({ error: '#REF!' });
  expect(find).toHaveBeenCalledTimes(41);
});

it('queries each invalidated formula once in an overlapping cross-sheet dependency graph', async () => {
  const source = [2, 3, 11];
  const expressions = new Map([
    ['left:0', 'Source!A1+Source!A2'],
    ['right:0', 'Source!A1*2'],
    ['result:0', 'Left!A1+Right!A1'],
    ['result:1', 'Source!A3'],
  ]);
  const read = vi.fn(async (sheet: string, row: number, column: number) => ({
    rowId: row,
    columnId: column,
    input:
      sheet === 'source'
        ? ({ type: 'number', value: source[row] } as const)
        : ({ type: 'formula', expression: expressions.get(`${sheet}:${column}`)! } as const),
  }));
  const calculation = new AsyncCalculation(read, (name) => name.toLowerCase());
  const output = () => calculation.value('result', 0, 0);
  const unaffected = () => calculation.value('result', 0, 1);
  expect(await output()).toBe(9);
  expect(await unaffected()).toBe(11);
  const query = vi.spyOn(ReferenceIndex.prototype, 'query');
  try {
    source[0] = 5;
    source[1] = 8;
    calculation.invalidate([
      { sheetId: 'source', startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 },
      { sheetId: 'source', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
    ]);
    expect(query.mock.calls.map(([sheetId]) => sheetId).sort()).toEqual([
      'left',
      'result',
      'right',
      'source',
      'source',
    ]);
  } finally {
    query.mockRestore();
  }
  read.mockClear();
  expect(await unaffected()).toBe(11);
  expect(read).not.toHaveBeenCalled();
  expect(await output()).toBe(23);
});

it('drops the entire formula cache without traversing dependents and keeps pending results out', async () => {
  let source = 2;
  let held!: () => void;
  let release!: () => void;
  const pending = new Promise<void>((resolve) => {
    held = resolve;
  });
  const resume = new Promise<void>((resolve) => {
    release = resolve;
  });
  const calculation = new AsyncCalculation(
    async (_sheet, rowId, columnId) => {
      const value = source;
      if (columnId === 2 && value === 2) {
        held();
        await resume;
      }
      return {
        rowId,
        columnId,
        input:
          columnId === 0
            ? { type: 'number', value }
            : {
                type: 'formula',
                expression: columnId === 1 ? 'A1+1' : `${value}+10`,
              },
      };
    },
    () => undefined,
  );
  const read = calculation.readSession();
  expect(await read('s', 0, 1)).toBe(3);
  expect(calculation.cacheBytes).toBeGreaterThan(0);
  const old = read('s', 0, 2);
  await pending;
  const query = vi.spyOn(ReferenceIndex.prototype, 'query');
  try {
    source = 4;
    calculation.clear();
    expect(calculation.cacheBytes).toBe(0);
    expect(query).not.toHaveBeenCalled();
  } finally {
    query.mockRestore();
    release();
  }
  expect(await old).toBe(12);
  expect(calculation.cacheBytes).toBe(0);
  expect(await read('s', 0, 2)).toBe(14);
  expect(await read('s', 0, 1)).toBe(5);
  source = 8;
  calculation.invalidate([{ sheetId: 's', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }]);
  expect(await read('s', 0, 1)).toBe(9);
});

it('caches repeated cross-sheet ranges once and preserves distinct invalidation targets', async () => {
  const source = [2, 3, 7, 0];
  const other = [5, 6];
  const repeated = Array.from({ length: 128 }, (_, index) =>
    index % 2 ? 'Source!$A$1:$A$2' : 'Source!A2:A1',
  );
  const expression = `SUM(${repeated.join(',')},Source!A2:A3,Other!A1:A2)`;
  const read = vi.fn(async (sheet: string, row: number, column: number) => ({
    rowId: row,
    columnId: column,
    input:
      sheet === 'output'
        ? ({ type: 'formula', expression } as const)
        : ({ type: 'number', value: (sheet === 'source' ? source : other)[row] } as const),
  }));
  const calculation = new AsyncCalculation(read, (name) => name.toLowerCase(), 1024);
  const value = () => calculation.value('output', 0, 0);
  const invalidate = (sheetId: string, row: number) =>
    calculation.invalidate([
      { sheetId, startRow: row, endRow: row + 1, startColumn: 0, endColumn: 1 },
    ]);

  expect(await value()).toBe(661);
  expect(calculation.cacheBytes).toBeGreaterThan(0);
  expect(calculation.cacheBytes).toBeLessThanOrEqual(calculation.cacheBudget);

  read.mockClear();
  source[3] = 9;
  invalidate('source', 3);
  expect(await value()).toBe(661);
  expect(read).not.toHaveBeenCalled();

  source[2] = 8;
  invalidate('source', 2);
  expect(await value()).toBe(662);
  other[0] = 9;
  invalidate('other', 0);
  expect(await value()).toBe(666);
  source[0] = 3;
  invalidate('source', 0);
  expect(await value()).toBe(794);
});

it('reuses overlapping scalar reads only while a read session remains current', async () => {
  let sourceReads = 0;
  let source = 1;
  const calculation = new AsyncCalculation(
    async (sheet, row, column) => {
      if (sheet === 'source') {
        sourceReads++;
        return { rowId: row, columnId: column, input: { type: 'number', value: source } };
      }
      return {
        rowId: row,
        columnId: column,
        input: { type: 'formula', expression: `SUM(Source!$A$1:$A$32)+${row}` },
      };
    },
    (name) => (name === 'Source' ? 'source' : undefined),
  );
  const read = calculation.readSession();
  for (let row = 0; row < 128; row++) expect(await read('formula', row, 0)).toBe(32 + row);
  expect(sourceReads).toBe(32);
  source = 2;
  calculation.invalidate([
    { sheetId: 'source', startRow: 0, endRow: 32, startColumn: 0, endColumn: 1 },
  ]);
  for (let row = 0; row < 128; row++) expect(await read('formula', row, 0)).toBe(64 + row);
  expect(sourceReads).toBe(64);
});

it('checks cancellation during an aggregate made entirely of scalar memo hits', async () => {
  const expression = `SUM(${Array(33).fill('Source!A1:A32').join(',')})`;
  let sourceReads = 0;
  const calculation = new AsyncCalculation(
    async (sheet, row, column) => {
      if (sheet === 'source') {
        sourceReads++;
        return { rowId: row, columnId: column, input: { type: 'number', value: 1 } };
      }
      return { rowId: row, columnId: column, input: { type: 'formula', expression } };
    },
    (name) => (name === 'Source' ? 'source' : undefined),
  );
  let cancelled = true;
  const checkpoint = vi.fn(() => {
    if (cancelled) throw new OpenSheetError('ABORTED', 'Cancelled at reference yield');
  });
  const read = calculation.readSession(0, checkpoint);
  for (let row = 0; row < 32; row++) expect(await read('source', row, 0)).toBe(1);

  await expect(read('output', 0, 0)).rejects.toMatchObject({ code: 'ABORTED' });
  expect(checkpoint).toHaveBeenCalledTimes(1);
  expect(sourceReads).toBe(32);

  cancelled = false;
  expect(await read('output', 0, 0)).toBe(1056);
  expect(checkpoint).toHaveBeenCalledTimes(2);
  expect(sourceReads).toBe(32);
});

it.each([0, 4 * 1024 * 1024])(
  'does not retain stale scalar results when invalidation races an in-flight read with budget %i',
  async (budget) => {
    let release!: () => void;
    let started!: () => void;
    const paused = new Promise<void>((resolve) => {
      started = resolve;
    });
    const resume = new Promise<void>((resolve) => {
      release = resolve;
    });
    let reads = 0;
    const calculation = new AsyncCalculation(
      async () => {
        const value = ++reads;
        if (value === 1) {
          started();
          await resume;
        }
        return { rowId: 0, columnId: 0, input: { type: 'number', value } };
      },
      () => undefined,
      budget,
    );
    const read = calculation.readSession(16 * 1024);
    const first = read('s', 0, 0);
    await paused;
    calculation.invalidate([
      { sheetId: 's', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
    ]);
    release();
    expect(await first).toBe(1);
    expect(await read('s', 0, 0)).toBe(2);
    expect(await read('s', 0, 0)).toBe(2);
    expect(reads).toBe(2);
  },
);

it('does not memoize scalar references when the calculation cache budget is zero', async () => {
  let reads = 0;
  const calculation = new AsyncCalculation(
    async () => ({ rowId: 0, columnId: 0, input: { type: 'number', value: ++reads } }),
    () => undefined,
    0,
  );
  const read = calculation.readSession();
  expect(await read('s', 0, 0)).toBe(1);
  expect(await read('s', 0, 0)).toBe(2);
});

it('reuses bounded read scratch across uncached formulas and invalidates on edits', async () => {
  let reads = 0;
  let source = 1;
  const calculation = new AsyncCalculation(
    async (sheet, row, column) => {
      if (sheet === 'source') {
        reads++;
        return { rowId: row, columnId: column, input: { type: 'number', value: source } };
      }
      return {
        rowId: row,
        columnId: column,
        input: { type: 'formula', expression: `SUM(Source!$A$1:$A$32)+${row}` },
      };
    },
    (name) => (name === 'Source' ? 'source' : undefined),
    0,
  );
  const read = calculation.readSession(16 * 1024);
  for (let row = 0; row < 128; row++) expect(await read('formula', row, 0)).toBe(32 + row);
  expect(reads).toBe(32);
  expect(calculation.cacheBytes).toBe(0);
  source = 2;
  calculation.invalidate([
    { sheetId: 'source', startRow: 0, endRow: 32, startColumn: 0, endColumn: 1 },
  ]);
  for (let row = 0; row < 128; row++) expect(await read('formula', row, 0)).toBe(64 + row);
  expect(reads).toBe(64);
  expect(calculation.cacheBytes).toBe(0);
  expect(() => calculation.readSession(65537)).toThrow();
});

it('bounds the read-session scalar memo and skips values larger than its budget', async () => {
  let reads = 0;
  const calculation = new AsyncCalculation(
    async (_sheet, row, column) => {
      reads++;
      return {
        rowId: row,
        columnId: column,
        input:
          row === 999
            ? { type: 'string', value: 'x'.repeat(32768) }
            : { type: 'number', value: row },
      };
    },
    () => undefined,
  );
  const read = calculation.readSession();
  for (let row = 0; row < 300; row++) expect(await read('s', row, 0)).toBe(row);
  expect(reads).toBe(300);
  expect(await read('s', 0, 0)).toBe(0);
  expect(reads).toBe(301);
  expect(await read('s', 999, 0)).toHaveLength(32768);
  expect(await read('s', 999, 0)).toHaveLength(32768);
  expect(reads).toBe(303);
});

it('invalidates a cached dependent when its intermediate formula was evicted', async () => {
  let source = 1;
  const read = vi.fn(async (_sheet: string, _row: number, column: number) => ({
    rowId: 0,
    columnId: column,
    input:
      column === 0
        ? { type: 'number' as const, value: source }
        : { type: 'formula' as const, expression: column === 1 ? 'A1+1' : 'B1+1' },
  }));
  const calculation = new AsyncCalculation(read, () => undefined, 400);
  expect(await calculation.value('s', 0, 2)).toBe(3);
  read.mockClear();
  expect(await calculation.value('s', 0, 2)).toBe(3);
  expect(read).toHaveBeenCalled();
  source = 7;
  calculation.invalidate([{ sheetId: 's', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }]);
  expect(await calculation.value('s', 0, 2)).toBe(9);
});

it('evicts downstream cached formulas when an older intermediate is displaced', async () => {
  let source = 1;
  const read = vi.fn(async (_sheet: string, _row: number, column: number) => ({
    rowId: 0,
    columnId: column,
    input:
      column === 0
        ? { type: 'number' as const, value: source }
        : {
            type: 'formula' as const,
            expression: column === 1 ? 'A1+1' : column === 2 ? 'B1+1' : '42',
          },
  }));
  const calculation = new AsyncCalculation(read, () => undefined, 950);
  expect(await calculation.value('s', 0, 2)).toBe(3);
  read.mockClear();
  expect(await calculation.value('s', 0, 2)).toBe(3);
  expect(read).not.toHaveBeenCalled();
  await calculation.value('s', 0, 3);
  read.mockClear();
  expect(await calculation.value('s', 0, 2)).toBe(3);
  expect(read).toHaveBeenCalled();
  source = 7;
  calculation.invalidate([{ sheetId: 's', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }]);
  expect(await calculation.value('s', 0, 2)).toBe(9);
});

it.each(['invalidate', 'clear'] as const)(
  'does not cache an in-flight result after %s even when the cache is empty',
  async (operation) => {
    let source = 1;
    let release!: () => void;
    let started!: () => void;
    const paused = new Promise<void>((resolve) => {
      started = resolve;
    });
    const resume = new Promise<void>((resolve) => {
      release = resolve;
    });
    let first = true;
    const calculation = new AsyncCalculation(
      async (_sheet, _row, column) => {
        if (column === 1)
          return { rowId: 0, columnId: column, input: { type: 'formula', expression: 'A1+1' } };
        const value = source;
        if (first) {
          first = false;
          started();
          await resume;
        }
        return { rowId: 0, columnId: column, input: { type: 'number', value } };
      },
      () => undefined,
    );
    const pending = calculation.value('s', 0, 1);
    await paused;
    source = 7;
    if (operation === 'clear') calculation.clear();
    else
      calculation.invalidate([
        { sheetId: 's', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
      ]);
    release();
    expect(await pending).toBe(2);
    expect(await calculation.value('s', 0, 1)).toBe(8);
  },
);

it('invalidates a long cached chain without recursive eviction or stale outputs', async () => {
  let source = 1;
  const calculation = new AsyncCalculation(
    async (_sheet, row) => ({
      rowId: row,
      columnId: 0,
      input:
        row === 0
          ? { type: 'number', value: source }
          : { type: 'formula', expression: `A${row}+1` },
    }),
    () => undefined,
    1024 * 1024,
  );
  for (let row = 1; row <= 500; row++)
    expect(await calculation.value('s', row, 0)).toEqual(
      row <= 128 ? row + 1 : { error: '#LIMIT!' },
    );
  expect(calculation.cacheBytes).toBeLessThanOrEqual(1024 * 1024);
  source = 5;
  calculation.invalidate([{ sheetId: 's', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }]);
  for (let row = 1; row <= 500; row++)
    expect(await calculation.value('s', row, 0)).toEqual(
      row <= 128 ? row + 5 : { error: '#LIMIT!' },
    );
  expect(calculation.cacheBytes).toBeLessThanOrEqual(1024 * 1024);
});

it('keeps the depth limit stable after formula cache eviction', async () => {
  const budget = 128 * 1024;
  const calculation = new AsyncCalculation(
    async (sheet, row, column) => ({
      rowId: row,
      columnId: column,
      input:
        sheet === 'filler'
          ? { type: 'formula' as const, expression: `${row}+1` }
          : row === 0
            ? { type: 'number' as const, value: 1 }
            : { type: 'formula' as const, expression: `A${row}+1` },
    }),
    () => undefined,
    budget,
  );
  expect(await calculation.value('chain', 129, 0)).toEqual({ error: '#LIMIT!' });
  expect(await calculation.value('chain', 128, 0)).toBe(129);
  expect(await calculation.value('chain', 129, 0)).toEqual({ error: '#LIMIT!' });
  for (let row = 0; row < 2000; row++)
    expect(await calculation.value('filler', row, 0)).toBe(row + 1);
  expect(calculation.cacheBytes).toBeLessThanOrEqual(budget);
  expect(await calculation.value('chain', 129, 0)).toEqual({ error: '#LIMIT!' });
});
