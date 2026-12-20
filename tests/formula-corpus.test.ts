import { describe, expect, it, vi } from 'vitest';
import { createWorkbook, openWorkbook, type Workbook } from '@opensheetjs/core';
import {
  evaluateFormula,
  acceptsFunctionArity,
  functionDefinition,
  parseFormula,
  functionDefinitions,
  supportedFunctions,
} from '@opensheetjs/formula';
import { AsyncCalculation } from '../packages/core/src/async-calculation.js';
import { FormulaCalculation } from '../packages/core/src/calculation.js';
import { createSheet } from '../packages/core/src/model.js';
import type { SheetSnapshot } from '../packages/core/src/types.js';
import {
  formulaCorpus,
  formulaInputs,
  formulaLookupInputs,
  horizontalLookupInputs,
  orderedLookupInputs,
} from './fixtures/formula-corpus.js';

describe('independent formula contract corpus', () => {
  it('preserves percentile interpolation across extreme inputs and binary64 endpoint rounding', () => {
    const read = vi.fn(({ row }: { row: number }) => row + 1);
    expect(evaluateFormula(parseFormula('PERCENTILE.EXC(A1:A48,1/49)'), read)).toBe(1);
    expect(evaluateFormula(parseFormula('PERCENTILE.EXC(A1:A48,48/49)'), read)).toBe(48);
    expect(evaluateFormula(parseFormula('PERCENTILE.EXC(A1:A48,1/49-1e-16)'), read)).toEqual({
      error: '#NUM!',
    });
    read.mockClear();
    expect(evaluateFormula(parseFormula('QUARTILE.EXC(A1:A100000,4)'), read)).toEqual({
      error: '#NUM!',
    });
    expect(read).not.toHaveBeenCalled();

    const acrossZero = parseFormula('PERCENTILE.INC(A1:A2,0.75)');
    expect(evaluateFormula(acrossZero, ({ row }) => (row === 0 ? -1e308 : 1e308))).toBe(5e307);
    const midpoint = parseFormula('QUARTILE(A1:A2,2)');
    expect(evaluateFormula(midpoint, () => Number.MIN_VALUE)).toBe(Number.MIN_VALUE);

    const oversized = parseFormula('PERCENTILE.INC(A1:B50001,0.5)');
    expect(evaluateFormula(oversized, read, 64)).toEqual({ error: '#LIMIT!' });
    expect(read.mock.calls.length).toBeLessThan(64);
    read.mockClear();
    expect(evaluateFormula(oversized, read)).toEqual({ error: '#LIMIT!' });
    expect(read).toHaveBeenCalledTimes(100001);
  });

  it('checks dispersion arity before reading inputs and shares the range read budget', async () => {
    const read = vi.fn(() => 4);
    const argumentsList = ['A1', ...Array<string>(254).fill('4')].join(',');
    expect(evaluateFormula(parseFormula(`VAR.P(${argumentsList})`), read)).toEqual({
      error: '#VALUE!',
    });
    expect(read).not.toHaveBeenCalled();
    expect(evaluateFormula(parseFormula(`VARP(${argumentsList})`), read)).toBe(0);
    expect(read).toHaveBeenCalledOnce();
    read.mockClear();
    expect(evaluateFormula(parseFormula('STDEV.P(A1:A100000)'), read, 64)).toEqual({
      error: '#LIMIT!',
    });
    expect(read.mock.calls.length).toBeLessThan(64);

    const asyncRead = vi.fn(async (_sheet, rowId, columnId) => ({
      rowId,
      columnId,
      input:
        columnId === 0
          ? { type: 'formula' as const, expression: 'VAR.P(B1:B100000)' }
          : { type: 'number' as const, value: 4 },
    }));
    const calculation = new AsyncCalculation(asyncRead, () => undefined);
    expect(await calculation.value('sheet', 0, 0, undefined, { remaining: 64 })).toEqual({
      error: '#LIMIT!',
    });
    expect(asyncRead.mock.calls.length).toBeLessThan(64);
  });

  it('bounds the number of retained values and respects the caller calculation budget', async () => {
    const expression = 'MEDIAN(A1:B50001)';
    const ast = parseFormula(expression);
    let reads = 0;
    const read = () => ++reads;
    expect(evaluateFormula(ast, read, 24)).toEqual({ error: '#LIMIT!' });
    expect(reads).toBeLessThan(24);
    reads = 0;
    expect(evaluateFormula(ast, read)).toEqual({ error: '#LIMIT!' });
    expect(reads).toBe(100001);
    reads = 0;
    expect(evaluateFormula(parseFormula('MEDIAN(A1:B50000)'), read)).toBe(50000.5);
    expect(reads).toBe(100000);

    let backingReads = 0;
    const calculation = new AsyncCalculation(
      async (_sheet, rowId, columnId) => ({
        rowId,
        columnId,
        input:
          columnId === 2
            ? { type: 'formula', expression }
            : { type: 'number', value: ++backingReads },
      }),
      () => undefined,
    );
    expect(await calculation.value('sheet', 0, 2, undefined, { remaining: 32 })).toEqual({
      error: '#LIMIT!',
    });
    expect(backingReads).toBeGreaterThan(0);
    expect(backingReads).toBeLessThan(32);
    backingReads = 0;
    expect(await calculation.value('sheet', 0, 2)).toEqual({ error: '#LIMIT!' });
    expect(backingReads).toBe(100001);
  });

  it('stops ranking a large reference at the calculation budget in both evaluators', async () => {
    const expression = 'RANK.AVG(2,A1:Z100000)';
    const read = vi.fn(() => 2);
    expect(evaluateFormula(parseFormula(expression), read, 10)).toEqual({ error: '#LIMIT!' });
    expect(read).toHaveBeenCalledTimes(8);

    const readAsync = vi.fn(async (_sheet: string, rowId: number, columnId: number) => ({
      rowId,
      columnId,
      input:
        columnId === 26
          ? { type: 'formula' as const, expression }
          : { type: 'number' as const, value: 2 },
    }));
    const calculation = new AsyncCalculation(readAsync, () => undefined);
    expect(await calculation.value('sheet', 0, 26, undefined, { remaining: 16 })).toEqual({
      error: '#LIMIT!',
    });
    expect(readAsync.mock.calls.length).toBeGreaterThan(1);
    expect(readAsync.mock.calls.length).toBeLessThanOrEqual(16);
  });

  it('keeps generated A1 qualifiers parseable when a sheet name starts with a cell address', () => {
    const names = ['Q1.Overview', 'Sheet2X', 'XFD1048576', 'Sheet2', "O'Brien"];
    for (const sheet of names) {
      const expression = `ADDRESS(2,3,,,${JSON.stringify(sheet)})`;
      const address = evaluateFormula(parseFormula(expression), () => null);
      expect(typeof address).toBe('string');
      expect(parseFormula(String(address))).toMatchObject({
        kind: 'ref',
        sheet,
        row: 1,
        column: 2,
      });
    }
  });

  it('reads only the index and selected CHOOSE option in both evaluators', async () => {
    const expression = 'CHOOSE(A1,B1,C1,D1)';
    const read = vi.fn(({ column }) => {
      if (column === 0) return 2.7;
      if (column === 2) return 'Selected';
      throw new Error('Unexpected read of an unselected option');
    });
    expect(evaluateFormula(parseFormula(expression), read)).toBe('Selected');
    expect(read.mock.calls.map(([{ column }]) => column)).toEqual([0, 2]);

    const readAsync = vi.fn(async (_sheet: string, rowId: number, columnId: number) => {
      if (columnId === 4)
        return { rowId, columnId, input: { type: 'formula' as const, expression } };
      if (columnId === 0)
        return { rowId, columnId, input: { type: 'number' as const, value: 2.7 } };
      if (columnId === 2)
        return { rowId, columnId, input: { type: 'string' as const, value: 'Selected' } };
      throw new Error('Unexpected read of an unselected option');
    });
    const calculation = new AsyncCalculation(readAsync, () => undefined);
    expect(await calculation.value('sheet', 0, 4)).toBe('Selected');
    expect(readAsync.mock.calls.map(([, , column]) => column)).toEqual([4, 0, 2]);

    const choices = Array.from({ length: 254 }, (_, index) => index + 1).join(',');
    expect(evaluateFormula(parseFormula(`CHOOSE(254,${choices})`), () => null)).toBe(254);
    expect(evaluateFormula(parseFormula(`CHOOSE(A1,${choices},255)`), read)).toEqual({
      error: '#VALUE!',
    });
    expect(read).toHaveBeenCalledTimes(2);
  });

  it('reads only the selector, tested keys and selected result in SWITCH', async () => {
    const expression = 'SWITCH(A1,B1,C1,D1,E1,F1)';
    const inputs = [2, 1, { error: '#CYCLE!' }, 2, 'Paid', { error: '#LIMIT!' }];
    const read = vi.fn(({ column }) => inputs[column]);
    expect(evaluateFormula(parseFormula(expression), read)).toBe('Paid');
    expect(read.mock.calls.map(([{ column }]) => column)).toEqual([0, 1, 3, 4]);
    const readAsync = vi.fn(async (_sheet: string, row: number, column: number) => {
      const value = inputs[column];
      return {
        rowId: row,
        columnId: column,
        input:
          column === 6
            ? { type: 'formula' as const, expression }
            : typeof value === 'number'
              ? { type: 'number' as const, value }
              : typeof value === 'string'
                ? { type: 'string' as const, value }
                : { type: 'formula' as const, expression: '1/0' },
      };
    });
    const calculation = new AsyncCalculation(readAsync, () => undefined);
    expect(await calculation.value('sheet', 0, 6)).toBe('Paid');
    expect(readAsync.mock.calls.map(([, , column]) => column)).toEqual([6, 0, 1, 3, 4]);

    const pairs = Array(126).fill('0,1').join(',');
    const invalid = vi.fn(() => 2);
    expect(evaluateFormula(parseFormula(`SWITCH(2,${pairs},5)`), invalid)).toBe(5);
    expect(evaluateFormula(parseFormula(`SWITCH(A1,${pairs},2,3)`), invalid)).toEqual({
      error: '#VALUE!',
    });
    expect(invalid).not.toHaveBeenCalled();
  });

  it('shares text work between SWITCH expressions and propagates exhaustion in both evaluators', async () => {
    const text = 'X'.repeat(32767);
    const branch = (count: number) => `SWITCH(A1,${Array(count).fill('B1,1').join(',')},2)`;
    const expressions = [
      `SUM(${branch(7)},${branch(8)})`,
      `IFERROR(SUM(${branch(8)},${branch(8)}),99)`,
    ];
    const expected = [4, { error: '#LIMIT!' }];
    expect(
      expressions.map((expression) =>
        evaluateFormula(parseFormula(expression), ({ column }) =>
          column === 0 ? text : 'Y' + text.slice(1),
        ),
      ),
    ).toEqual(expected);
    const calculation = new AsyncCalculation(
      async (_sheet, row, column) => ({
        rowId: row,
        columnId: column,
        input:
          column < 2
            ? { type: 'string', value: column === 0 ? text : 'Y' + text.slice(1) }
            : { type: 'formula', expression: expressions[column - 2] },
      }),
      () => undefined,
    );
    expect(
      await Promise.all([2, 3].map((column) => calculation.value('sheet', 0, column))),
    ).toEqual(expected);
  });

  it('validates COUNTBLANK references and exposes exhausted formula work', () => {
    const read = vi.fn(() => null);
    expect(evaluateFormula(parseFormula('COUNTBLANK(A1+1)'), read)).toEqual({ error: '#VALUE!' });
    expect(read).not.toHaveBeenCalled();
    const formula = parseFormula('IFERROR(COUNTBLANK(A1:A12),99)');
    expect(evaluateFormula(formula, read, 5)).toEqual({ error: '#LIMIT!' });
    expect(evaluateFormula(formula, () => ({ error: '#CYCLE!' }))).toEqual({ error: '#CYCLE!' });
    expect(evaluateFormula(formula, () => ({ error: '#DIV/0!' }))).toBe(0);
    expect(evaluateFormula(parseFormula('COUNTBLANK(#ref!)'), read)).toEqual({ error: '#REF!' });
    expect(evaluateFormula(parseFormula('IFNA(#n/a,"#ref!")'), read)).toBe('#ref!');
  });

  it('charges repeated numeric text scans to one budget in both evaluators', async () => {
    const text = '0'.repeat(32767);
    const formula = (count: number) =>
      `IFERROR(SUM(${Array(count).fill('NUMBERVALUE(A1)').join(',')}),99)`;
    const expressions = [formula(30), formula(31)];
    const expected = [0, { error: '#LIMIT!' }];
    expect(
      expressions.map((expression) => evaluateFormula(parseFormula(expression), () => text)),
    ).toEqual(expected);
    const calculation = new AsyncCalculation(
      async (_sheet, row, column) => ({
        rowId: row,
        columnId: column,
        input:
          column === 0
            ? { type: 'string', value: text }
            : { type: 'formula', expression: expressions[column - 1] },
      }),
      () => undefined,
    );
    expect(
      await Promise.all([1, 2].map((column) => calculation.value('sheet', 0, column))),
    ).toEqual(expected);
  });

  it.each([
    ['IFS(A1,1,A2)', 'IFS', 2, 254],
    ['COUNTIFS(A1:A2,1,A3:A4)', 'COUNTIFS', 2, 254],
    ['SUMIFS(A1:A2,B1:B2,1,C1:C2)', 'SUMIFS', 3, 255],
    ['AVERAGEIFS(A1:A2,B1:B2,1,C1:C2)', 'AVERAGEIFS', 3, 255],
    ['MINIFS(A1:A2,B1:B2,1,C1:C2)', 'MINIFS', 3, 253],
    ['MAXIFS(A1:A2,B1:B2,1,C1:C2)', 'MAXIFS', 3, 253],
  ] as const)(
    'rejects an incomplete %s pair before reading its arguments',
    async (expression, name, min, max) => {
      const definition = functionDefinition(name)!;
      expect(definition).toMatchObject({ minArgs: min, maxArgs: max, argumentStep: 2 });
      for (const count of [min, min + 2, max - 2, max])
        expect(acceptsFunctionArity(definition, count)).toBe(true);
      for (const count of [min - 1, min + 0.5, min + 1, max - 1, max + 1])
        expect(acceptsFunctionArity(definition, count)).toBe(false);
      const read = vi.fn(() => 1);
      expect(evaluateFormula(parseFormula(expression), read)).toEqual({ error: '#VALUE!' });
      expect(read).not.toHaveBeenCalled();
      const readAsync = vi.fn(async (_sheet: string, row: number, column: number) => ({
        rowId: row,
        columnId: column,
        input: { type: 'formula' as const, expression },
      }));
      const calculation = new AsyncCalculation(readAsync, () => undefined);
      expect(await calculation.value('sheet', 0, 4)).toEqual({ error: '#VALUE!' });
      expect(readAsync.mock.calls).toEqual([['sheet', 0, 4]]);
    },
  );
  it('bounds integer aggregates and checks references even after a zero multiple', () => {
    const inputs = Array(255).fill('8').join(',');
    const read = vi.fn(() => 8);
    for (const name of ['GCD', 'LCM']) {
      expect(evaluateFormula(parseFormula(`${name}(${inputs})`), read)).toBe(8);
      expect(evaluateFormula(parseFormula(`${name}(${inputs},A1)`), read)).toEqual({
        error: '#VALUE!',
      });
    }
    expect(read).not.toHaveBeenCalled();
    expect(evaluateFormula(parseFormula('IFERROR(LCM(0,A1:A9),99)'), read, 5)).toEqual({
      error: '#LIMIT!',
    });
  });

  it('bounds XOR arity before worksheet reads in both evaluators', async () => {
    const literalArgs = Array(254).fill('TRUE').join(',');
    const expressions = ['XOR()', `XOR(${literalArgs})`, `XOR(${literalArgs},A1)`];
    const expected = [{ error: '#VALUE!' }, false, { error: '#VALUE!' }];
    const read = vi.fn(() => true);
    expect(
      expressions.map((expression) => evaluateFormula(parseFormula(expression), read)),
    ).toEqual(expected);
    expect(read).not.toHaveBeenCalled();
    const readAsync = vi.fn(async (_sheet: string, row: number, column: number) => ({
      rowId: row,
      columnId: column,
      input: { type: 'formula' as const, expression: expressions[row] },
    }));
    const calculation = new AsyncCalculation(readAsync, () => undefined);
    for (const [row, value] of expected.entries())
      expect(await calculation.value('sheet', row, 1)).toEqual(value);
    expect(readAsync.mock.calls).toEqual(expected.map((_, row) => ['sheet', row, 1]));
  });

  it('keeps predicate arity, arrays and internal calculation failures distinct', async () => {
    const read = vi.fn(() => 1);
    for (const expression of ['ISERROR()', 'ISNA(A1,A2)', 'ISNUMBER(A1:A2)'])
      expect(evaluateFormula(parseFormula(expression), read)).toEqual({ error: '#VALUE!' });
    expect(read).not.toHaveBeenCalled();
    expect(evaluateFormula(parseFormula('ISERROR(SUM(A1:A2))'), read, 2)).toEqual({
      error: '#LIMIT!',
    });
    const calc = new AsyncCalculation(
      async (_sheet, row, column) => ({
        rowId: row,
        columnId: column,
        input: { type: 'formula', expression: ['ISERROR(A1)', 'ISERROR(A1:A2)'][row] },
      }),
      () => undefined,
    );
    expect(await calc.value('sheet', 0, 0)).toEqual({ error: '#CYCLE!' });
    expect(await calc.value('sheet', 1, 0)).toEqual({ error: '#VALUE!' });
  });
  it('bounds delimiter searches and shares the budget with other text functions', () => {
    const values = ['a'.repeat(16384), 'a'.repeat(8192) + 'z'];
    const read = ({ column }: { column: number }) => values[column];
    const search = parseFormula('TEXTAFTER(A1,B1,1,0,0,"missing")');
    expect(evaluateFormula(search, read, 100, '1900', { remaining: 100_000 })).toBe('missing');
    const joined = parseFormula('TEXTAFTER(A1,B1,1,0,0,"missing")&FIND("z",A1)');
    expect(evaluateFormula(joined, read, 100, '1900', { remaining: 70_000 })).toEqual({
      error: '#LIMIT!',
    });
    const lazy = parseFormula('TEXTBEFORE("a:b",":",,,,A1)');
    const fallback = vi.fn(() => ({ error: '#CYCLE!' }));
    expect(evaluateFormula(lazy, fallback)).toBe('a');
    expect(fallback).not.toHaveBeenCalled();
  });

  it('finds a position in a large sorted range without scanning it', () => {
    const read = vi.fn(({ row }) => row + 1);
    const expression = parseFormula('XMATCH(65535,A1:A65536,0,2)');
    expect(evaluateFormula(expression, read, 64)).toBe(65535);
    expect(read.mock.calls.length).toBeLessThanOrEqual(18);
  });

  it('reads horizontal keys and only the requested result cell', () => {
    const read = vi.fn(({ row, column }) => (row === 0 ? column + 1 : 23));
    const expression = parseFormula('HLOOKUP(2,A1:E3,3,FALSE)');
    expect(evaluateFormula(expression, read)).toBe(23);
    expect(read.mock.calls.map(([{ row, column }]) => [row, column])).toEqual([
      [0, 0],
      [0, 1],
      [2, 1],
    ]);
  });

  it('computes conditional extrema without summing values or bypassing criteria limits', () => {
    const values = [Number.MAX_VALUE, Number.MAX_VALUE / 2];
    const read = vi.fn(({ column, row }) => (column === 0 ? values[row] : 'group'));
    expect(evaluateFormula(parseFormula('MAXIFS(A1:A2,B1:B2,"group")'), read)).toBe(values[0]);
    expect(evaluateFormula(parseFormula('MINIFS(A1:A2,B1:B2,"group")'), read)).toBe(values[1]);

    read.mockClear();
    expect(evaluateFormula(parseFormula('MINIFS(A1:A2,B1,C1)'), read)).toEqual({
      error: '#VALUE!',
    });
    expect(read).not.toHaveBeenCalled();
    expect(
      evaluateFormula(parseFormula('IFERROR(MAXIFS(A1:A20,B1:B20,"group"),99)'), read, 10),
    ).toEqual({
      error: '#LIMIT!',
    });
    const maximum = Array.from({ length: 126 }, () => ',B1,"group"').join('');
    expect(evaluateFormula(parseFormula(`MAXIFS(A1${maximum})`), read)).toBe(values[0]);
    expect(evaluateFormula(parseFormula(`MAXIFS(A1${maximum},B1,"group")`), read)).toEqual({
      error: '#VALUE!',
    });
  });

  it('shares the bounded text-search work across calls and skips unused branches', () => {
    const values = ['a'.repeat(1600) + 'z', 'a'.repeat(600) + 'z'];
    const evaluate = (expression: string) =>
      evaluateFormula(parseFormula(expression), ({ column }) => values[column] ?? null);
    expect(evaluate('SEARCH(B1,A1)')).toBe(1001);
    expect(evaluate('IFERROR(SEARCH(B1,A1)+FIND(B1,A1),9)')).toEqual({ error: '#LIMIT!' });
    expect(evaluate('IF(TRUE,SEARCH(B1,A1),FIND(B1,A1))')).toBe(1001);
  });

  it('bounds extreme significance without overflowing the intermediate quotient', () => {
    const cases = [
      ['CEILING.MATH(1e308,5e-324)', 1e308],
      ['FLOOR.MATH(9e-324,5e-324)', 1e-323],
      ['CEILING.MATH(1.7e308,1e308)', { error: '#NUM!' }],
      ['FLOOR.MATH(-1.7e308,1e308)', { error: '#NUM!' }],
      ['FLOOR.MATH(-1.7e308,1e308,1)', -1e308],
    ] as const;
    for (const [expression, expected] of cases)
      expect(evaluateFormula(parseFormula(expression), () => null)).toEqual(expected);
  });

  it('bounds nearest multiples and enforces representable parity', () => {
    const cases = [
      ['MROUND(1e308,5e-324)', 1e308],
      ['MROUND(9e-324,5e-324)', 1e-323],
      ['MROUND(1.7e308,1e308)', { error: '#NUM!' }],
      ['TRUNC(9e-324,323)', 1e-323],
      ['TRUNC(9e-324,322)', 0],
      ['EVEN(9007199254740991)', 9007199254740992],
      ['EVEN(1e308)', 1e308],
      ['ODD(9007199254740990)', 9007199254740991],
      ['ODD(-9007199254740992)', { error: '#NUM!' }],
    ] as const;
    for (const [expression, expected] of cases)
      expect(evaluateFormula(parseFormula(expression), () => null)).toEqual(expected);
  });

  it('bounds text expansion and removes only the ASCII control block', () => {
    const edge = 'a'.repeat(16383) + 'b';
    const maximum = 'a'.repeat(32767);
    const evaluate = (expression: string, value: string) =>
      evaluateFormula(parseFormula(expression), () => value);
    expect(evaluate('LEN(SUBSTITUTE(A1,"a","aa"))', edge)).toBe(32767);
    expect(evaluate('SUBSTITUTE(A1,"a","aa")', edge.replace('b', 'a'))).toEqual({
      error: '#VALUE!',
    });
    expect(evaluate('SUBSTITUTE("aa","a",A1)', maximum)).toEqual({ error: '#VALUE!' });
    expect(evaluate('SUBSTITUTE(A1,"a","aa",1)', maximum)).toEqual({ error: '#VALUE!' });
    const asciiControls = Array.from({ length: 32 }, (_, i) => String.fromCharCode(i)).join('');
    expect(evaluate('CLEAN(A1)', asciiControls + '中\u007f\u0085🙂')).toBe('中\u007f\u0085🙂');
  });

  it('agrees with a day-by-day Gregorian calendar in both date systems', () => {
    const holidays = [0, 0, 3, 6, 7, 15, 34];
    const workday = (day: number) => {
      const weekday = new Date(Date.UTC(2024, 0, 1 + day)).getUTCDay();
      return weekday > 0 && weekday < 6 && !holidays.includes(day);
    };
    for (const [system, base] of [
      ['1900', 45292],
      ['1904', 43830],
    ] as const) {
      const evaluate = (expression: string) =>
        evaluateFormula(parseFormula(expression), ({ row }) => base + holidays[row], 200, system);
      for (let start = 0; start < 7; start++) {
        for (let shift = -20; shift <= 20; shift++) {
          let target = start;
          let remaining = Math.abs(shift);
          while (remaining > 0) {
            target += Math.sign(shift);
            if (workday(target)) remaining--;
          }
          expect(evaluate(`WORKDAY(${base + start},${shift},A1:A7)`)).toBe(base + target);

          let count = 0;
          const end = start + shift;
          for (let day = Math.min(start, end); day <= Math.max(start, end); day++)
            if (workday(day)) count++;
          expect(evaluate(`NETWORKDAYS(${base + start},${base + end},A1:A7)`)).toBe(
            shift < 0 && count ? -count : count,
          );
        }
      }
    }
  });

  it('charges holiday range reads to the formula budget even for zero offset', () => {
    const read = vi.fn(() => null);
    const ast = parseFormula('IFERROR(WORKDAY(45296,0,A1:A100),42)');
    expect(evaluateFormula(ast, read, 10)).toEqual({ error: '#LIMIT!' });
    expect(read.mock.calls.length).toBeLessThan(100);
  });

  it('maps every weekend code to the Monday-first calendar', () => {
    const codes = [1, 2, 3, 4, 5, 6, 7, 11, 12, 13, 14, 15, 16, 17];
    const weekends = [
      [5, 6],
      [6, 0],
      [0, 1],
      [1, 2],
      [2, 3],
      [3, 4],
      [4, 5],
      [6],
      [0],
      [1],
      [2],
      [3],
      [4],
      [5],
    ];
    for (const [index, code] of codes.entries()) {
      for (let weekday = 0; weekday < 7; weekday++) {
        const day = 45292 + weekday;
        const formula = parseFormula(`NETWORKDAYS.INTL(${day},${day},${code})`);
        expect(evaluateFormula(formula, () => null)).toBe(
          weekends[index].includes(weekday) ? 0 : 1,
        );
      }
    }
  });

  it('rejects a lone surrogate anywhere in UNICODE input', () => {
    const call = parseFormula('UNICODE(A1)');
    for (const value of ['\ud800', '\udc00', '🙂\ud800', 'A\udc00'])
      expect(evaluateFormula(call, () => value)).toEqual({ error: '#VALUE!' });
    expect(evaluateFormula(call, () => '🙂\ud800\udc00')).toBe(128578);
  });

  it.each([Infinity, -Infinity, NaN])(
    'treats nonfinite external reference %s as an error at every use',
    (value) => {
      const read = vi.fn(() => value);
      expect(evaluateFormula(parseFormula('A1'), read)).toEqual({ error: '#NUM!' });
      expect(evaluateFormula(parseFormula('MIN(A1:A2)'), read)).toEqual({ error: '#NUM!' });
      expect(evaluateFormula(parseFormula('IFERROR(A1,7)'), read)).toBe(7);
      read.mockClear();
      expect(evaluateFormula(parseFormula('IF(FALSE,A1,3)'), read)).toBe(3);
      expect(read).not.toHaveBeenCalled();
    },
  );
  it('checks SUMPRODUCT shapes before reading cells and charges each operand to the work budget', () => {
    const read = vi.fn(() => 2);
    const wrongShape = parseFormula('SUMPRODUCT(A1:B2,C1:C4)');
    expect(evaluateFormula(wrongShape, read)).toEqual({ error: '#VALUE!' });
    expect(read).not.toHaveBeenCalled();

    const paired = parseFormula('SUMPRODUCT(A1:A3,B1:B3)');
    expect(evaluateFormula(paired, read, 7)).toBe(12);
    expect(read).toHaveBeenCalledTimes(6);
    read.mockClear();
    expect(evaluateFormula(paired, read, 6)).toEqual({ error: '#LIMIT!' });
    expect(read).toHaveBeenCalledTimes(5);
  });

  it.each(['#LIMIT!', '#CYCLE!'])(
    'propagates %s from a SUMPRODUCT operand after a zero',
    async (code) => {
      const expression = 'IFERROR(SUMPRODUCT(A1,B1),99)';
      expect(
        evaluateFormula(parseFormula(expression), ({ column }) => (column ? { error: code } : 0)),
      ).toEqual({ error: code });
      const calculation = new AsyncCalculation(
        async (_sheet, _row, column) => ({
          rowId: 0,
          columnId: column,
          input:
            column === 2
              ? { type: 'formula', expression }
              : column === 1
                ? { type: 'error', code }
                : { type: 'number', value: 0 },
        }),
        () => undefined,
      );
      expect(await calculation.value('sheet', 0, 2)).toEqual({ error: code });
    },
  );
  it.each(['AVERAGE', 'PRODUCT', 'SUMSQ'])(
    'propagates a later calculation limit in %s with invalid text',
    async (name) => {
      const expression = `IFERROR(${name}("bad",A1),7)`;
      expect(evaluateFormula(parseFormula(expression), () => ({ error: '#LIMIT!' }))).toEqual({
        error: '#LIMIT!',
      });
      const calculation = new AsyncCalculation(
        async (_sheet, _row, column) => ({
          rowId: 0,
          columnId: column,
          input:
            column === 0
              ? { type: 'error' as const, code: '#LIMIT!' }
              : { type: 'formula' as const, expression },
        }),
        () => undefined,
      );
      expect(await calculation.value('sheet', 0, 1)).toEqual({ error: '#LIMIT!' });
    },
  );
  it.each([
    ['MIN("  +1.25e2  ",200)', 125],
    ['MAX("-3",-7)', -3],
    ['MIN("0x10",1)', { error: '#VALUE!' }],
    ['MAX("Infinity",1)', { error: '#VALUE!' }],
    ['MIN("   ",1)', { error: '#VALUE!' }],
    ['COUNT("7",TRUE,"bad")', 2],
  ] as const)('applies bounded direct numeric coercion in %s', (expression, expected) => {
    expect(evaluateFormula(parseFormula(expression), () => null)).toEqual(expected);
  });
  it.each(formulaCorpus)('%s [%s]', (expression, expected) => {
    const value = evaluateFormula(parseFormula(expression), ({ row, column }) => {
      if (column === 0) return formulaInputs[row] ?? null;
      if (column >= 9) return horizontalLookupInputs[row]?.[column - 9] ?? null;
      if (column >= 6) return orderedLookupInputs[row]?.[column - 6] ?? null;
      return formulaLookupInputs[row]?.[column - 3] ?? null;
    });
    expect(value).toEqual(expected);
  });

  it.each([undefined, 0])(
    'matches the corpus in the worker and after reopen (cache %s)',
    async (cacheBytes) => {
      let book: Workbook = await createWorkbook(
        { sheets: [{ name: 'Semantics', rows: Math.max(100, formulaCorpus.length) }] },
        { cacheBytes },
      );
      try {
        const sheet = book.getSheets()[0];
        await sheet.range('A1:A7').setValues([[true], ['7'], [2], [null], [''], [null], [false]]);
        await sheet.range('D1:E5').setValues(formulaLookupInputs);
        await sheet.range('G1:I5').setValues(orderedLookupInputs);
        await sheet.range('J1:N4').setValues(horizontalLookupInputs);
        await sheet.range('A6').setFormulas([['1/0']]);
        await sheet
          .range(`B1:B${formulaCorpus.length}`)
          .setFormulas(formulaCorpus.map(([expression]) => [expression]));
        const expected = formulaCorpus.map(([, value]) => [value]);
        expect(await sheet.range(`B1:B${formulaCorpus.length}`).getValues()).toEqual(expected);
        const id = book.id;
        await book.close();
        book = await openWorkbook(id, { cacheBytes });
        expect(await book.getSheets()[0].range(`B1:B${formulaCorpus.length}`).getValues()).toEqual(
          expected,
        );
      } finally {
        await book.close();
      }
    },
    30000,
  );

  it('rejects unknown functions before visiting arguments in both evaluators', async () => {
    const read = vi.fn(() => null);
    expect(evaluateFormula(parseFormula('UNSUPPORTED(A1:A99999)'), read)).toEqual({
      error: '#NAME?',
    });
    expect(read).not.toHaveBeenCalled();
    const asyncRead = vi.fn(async () => ({
      rowId: 0,
      columnId: 0,
      input: { type: 'formula' as const, expression: 'UNSUPPORTED(B1:B99999)' },
    }));
    const calculation = new AsyncCalculation(asyncRead, () => undefined);
    expect(await calculation.value('sheet', 0, 0)).toEqual({ error: '#NAME?' });
    expect(asyncRead).toHaveBeenCalledTimes(1);
  });

  it.each(['A1+B1', 'ROUND(A1,B1)', 'LEFT(A1,B1)'])(
    'stops evaluating %s after the first error in pure and asynchronous calculation',
    async (expression) => {
      const pureRead = vi.fn((ref: { column: number }) => {
        if (ref.column === 1) throw new Error('unreachable');
        return { error: '#DIV/0!' };
      });
      expect(evaluateFormula(parseFormula(expression), pureRead)).toEqual({ error: '#DIV/0!' });
      expect(pureRead).toHaveBeenCalledTimes(1);
      const read = vi.fn(async (_sheet: string, _row: number, column: number) => {
        if (column === 1) throw new Error('unreachable');
        return {
          rowId: 0,
          columnId: column,
          input:
            column === 2
              ? { type: 'formula' as const, expression }
              : { type: 'error' as const, code: '#DIV/0!' },
        };
      });
      const calculation = new AsyncCalculation(read, () => undefined);
      expect(await calculation.value('sheet', 0, 2)).toEqual({ error: '#DIV/0!' });
      expect(read.mock.calls.map((call) => call[2])).toEqual([2, 0]);
    },
  );

  it('does not turn exhausted work or circular dependencies into successful counts', async () => {
    expect(evaluateFormula(parseFormula('COUNT(SUM(A1:A100))'), () => 1, 8)).toEqual({
      error: '#LIMIT!',
    });
    for (const error of ['#LIMIT!', '#CYCLE!']) {
      expect(evaluateFormula(parseFormula('COUNT(A1)'), () => ({ error }))).toEqual({ error });
      const calculation = new AsyncCalculation(
        async (_sheet, _row, column) => ({
          rowId: 0,
          columnId: column,
          input:
            column === 0
              ? { type: 'formula', expression: 'COUNT(B1)' }
              : { type: 'error', code: error },
        }),
        () => undefined,
      );
      expect(await calculation.value('sheet', 0, 0)).toEqual({ error });
    }
  });

  it('does not cache depth exhaustion or let IFERROR conceal it', async () => {
    expect(evaluateFormula(parseFormula('IFERROR(A1,99)'), () => ({ error: '#LIMIT!' }))).toEqual({
      error: '#LIMIT!',
    });
    const calculation = new AsyncCalculation(
      async (_sheet, row) => ({
        rowId: row,
        columnId: 0,
        input:
          row === 0
            ? { type: 'number', value: 1 }
            : { type: 'formula', expression: row === 129 ? 'IFERROR(A129,99)' : `A${row}+1` },
      }),
      () => undefined,
    );
    expect(await calculation.value('sheet', 129, 0)).toEqual({ error: '#LIMIT!' });
    expect(await calculation.value('sheet', 128, 0)).toBe(129);
    expect(await calculation.value('sheet', 129, 0)).toEqual({ error: '#LIMIT!' });
    const cells = Object.fromEntries(
      Array.from({ length: 130 }, (_, row) => [
        `${row}:0`,
        {
          rowId: row,
          columnId: 0,
          input:
            row === 0
              ? { type: 'number', value: 1 }
              : { type: 'formula', expression: row === 129 ? 'IFERROR(A129,99)' : `A${row}+1` },
        },
      ]),
    );
    const sheet = {
      rowOrder: Array.from({ length: 130 }, (_, row) => row),
      columnOrder: [0],
      cells,
    } as SheetSnapshot;
    const synchronous = new FormulaCalculation(
      () => sheet,
      () => undefined,
    );
    expect(synchronous.value('sheet', 129, 0)).toEqual({ error: '#LIMIT!' });
    expect(synchronous.value('sheet', 128, 0)).toBe(129);
    expect(synchronous.value('sheet', 129, 0)).toEqual({ error: '#LIMIT!' });
  });

  it('propagates circular dependency failures through IFERROR independently of read order', async () => {
    expect(evaluateFormula(parseFormula('IFERROR(A1,99)'), () => ({ error: '#CYCLE!' }))).toEqual({
      error: '#CYCLE!',
    });
    for (const first of [0, 1]) {
      let cyclic = true;
      const inputs = (column: number) =>
        column === 0
          ? { type: 'formula' as const, expression: 'IFERROR(B1,99)' }
          : cyclic
            ? { type: 'formula' as const, expression: 'A1+1' }
            : { type: 'number' as const, value: 7 };
      const asyncCalc = new AsyncCalculation(
        async (_sheet, _row, column) => ({
          rowId: 0,
          columnId: column,
          input: inputs(column),
        }),
        () => undefined,
      );
      const sheet = createSheet('Cycle', 1, 2);
      sheet.cells['0:0'] = { rowId: 0, columnId: 0, input: inputs(0) };
      sheet.cells['0:1'] = { rowId: 0, columnId: 1, input: inputs(1) };
      const syncCalc = new FormulaCalculation(
        () => sheet,
        () => undefined,
      );
      for (const column of [first, 1 - first]) {
        expect(await asyncCalc.value('sheet', 0, column)).toEqual({ error: '#CYCLE!' });
        expect(syncCalc.value('sheet', 0, column)).toEqual({ error: '#CYCLE!' });
      }
      cyclic = false;
      sheet.cells['0:1'].input = inputs(1);
      asyncCalc.invalidate([
        { sheetId: 'sheet', startRow: 0, endRow: 1, startColumn: 1, endColumn: 2 },
      ]);
      syncCalc.clear();
      expect(await asyncCalc.value('sheet', 0, 0)).toBe(7);
      expect(syncCalc.value('sheet', 0, 0)).toBe(7);
    }
    expect(evaluateFormula(parseFormula('IF(FALSE,A1,42)'), () => ({ error: '#CYCLE!' }))).toBe(42);
  });

  it.each(['#LIMIT!', '#CYCLE!'])(
    'does not mask %s behind an earlier text aggregation error',
    async (internalError) => {
      for (const expression of [
        'IFERROR(CONCAT(A1,B1),99)',
        'IFERROR(TEXTJOIN(A1,TRUE,B1),99)',
        'IFERROR(TEXTJOIN(1/0,TRUE,B1),99)',
        'IFERROR(TEXTJOIN(A1,B1,"x"),99)',
      ]) {
        const read = (column: number) => ({ error: column === 0 ? '#DIV/0!' : internalError });
        expect(evaluateFormula(parseFormula(expression), (ref) => read(ref.column))).toEqual({
          error: internalError,
        });
        const calculation = new AsyncCalculation(
          async (_sheet, _row, column) => ({
            rowId: 0,
            columnId: column,
            input:
              column === 2
                ? { type: 'formula', expression }
                : { type: 'error', code: read(column).error },
          }),
          () => undefined,
        );
        expect(await calculation.value('sheet', 0, 2)).toEqual({ error: internalError });
      }
    },
  );

  it('covers every registered function and protects its shared help/arity metadata', () => {
    expect(supportedFunctions).toEqual(functionDefinitions.map(({ name }) => name));
    for (const definition of functionDefinitions) {
      expect(Object.isFrozen(definition)).toBe(true);
      expect(
        formulaCorpus.some(([expression]) => expression.startsWith(`${definition.name}(`)),
      ).toBe(true);
      expect(definition.signature.startsWith(`${definition.name}(`)).toBe(true);
      expect(
        evaluateFormula(
          {
            kind: 'call',
            name: definition.name,
            args: definition.minArgs ? [] : [{ kind: 'literal', value: 1 }],
          },
          () => null,
        ),
      ).toEqual({ error: '#VALUE!' });
    }
    expect(Object.isFrozen(functionDefinitions)).toBe(true);
    expect(Object.isFrozen(supportedFunctions)).toBe(true);
  });
});
