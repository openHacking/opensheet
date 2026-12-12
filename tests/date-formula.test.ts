import { describe, expect, it, vi } from 'vitest';
import { evaluateFormula, parseFormula } from '@opensheetjs/formula';
import { createWorkbookFile, Workbook, openWorkbook, FileReader } from '@opensheetjs/core';
import { fromSheetJS, toSheetJS } from '@opensheetjs/adapter-sheetjs';
import { date1904Corpus, formulaInputs } from './fixtures/formula-corpus.js';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { AsyncCalculation } from '../packages/core/src/async-calculation.js';
import type { CellRecord } from '../packages/core/src/types.js';

describe('volatile UTC clock formulas', () => {
  const noon = Date.UTC(2024, 1, 29, 12);
  const midnight = Date.UTC(2024, 2, 1);

  it.each([
    ['1900', 45351],
    ['1904', 43889],
  ] as const)('captures one instant per expression in the %s date system', (system, serial) => {
    const clock = vi.fn().mockReturnValueOnce(noon).mockReturnValue(midnight);
    const evaluate = (expression: string) =>
      evaluateFormula(parseFormula(expression), () => null, undefined, system, undefined, clock);
    expect(evaluate('IF(FALSE,NOW(),1)')).toBe(1);
    expect(clock).not.toHaveBeenCalled();
    expect(evaluate('TODAY()+NOW()-NOW()')).toBe(serial);
    expect(clock).toHaveBeenCalledTimes(1);
    expect(evaluate('NOW()')).toBe(serial + 1);
    expect(evaluate('TODAY(1)')).toEqual({ error: '#VALUE!' });
  });

  it.each([0, 16 * 1024])(
    'refreshes clock dependents across reads with a %d-byte cache',
    async (budget) => {
      let now = noon;
      const clock = vi.fn(() => now);
      const expressions = ['TODAY()', 'SUM(A1:A1)+0.5', 'NOW()-A2', 'NOW()', '1+2'];
      const readCell = vi.fn(
        async (_sheet: string, row: number): Promise<CellRecord | undefined> => {
          const expression = expressions[row];
          return expression
            ? { rowId: row, columnId: 0, input: { type: 'formula', expression } }
            : undefined;
        },
      );
      const calculator = new AsyncCalculation(
        readCell,
        () => undefined,
        budget,
        undefined,
        undefined,
        undefined,
        clock,
      );
      const first = calculator.readSession();
      expect(await first('sheet', 2, 0)).toBe(0);
      now = midnight;
      expect(await first('sheet', 3, 0)).toBe(45351.5);
      expect(first.usedClock()).toBe(true);
      expect(clock).toHaveBeenCalledTimes(1);
      const second = calculator.readSession();
      expect(await second('sheet', 2, 0)).toBe(-0.5);
      expect(await second('sheet', 0, 0)).toBe(45352);
      expect(clock).toHaveBeenCalledTimes(2);
      expect(await calculator.value('sheet', 4, 0)).toBe(3);
      expect(await calculator.value('sheet', 4, 0)).toBe(3);
      expect(readCell.mock.calls.filter(([, row]) => row === 4)).toHaveLength(budget ? 1 : 2);
    },
  );

  it('recalculates imported clock formulas and exports them without stale XLSX caches', () => {
    const clock = vi.spyOn(Date, 'now').mockReturnValue(noon);
    try {
      const { file } = fromSheetJS({
        SheetNames: ['Clock'],
        Sheets: {
          Clock: {
            '!ref': 'A1:C1',
            A1: { t: 'n', f: 'TODAY()', v: 100 },
            B1: { t: 'n', f: 'NOW()', v: 100 },
            C1: { t: 'n', f: 'B1-A1', v: 0 },
          },
        },
      });
      const reader = new FileReader(file);
      const range = reader.getSheetById(file.sheets[0].id)!.range('A1:C1');
      expect(range.getValues()).toEqual([[45351, 45351.5, 0.5]]);
      clock.mockReturnValue(midnight);
      expect(range.getValues()).toEqual([[45351, 45351.5, 0.5]]);
      reader.dispose();
      const refreshed = new FileReader(file);
      expect(refreshed.getSheetById(file.sheets[0].id)!.range('A1:C1').getValues()).toEqual([
        [45352, 45352, 0],
      ]);
      refreshed.dispose();
      const { workbook } = toSheetJS(file);
      expect(workbook.Sheets.Clock.A1.f).toBe('TODAY()');
      expect(workbook.Sheets.Clock.B1.f).toBe('NOW()');
      expect(workbook.Sheets.Clock.B1.v).toBeUndefined();
    } finally {
      clock.mockRestore();
    }
  });
});

describe('workbook date system', () => {
  it.each(['1900', '1904'] as const)(
    'imports and re-exports independently recalculated month formulas in %s mode',
    async (system) => {
      const input = XLSX.read(
        readFileSync(
          new URL(
            `../benchmarks/formula-reader-month-shift-${system}-2026-12-02.recalculated.xlsx`,
            import.meta.url,
          ),
        ),
        { type: 'buffer', xlfn: true },
      );
      const file = fromSheetJS(input).file;
      expect(file.dateSystem).toBe(system);
      const book = await new Workbook(file).ready();
      try {
        const sheet = book.getSheets()[0];
        await sheet.range('D1').setValues([['invalidate imported caches']]);
        const cases =
          system === '1900'
            ? [
                ['EDATE("2023-01-31",1)', 44985],
                ['EOMONTH(45350.75,0)', 45351],
              ]
            : [
                ['EDATE(30,1)', 59],
                ['EOMONTH(59,1)', 90],
              ];
        const source = input.Sheets.Semantics;
        const saved = await book.toJSON();
        const output = toSheetJS(saved).workbook;
        expect(!!output.Workbook?.WBProps?.date1904).toBe(system === '1904');
        for (const [expression, expected] of cases) {
          const key = Object.keys(source).find(
            (key) => /^C\d+$/.test(key) && source[key].v === expression,
          );
          expect(key).toBeDefined();
          const address = `B${key!.slice(1)}`;
          expect(await sheet.range(address).getValues()).toEqual([[expected]]);
          expect(output.Sheets.Semantics[address].f).toBe(expression);
        }
      } finally {
        await book.close();
      }
    },
  );

  it('recalculates an independently saved 1904 workbook after imported caches expire', async () => {
    const input = XLSX.read(
      readFileSync(
        new URL(
          '../benchmarks/formula-reader-2026-10-23-dates-1904.recalculated.xlsx',
          import.meta.url,
        ),
      ),
      { type: 'buffer', xlfn: true },
    );
    expect(input.Workbook?.WBProps?.date1904).toBe(true);
    const file = fromSheetJS(input).file;
    expect(file.dateSystem).toBe('1904');
    const book = await new Workbook(file).ready();
    try {
      const sheet = book.getSheets()[0];
      await sheet.range('D1').setValues([['invalidate imported caches']]);
      for (const [expression, expected] of [
        ['DATE(2024,2,29)', 43889],
        ['YEAR(0)', 1904],
        ['DAY(0)', 1],
      ] as const) {
        const key = Object.keys(input.Sheets.Semantics).find(
          (key) => /^C\d+$/.test(key) && input.Sheets.Semantics[key].v === expression,
        )!;
        expect(key).toBeDefined();
        expect(await sheet.range('B' + key.slice(1)).getValues()).toEqual([[expected]]);
      }
    } finally {
      await book.close();
    }
  });
  it.each(date1904Corpus)('evaluates %s in 1904 mode', (expression, expected) => {
    const value = evaluateFormula(
      parseFormula(expression),
      ({ row, column }) => (column === 0 ? (formulaInputs[row] ?? null) : null),
      undefined,
      '1904',
    );
    expect(value).toEqual(expected);
  });

  it('preserves 1904 semantics across Worker, export reader, edit/undo and reopen', async () => {
    const corpusRange = `D1:D${date1904Corpus.length}`;
    const file = createWorkbookFile({
      sheets: [{ name: 'Semantics', rows: date1904Corpus.length, columns: 4 }],
    });
    file.dateSystem = '1904';
    let book = await new Workbook(file).ready();
    try {
      const sheet = book.getSheets()[0];
      await sheet
        .range('A1:A7')
        .setValues(formulaInputs.map((input) => [typeof input === 'object' ? null : input]));
      await sheet.range('A6').setFormulas([['1/0']]);
      await sheet
        .range(corpusRange)
        .setFormulas(date1904Corpus.map(([expression]) => [expression]));
      const expected = date1904Corpus.map(([, value]) => [value]);
      expect(await sheet.range(corpusRange).getValues()).toEqual(expected);
      await sheet.range('B1').setValues([[2024]]);
      await sheet.range('C1').setFormulas([['DATE(B1,2,29)']]);
      await sheet.range('C1').setStyle({ numberFormat: 'yyyy-mm-dd' });
      expect(await sheet.range('C1').getDisplayValues()).toEqual([['2024-02-29']]);
      await sheet.range('B1').setValues([[2025]]);
      expect(await sheet.range('C1').getDisplayValues()).toEqual([['2025-03-01']]);
      await book.undo();
      const saved = await book.toJSON();
      const reader = new FileReader(saved);
      try {
        expect(reader.getSheetById(sheet.id)!.range(corpusRange).getValues()).toEqual(expected);
        expect(reader.getSheetById(sheet.id)!.range('C1').getDisplayValues()).toEqual([
          ['2024-02-29'],
        ]);
      } finally {
        reader.dispose();
      }
      const output = toSheetJS(saved);
      expect(output.workbook.Workbook?.WBProps?.date1904).toBe(true);
      expect(fromSheetJS(output.workbook).file.dateSystem).toBe('1904');
      const id = book.id;
      await book.close();
      book = await openWorkbook(id);
      expect(await book.getSheets()[0].range(corpusRange).getValues()).toEqual(expected);
      expect(await book.getSheets()[0].range('C1').getValues()).toEqual([[43889]]);
    } finally {
      await book.close();
    }
  });
});
