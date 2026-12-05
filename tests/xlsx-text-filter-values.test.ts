import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { fromSheetJS, type SheetJSWorkbook } from '@opensheetjs/adapter-sheetjs';
import {
  parseXlsxCustomFilter,
  xlsxCustomFilter,
} from '../packages/adapter-sheetjs/src/xlsx-filter-values.js';

it('preserves literal predicates and their wildcard escapes in both directions', () => {
  for (const [operator, comparison, pattern] of [
    ['contains', 'equal', '*A~*~?~~*'],
    ['notContains', 'notEqual', '*A~*~?~~*'],
    ['startsWith', 'equal', 'A~*~?~~*'],
    ['endsWith', 'equal', '*A~*~?~~'],
  ] as const) {
    const value = 'A*?~';
    expect(xlsxCustomFilter({ column: 0, operator, value })).toEqual({
      operator: comparison,
      value: pattern,
    });
    expect(parseXlsxCustomFilter(comparison, pattern)).toEqual({ operator, value });
  }
  expect(parseXlsxCustomFilter('equal', '42*')).toEqual({ operator: 'startsWith', value: '42' });
  const limit = '~'.repeat(1000);
  expect(parseXlsxCustomFilter('equal', `*${'~~'.repeat(1000)}*`)).toEqual({
    operator: 'contains',
    value: limit,
  });
});

it('leaves unrepresentable wildcard expressions and unsafe literals outside the mapping', () => {
  for (const value of ['*', '**', '**North', 'Nor*th*', 'Q?', '*~x*', '*a*\n', '*_x000A_*'])
    expect(parseXlsxCustomFilter('equal', value), value).toBeUndefined();
  expect(parseXlsxCustomFilter('notEqual', '*North')).toBeUndefined();
  expect(parseXlsxCustomFilter('equal', `*${'a'.repeat(1001)}*`)).toBeUndefined();
  for (const value of ['', 'a\r', '_x000A_', '\ud800'])
    expect(xlsxCustomFilter({ column: 0, operator: 'contains', value }), value).toBeUndefined();
});

it('keeps exact comparisons typed and distinguishes escaped from active wildcards', () => {
  for (const [operator, comparison, value, literal] of [
    ['eq', 'equal', 42, '42'],
    ['neq', 'notEqual', -0.00125, '-0.00125'],
    ['eq', 'equal', 'North', 'North'],
    ['neq', 'notEqual', 'A*?~', 'A~*~?~~'],
    ['eq', 'equal', '*', '~*'],
  ] as const) {
    expect(xlsxCustomFilter({ column: 0, operator, value })).toEqual({
      operator: comparison,
      value: literal,
    });
    expect(parseXlsxCustomFilter(comparison, literal)).toEqual({ operator, value });
  }
  expect(parseXlsxCustomFilter('notEqual', '-1.25E-3')).toEqual({
    operator: 'neq',
    value: -0.00125,
  });
  for (const value of ['1e999', ' 42 ', 'TRUE', '', '\ud800', 'A?B'])
    expect(parseXlsxCustomFilter('equal', value), value).toBeUndefined();
  for (const value of ['0042', 'true', '', true])
    expect(xlsxCustomFilter({ column: 0, operator: 'neq', value })).toBeUndefined();
});

it('reads the default XLSX equality operator and discloses the compatibility loss', () => {
  const bytes = readFileSync('benchmarks/xlsx-text-filter-2026-12-05/source.xlsx');
  const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  const entry = input.files!['xl/worksheets/sheet2.xml'];
  const xml = new TextDecoder().decode(entry.content);
  expect(xml).toContain('<customFilter val="North*" operator="equal"/>');
  entry.content = new TextEncoder().encode(
    xml.replace('<customFilter val="North*" operator="equal"/>', '<customFilter val="North*"/>'),
  );
  const { file, report } = fromSheetJS(input);
  expect(file.sheets[1].filter).toMatchObject({
    criteria: [{ column: 0, operator: 'startsWith', value: 'North' }],
  });
  expect(report.issues).toContainEqual(
    expect.objectContaining({
      sheetId: file.sheets[1].id,
      code: 'XLSX_WORKSHEET_FILTER_IMPORTED',
      action: 'approximated',
    }),
  );
  expect(() => fromSheetJS(input, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});
