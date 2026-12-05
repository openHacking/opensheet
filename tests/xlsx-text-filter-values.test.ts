import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { fromSheetJS, type SheetJSWorkbook } from '@opensheetjs/adapter-sheetjs';
import {
  parseXlsxTextFilter,
  xlsxTextFilter,
} from '../packages/adapter-sheetjs/src/xlsx-filter-values.js';

it('preserves literal predicates and their wildcard escapes in both directions', () => {
  for (const [operator, comparison, pattern] of [
    ['contains', 'equal', '*A~*~?~~*'],
    ['notContains', 'notEqual', '*A~*~?~~*'],
    ['startsWith', 'equal', 'A~*~?~~*'],
    ['endsWith', 'equal', '*A~*~?~~'],
  ] as const) {
    const value = 'A*?~';
    expect(xlsxTextFilter({ column: 0, operator, value })).toEqual({
      operator: comparison,
      value: pattern,
    });
    expect(parseXlsxTextFilter(comparison, pattern)).toEqual({ operator, value });
  }
  expect(parseXlsxTextFilter('equal', '42*')).toEqual({ operator: 'startsWith', value: '42' });
  const limit = '~'.repeat(1000);
  expect(parseXlsxTextFilter('equal', `*${'~~'.repeat(1000)}*`)).toEqual({
    operator: 'contains',
    value: limit,
  });
});

it('leaves unrepresentable wildcard expressions and unsafe literals outside the mapping', () => {
  for (const value of ['*', '**', '**North', 'Nor*th*', 'Q?', '*~x*', '*a*\n', '*_x000A_*'])
    expect(parseXlsxTextFilter('equal', value), value).toBeUndefined();
  expect(parseXlsxTextFilter('notEqual', '*North')).toBeUndefined();
  expect(parseXlsxTextFilter('equal', `*${'a'.repeat(1001)}*`)).toBeUndefined();
  for (const value of ['', 'a\r', '_x000A_', '\ud800'])
    expect(xlsxTextFilter({ column: 0, operator: 'contains', value }), value).toBeUndefined();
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
