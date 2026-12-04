import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { fromSheetJS, toSheetJS, toXlsxFormula } from '@opensheetjs/adapter-sheetjs';
import { Workbook } from '@opensheetjs/core';
import { formulaCorpus } from './fixtures/formula-corpus.js';

it('reports independently observed lookup interoperability risks on import and export', () => {
  const bytes = readFileSync(
    new URL('../benchmarks/lookup-error-reader-2026-11-22.source.xlsx', import.meta.url),
  );
  const input = XLSX.read(bytes, { type: 'buffer', sheetStubs: true, bookFiles: true });
  const imported = fromSheetJS(input);
  expect(imported.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_LOOKUP_IMPORT_INTEROP',
      action: 'approximated',
      address: 'D1',
      count: 12,
    }),
  );
  expect(() => fromSheetJS(input, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
  const exported = toSheetJS(imported.file);
  expect(exported.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_LOOKUP_EXPORT_INTEROP',
      action: 'approximated',
      address: 'D1',
      count: 12,
    }),
  );
  expect(exported.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_LOOKUP_IMPORT_INTEROP', count: 12 }),
  );
  expect(() => toSheetJS(imported.file, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('recognizes function calls rather than similar names or quoted text', () => {
  const expressions = [
    'MATCH(1,A1:A2,0)',
    '_xlfn.VLOOKUP(1,A1:B2,2,0)',
    'IF(TRUE,MATCH(1,A1:A2,0),0)',
    'HLOOKUP(1,A1:B2,2,0)',
    '"HLOOKUP("',
    'NOTHLOOKUP(1)',
    '"MATCH("',
    "'MATCH('!A1",
    'MISMATCH(1)',
    '汉MATCH(1)',
    '𝒜MATCH(1)',
    '\\MATCH(1)',
    'XLOOKUP(1,A1:A2,B1:B2)',
    '"XLOOKUP("',
    'MYXLOOKUP(1)',
    '"VLOOKUP("',
  ];
  const sheet = XLSX.utils.aoa_to_sheet(expressions.map(() => [0]));
  for (const [index, expression] of expressions.entries())
    sheet[`A${index + 1}`] = { t: 'n', f: expression, v: 0 };
  const imported = fromSheetJS(XLSX.utils.book_new(sheet, 'Functions'));
  expect(imported.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_LOOKUP_IMPORT_INTEROP', count: 5, address: 'A1' }),
  );
  expect(toSheetJS(imported.file).report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_LOOKUP_EXPORT_INTEROP', count: 5, address: 'A1' }),
  );
});

it('preserves empty XLOOKUP arguments through XLSX and recalculation', async () => {
  const formula = '_xlfn.XLOOKUP(2,A1:A3,B1:B3,,,-1)';
  const sheet = XLSX.utils.aoa_to_sheet([
    [1, 10, 99],
    [2, 20],
    [2, 21],
  ]);
  sheet.C1 = { t: 'n', f: formula, v: 99 };
  const imported = fromSheetJS(XLSX.utils.book_new(sheet, 'Lookup'));
  const bytes = XLSX.write(toSheetJS(imported.file).workbook, { type: 'buffer', bookType: 'xlsx' });
  const saved = XLSX.read(bytes, { type: 'buffer', xlfn: true });
  expect(saved.Sheets.Lookup.C1.f).toBe(formula);
  const book = await new Workbook(fromSheetJS(saved).file).ready();
  try {
    const [lookup] = book.getSheets();
    await lookup.range('B3').setValues([[22]]);
    expect(await lookup.range('C1').getValues()).toEqual([[22]]);
  } finally {
    await book.deleteStorage();
  }
});

it.each([
  ['XLOOKUP(2,A1:A3,B1:B3,,,)', '_xlfn.XLOOKUP(2,A1:A3,B1:B3)'],
  ['XLOOKUP(2,A1:A3,B1:B3,,0, )', '_xlfn.XLOOKUP(2,A1:A3,B1:B3,,0)'],
  ['XLOOKUP(2,A1:A3,B1:B3,"",,)', '_xlfn.XLOOKUP(2,A1:A3,B1:B3,"")'],
  ['XLOOKUP(2,A1:A3,B1:B3,,,-1)', '_xlfn.XLOOKUP(2,A1:A3,B1:B3,,,-1)'],
  [
    `IF(TRUE,XLOOKUP(XLOOKUP(1,A1:A3,B1:B3,,,),A1:A3,'X,)'!B1:B3,,,),"XLOOKUP(,,)")`,
    `IF(TRUE,_xlfn.XLOOKUP(_xlfn.XLOOKUP(1,A1:A3,B1:B3),A1:A3,'X,)'!B1:B3),"XLOOKUP(,,)")`,
  ],
  ['XLOOKUP(2,A1:A3,,,,)', '_xlfn.XLOOKUP(2,A1:A3,,,,)'],
  ['XLOOKUP(2,A1:A3,B1:B3,0,0,0,)', '_xlfn.XLOOKUP(2,A1:A3,B1:B3,0,0,0,)'],
  ['XLOOKUP(2,{1,2},{3,4},)', '_xlfn.XLOOKUP(2,{1,2},{3,4},)'],
  ['XMATCH(2,A1:A3,0,)', '_xlfn.XMATCH(2,A1:A3,0)'],
  ['_xlfn.xmatch (2,A1:A3,, )', '_xlfn.XMATCH (2,A1:A3)'],
  ['XMATCH(2,A1:A3,,-1)', '_xlfn.XMATCH(2,A1:A3,,-1)'],
  [
    `IF(TRUE,XMATCH(XLOOKUP(2,A1:A3,B1:B3,,,),'X,)'!A1:A3,,),"XMATCH(,,)")`,
    `IF(TRUE,_xlfn.XMATCH(_xlfn.XLOOKUP(2,A1:A3,B1:B3),'X,)'!A1:A3),"XMATCH(,,)")`,
  ],
  ['XMATCH(2,,,)', '_xlfn.XMATCH(2,,,)'],
  ['XMATCH(2,A1:A3,0,0,)', '_xlfn.XMATCH(2,A1:A3,0,0,)'],
  ['XMATCH(2,{1,2},,)', '_xlfn.XMATCH(2,{1,2},,)'],
])('exports lookup arguments in %s', (expression, expected) => {
  expect(toXlsxFormula(expression)).toBe(expected);
  expect(toXlsxFormula(expected)).toBe(expected);
});

it('pins the reader results before and after canonicalizing XLOOKUP export', () => {
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'lookup-omitted-options');
  const load = (name: string) => readFileSync(new URL(`../benchmarks/${name}`, import.meta.url));
  const read = (name: string, sha: string) => {
    const bytes = load(name);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(sha);
    return XLSX.read(bytes, { xlfn: true, sheetStubs: true }).Sheets.Semantics;
  };
  for (const kind of ['omitted', 'export']) {
    const report = JSON.parse(load(`formula-reader-xlookup-${kind}-2026-12-05.json`).toString());
    const original = read(report.sourceWorkbook, report.sourceSha256);
    const recalculated = read(report.recalculatedWorkbook, report.recalculatedSha256);
    expect(report.observations).toHaveLength(cases.length);
    for (const [index, [expression, expected]] of cases.entries()) {
      const address = `B${index + 1}`;
      const sourceFormula = kind === 'export' ? toXlsxFormula(expression) : `_xlfn.${expression}`;
      const actual = kind === 'omitted' && index === 1 ? { error: '#VALUE!' } : expected;
      const cell = recalculated[address];
      expect(original[address].f).toBe(sourceFormula);
      expect(original[address].v).toBeUndefined();
      expect(cell.t === 'e' ? { error: cell.w } : cell.v).toEqual(actual);
      expect(report.observations[index]).toMatchObject({
        expression,
        expected,
        actual,
        agrees: kind === 'export' || index !== 1,
      });
    }
  }
});
