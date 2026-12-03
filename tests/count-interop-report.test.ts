import { expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { fromSheetJS, toSheetJS } from '@opensheetjs/adapter-sheetjs';

function workbook(expressions: string[]) {
  const sheet = XLSX.utils.aoa_to_sheet(expressions.map(() => [0]));
  expressions.forEach((expression, i) => {
    sheet[`A${i + 1}`] = { t: 'z', f: expression };
  });
  return XLSX.utils.book_new(sheet, 'Counts');
}

it('reports COUNT references on import and export and rejects them in strict mode', () => {
  const input = workbook([
    'COUNT(1,"2",TRUE)',
    'COUNT($B$1)',
    "IF(TRUE,_xlfn.COUNT('Other sheet'!B1:B7),0)",
    'COUNT(((B2)))+COUNT(B3)',
    'COUNT(ImportedRange)',
    'COUNT(B:B)',
    'COUNT(B1+1)',
    '"COUNT(B1)"',
    "'COUNT(B1)'!B1",
    'COUNTIF(B1:B7,1)',
    'COUNTA(B1:B7)',
    'IGNORECOUNT(B1)',
    '汉COUNT(B1)',
    '𝒜COUNT(B1)',
    '\\COUNT(B1)',
  ]);
  const imported = fromSheetJS(input);
  expect(imported.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_COUNT_IMPORT_INTEROP',
      action: 'approximated',
      address: 'A2',
      count: 5,
    }),
  );
  expect(() => fromSheetJS(workbook(['COUNT(B1:B2)']), { unsupported: 'strict' })).toThrow(
    expect.objectContaining({
      code: 'UNSUPPORTED_FEATURE',
      details: expect.objectContaining({
        issues: expect.arrayContaining([
          expect.objectContaining({ code: 'XLSX_COUNT_IMPORT_INTEROP' }),
        ]),
      }),
    }),
  );
  const exported = toSheetJS(imported.file);
  expect(exported.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_COUNT_EXPORT_INTEROP',
      action: 'approximated',
      address: 'A2',
      count: 5,
    }),
  );
  expect(exported.workbook.Sheets.Counts.A2.f).toBe('COUNT($B$1)');
  expect(() => toSheetJS({ ...imported.file, extensions: {} }, { unsupported: 'strict' })).toThrow(
    expect.objectContaining({
      code: 'UNSUPPORTED_FEATURE',
      details: expect.objectContaining({
        issues: expect.arrayContaining([
          expect.objectContaining({ code: 'XLSX_COUNT_EXPORT_INTEROP' }),
        ]),
      }),
    }),
  );
});

it('does not report COUNT coercion for literal arguments or quoted lookalikes', () => {
  const imported = fromSheetJS(workbook(['COUNT(1,"2",TRUE)', '"COUNT(B1)"']), {
    unsupported: 'strict',
  });
  expect(toSheetJS(imported.file).report.issues.map((issue) => issue.code)).toEqual([
    'RECALC_REQUIRED',
  ]);
});
