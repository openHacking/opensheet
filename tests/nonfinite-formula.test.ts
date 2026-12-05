import { expect, it } from 'vitest';
import { createWorkbook, openWorkbook } from '@opensheetjs/core';
import { evaluateFormula, offsetFormula, parseFormula, printFormula } from '@opensheetjs/formula';
import { toSheetJS, toXlsxFormula } from '@opensheetjs/adapter-sheetjs';

it('preserves overflow errors and lazy branches when formulas are rewritten', () => {
  expect(printFormula(parseFormula('1e309'))).toBe('#NUM!');
  const formula = offsetFormula('IF(FALSE,1e309,A1)', 1, 0);
  expect(formula).toContain('#NUM!');
  expect(formula).not.toContain('INFINITY');
  expect(evaluateFormula(parseFormula(formula), () => 9)).toBe(9);
  const caught = offsetFormula('IFERROR(1e309,A1)', 1, 0);
  expect(evaluateFormula(parseFormula(caught), () => 9)).toBe(9);
});

it('spells overflow as an XLSX error without changing text, references or finite numbers', () => {
  const cases = [
    ['MIN(.1E+310,2)', 'MIN(#NUM!,2)'],
    ['MAX(-9e308,2)', 'MAX(-#NUM!,2)'],
    ['1e309%', '#NUM!%'],
    ['IFERROR(1e309,7)', 'IFERROR(#NUM!,7)'],
    ['IF(FALSE,1e309,3)', 'IF(FALSE,#NUM!,3)'],
    ['IFERROR(1e309,A1)&"1e309"', 'IFERROR(#NUM!,A1)&"1e309"'],
    ["'1e309'!A1+1e309", "'1e309'!A1+#NUM!"],
    ['_rate_1e309+1e309', '_rate_1e309+#NUM!'],
    ['1e309!A1', '1e309!A1'],
    ['Table1[1e309]+1e309', 'Table1[1e309]+1e309'],
    ['IFERROR(1e309,', 'IFERROR(1e309,'],
    ['1.79e308+1e-1000', '1.79e308+1e-1000'],
    ['9'.repeat(309), '#NUM!'],
  ];
  for (const [original, expected] of cases) {
    expect(toXlsxFormula(original), original).toBe(expected);
    expect(toXlsxFormula(expected), expected).toBe(expected);
  }
});

it('retains overflow handling through copy, structural edits, undo and reopen', async () => {
  let book = await createWorkbook({ sheets: [{ name: 'Data', rows: 5, columns: 2 }] });
  try {
    let sheet = book.getSheets()[0];
    await sheet.range('A1:A2').setValues([[5], [9]]);
    await sheet.range('B1').setFormulas([['IFERROR(1e309,A1)']]);
    expect(await sheet.range('B1').getValues()).toEqual([[5]]);
    await sheet.range('B2').setFormulas([['IFERROR(1e309^2^3,9)']]);
    const file = await book.toJSON();
    const converted = toSheetJS(file);
    expect(converted.workbook.Sheets.Data.B1.f).toBe('IFERROR(#NUM!,A1)');
    expect(converted.workbook.Sheets.Data.B2.f).toBe('IFERROR((#NUM!^(2^3)),9)');
    expect(converted.report.issues).toContainEqual(
      expect.objectContaining({ code: 'EXPORT_FORMULA_PRECEDENCE_NORMALIZED', address: 'B2' }),
    );
    expect((await sheet.range('B1').getFormulas())[0][0]).toContain('1e309');
    await sheet.range('B1').copyTo('B2');
    expect(await sheet.range('B2').getValues()).toEqual([[9]]);
    expect((await sheet.range('B2').getFormulas())[0][0]).toContain('#NUM!');
    await sheet.insertRows(0);
    expect(await sheet.range('B3').getValues()).toEqual([[9]]);
    await book.undo();
    expect(await sheet.range('B2').getValues()).toEqual([[9]]);
    await book.redo();
    const id = book.id;
    await book.close();
    book = await openWorkbook(id, { cacheBytes: 0 });
    sheet = book.getSheets()[0];
    expect(await sheet.range('B3').getValues()).toEqual([[9]]);
    expect((await sheet.range('B3').getFormulas())[0][0]).toContain('#NUM!');
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});
