import { decodeWorkbookFile } from '../packages/core/src/file-codec.js';
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { describe, it, expect, vi } from 'vitest';
import * as XLSX from 'xlsx';
import {
  fromSheetJS,
  fromSheetJSWithRules,
  fromSheetJSWithValidation,
  toSheetJS,
  toXlsxFormula,
  writeXlsx,
  unsupportedXlsxSheetName,
  type SheetJSWorkbook,
} from '@opensheetjs/adapter-sheetjs';
import {
  createWorkbook,
  createWorkbookFile,
  FileReader,
  OpenSheetError,
  Workbook,
  type ConditionalRule,
  type ValidationEntry,
} from '@opensheetjs/core';
import { exportPrint, exportRange, parseDelimited, stringifyDelimited } from '@opensheetjs/formats';
import { FormulaCalculation } from '../packages/core/src/calculation.js';
import { mayDifferInPowerPrecedence } from '../packages/adapter-sheetjs/src/formula.js';
import { buildSheetJS } from '../packages/adapter-sheetjs/src/export.js';
import { conditionalFormula } from '../packages/adapter-sheetjs/src/conditional-formula.js';
import { planConditionalImport } from '../packages/adapter-sheetjs/src/conditional-import.js';
import { planValidationImport } from '../packages/adapter-sheetjs/src/validation-import.js';
import { evaluateFormula, parseFormula } from '@opensheetjs/formula';
import { parseSpreadsheetFormula } from '../packages/formula/src/parser.js';
import { formulaCorpus } from './fixtures/formula-corpus.js';

it('restores formula view with hidden gridlines and freezes in the same XLSX view', () => {
  const bytes = readFileSync('benchmarks/xlsx-worksheet-formula-view-2026-12-20/source.xlsx');
  const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true, sheetStubs: true });
  const { file, report } = fromSheetJSWithRules(input);
  expect(file.sheets[0]).toMatchObject({
    showFormulas: true,
    showGridLines: false,
    freeze: { rows: 1, columns: 1 },
  });
  expect(file.sheets[1].showFormulas).toBeUndefined();
  const printed = exportPrint(file, { sheetId: file.sheets[0].id });
  expect(printed.text).toMatch(/data-cell="B2"[^>]*>1286<\/div>/);
  expect(printed.text).toMatch(/data-cell="C2"[^>]*>=literal<\/div>/);
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_FORMULA_VIEW_IMPORTED', action: 'preserved' }),
  );
  const output = XLSX.read(writeXlsx(file, XLSX).bytes, { bookFiles: true });
  expect(fromSheetJSWithRules(output).file.sheets[0]).toMatchObject({
    showFormulas: true,
    showGridLines: false,
    freeze: { rows: 1, columns: 1 },
  });
  const part = input.files!['xl/worksheets/sheet1.xml'];
  part.content = new TextEncoder().encode(
    new TextDecoder().decode(part.content).replace('showFormulas="1"', 'showFormulas="no"'),
  );
  const invalid = fromSheetJSWithRules(input);
  expect(invalid.file.sheets[0].showFormulas).toBeUndefined();
  expect(invalid.file.sheets[0].showGridLines).toBe(false);
  expect(invalid.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_FORMULA_VIEW_DROPPED', action: 'dropped' }),
  );
  const saved = readFileSync('benchmarks/xlsx-worksheet-formula-view-2026-12-20/edited-calc.xlsx');
  const calc = fromSheetJSWithRules(XLSX.read(saved, { bookFiles: true })).file;
  expect(calc.sheets[0]).toMatchObject({ showGridLines: false, freeze: { rows: 1, columns: 1 } });
  expect(calc.sheets[0].showFormulas).toBeUndefined();
});

it('reports formula view loss when worksheet XML cannot be written', () => {
  const file = createWorkbookFile();
  file.sheets[0].showFormulas = true;
  const strict = { unsupported: 'strict' } as const;
  expect(
    fromSheetJSWithRules(
      XLSX.read(writeXlsx(file, XLSX, strict).bytes, { bookFiles: true }),
      strict,
    ).file.sheets[0].showFormulas,
  ).toBe(true);
  expect(() => toSheetJS(file, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
  };
  expect(writeXlsx(file, compressed).report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_FORMULA_VIEW_NOT_EXPORTED',
      action: 'dropped',
    }),
  );
  expect(() => writeXlsx(file, compressed, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});

it('retains visible, hidden and very hidden sheets through both XLSX export paths', () => {
  const source = readFileSync('benchmarks/xlsx-worksheet-visibility-2026-12-20/source.xlsx');
  const options = { sheetStubs: true, bookFiles: true };
  const strict = { unsupported: 'strict' } as const;
  const { file, report } = fromSheetJS(XLSX.read(source, options), strict);
  expect(file.sheets.map(({ name, hidden, veryHidden }) => [name, hidden, veryHidden])).toEqual([
    ['Rates', true, true],
    ['Report', false, undefined],
    ['Notes', true, undefined],
  ]);
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_VERY_HIDDEN_SHEET_IMPORTED', action: 'preserved' }),
  );
  const object = toSheetJS(file);
  const binary = writeXlsx(file, XLSX);
  expect(object.workbook.Workbook.Sheets.map((sheet: { Hidden: number }) => sheet.Hidden)).toEqual([
    2, 0, 1,
  ]);
  for (const converted of [object, binary])
    expect(converted.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_VERY_HIDDEN_SHEET_EXPORTED', action: 'preserved' }),
    );
  for (const input of [object.workbook, XLSX.read(binary.bytes, options)]) {
    const imported = fromSheetJS(input, strict).file;
    expect(imported.sheets[0]).toMatchObject({ hidden: true, veryHidden: true });
    const reader = new FileReader(imported);
    try {
      expect(reader.getSheetById(imported.sheets[1].id)?.range('B2').getValues()).toEqual([[34]]);
    } finally {
      reader.dispose();
    }
  }
  const clean = createWorkbookFile({ sheets: [{ name: 'Rates' }, { name: 'Report' }] });
  Object.assign(clean.sheets[0], { hidden: true, veryHidden: true });
  expect(toSheetJS(clean, strict).workbook.Workbook.Sheets[0].Hidden).toBe(2);
  const strictExport = writeXlsx(clean, XLSX, strict);
  expect(
    fromSheetJS(XLSX.read(strictExport.bytes, options), strict).file.sheets[0].veryHidden,
  ).toBe(true);

  const saved = readFileSync('benchmarks/xlsx-worksheet-visibility-2026-12-20/edited-calc.xlsx');
  const calc = fromSheetJS(XLSX.read(saved, options)).file;
  expect(calc.sheets[0].hidden).toBe(true);
  expect(calc.sheets[0].veryHidden).toBeUndefined();

  const parsed = XLSX.read(source, options);
  parsed.Workbook!.Sheets![1].Hidden = 2;
  expect(() => fromSheetJS(parsed, strict)).toThrow('At least one sheet must be visible');
});

it('round-trips zero visibility with frozen panes, gridlines and formula view', () => {
  const bytes = readFileSync('benchmarks/xlsx-worksheet-zero-view-2026-12-20/source.xlsx');
  const options = { bookFiles: true, sheetStubs: true };
  const input: SheetJSWorkbook = XLSX.read(bytes, options);
  const { file, report } = fromSheetJSWithRules(input);
  const view = { showZeros: false, showGridLines: false, freeze: { rows: 1, columns: 1 } };
  expect(file.sheets[0]).toMatchObject(view);
  expect(file.sheets[1].showZeros).toBeUndefined();
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_ZERO_VIEW_IMPORTED', action: 'preserved' }),
  );
  file.sheets[0].showFormulas = true;
  const printed = exportPrint(file, { sheetId: file.sheets[0].id });
  expect(printed.text).toMatch(/data-cell="B2"[^>]*>0<\/div>/);
  expect(printed.text).toMatch(/data-cell="B3"[^>]*>0<\/div>/);
  const output = writeXlsx(file, XLSX);
  expect(output.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_ZERO_VIEW_EXPORTED', action: 'preserved' }),
  );
  const reopened = fromSheetJSWithRules(XLSX.read(output.bytes, options)).file;
  expect(reopened.sheets[0]).toMatchObject({ ...view, showFormulas: true });
  expect(reopened.sheets[1].showZeros).toBeUndefined();

  const part = input.files!['xl/worksheets/sheet1.xml'];
  const xml = new TextDecoder().decode(part.content);
  const invalidView = xml.replace('showZeros="0"', 'showZeros="no"');
  const ambiguousView = xml.replace(
    '</sheetViews>',
    '<sheetView workbookViewId="1"/></sheetViews>',
  );
  for (const changed of [invalidView, ambiguousView]) {
    expect(changed).not.toBe(xml);
    part.content = new TextEncoder().encode(changed);
    const invalid = fromSheetJSWithRules(input);
    expect(invalid.file.sheets[0].showZeros).toBeUndefined();
    expect(invalid.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_ZERO_VIEW_DROPPED', action: 'dropped' }),
    );
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
    );
  }

  const saved = readFileSync('benchmarks/xlsx-worksheet-zero-view-2026-12-20/edited-calc.xlsx');
  const calc = fromSheetJSWithRules(XLSX.read(saved, options)).file;
  expect(calc.sheets[0]).toMatchObject(view);
  expect(calc.sheets[1].showZeros).toBe(false);
});

it('reports zero visibility loss on object-only and unsupported XLSX export paths', () => {
  const file = createWorkbookFile();
  file.sheets[0].showZeros = false;
  const strict = { unsupported: 'strict' } as const;
  expect(
    fromSheetJSWithRules(
      XLSX.read(writeXlsx(file, XLSX, strict).bytes, { bookFiles: true }),
      strict,
    ).file.sheets[0].showZeros,
  ).toBe(false);
  expect(() => toSheetJS(file, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
  };
  expect(writeXlsx(file, compressed).report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_ZERO_VIEW_NOT_EXPORTED', action: 'dropped' }),
  );
  expect(() => writeXlsx(file, compressed, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});

it('round-trips the worksheet zoom alongside other view flags and frozen panes', () => {
  const source = readFileSync('benchmarks/xlsx-worksheet-zoom-2026-12-20/source.xlsx');
  const options = { bookFiles: true, sheetStubs: true };
  const input: SheetJSWorkbook = XLSX.read(source, options);
  const { file, report } = fromSheetJSWithRules(input);
  const view = {
    zoomScale: 135,
    showRowColHeaders: false,
    showGridLines: false,
    freeze: { rows: 1, columns: 1 },
  };
  expect(file.sheets[0]).toMatchObject(view);
  expect(file.sheets.map((sheet) => sheet.zoomScale)).toEqual([135, 100, undefined]);
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_VIEW_ZOOM_IMPORTED', action: 'preserved' }),
  );
  const written = writeXlsx(file, XLSX);
  expect(written.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_VIEW_ZOOM_EXPORTED', action: 'preserved' }),
  );
  const converted = fromSheetJSWithRules(XLSX.read(written.bytes, options)).file;
  expect(converted.sheets[0]).toMatchObject(view);
  expect(converted.sheets.map((sheet) => sheet.zoomScale)).toEqual([135, 100, undefined]);

  const part = input.files!['xl/worksheets/sheet1.xml'];
  const xml = new TextDecoder().decode(part.content);
  const outsideEditorRange = xml.replace('zoomScale="135"', 'zoomScale="300"');
  const malformed = xml.replace('zoomScale="135"', 'zoomScale="1e2"');
  const ambiguous = xml.replace('</sheetViews>', '<sheetView workbookViewId="1"/></sheetViews>');
  for (const changed of [outsideEditorRange, malformed, ambiguous]) {
    expect(changed).not.toBe(xml);
    part.content = new TextEncoder().encode(changed);
    const invalid = fromSheetJSWithRules(input);
    expect(invalid.file.sheets[0].zoomScale).toBeUndefined();
    if (changed === outsideEditorRange) expect(invalid.file.sheets[0].freeze).toEqual(view.freeze);
    expect(invalid.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_VIEW_ZOOM_DROPPED', action: 'dropped' }),
    );
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
    );
  }
  const saved = readFileSync('benchmarks/xlsx-worksheet-zoom-2026-12-20/edited-calc.xlsx');
  const calc = fromSheetJSWithRules(XLSX.read(saved, options)).file;
  expect(calc.sheets.map((sheet) => sheet.zoomScale)).toEqual([160, 100, 100]);
  expect(calc.sheets[0].freeze).toEqual(view.freeze);
});

it('discloses worksheet zoom loss when the export path cannot write worksheet XML', () => {
  const file = createWorkbookFile();
  file.sheets[0].zoomScale = 100;
  const strict = { unsupported: 'strict' } as const;
  const written = writeXlsx(file, XLSX, strict);
  expect(
    fromSheetJSWithRules(XLSX.read(written.bytes, { bookFiles: true }), strict).file.sheets[0]
      .zoomScale,
  ).toBe(100);
  const lost = expect.objectContaining({ code: 'XLSX_VIEW_ZOOM_NOT_EXPORTED', action: 'dropped' });
  expect(toSheetJS(file).report.issues).toContainEqual(lost);
  expect(() => toSheetJS(file, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
  };
  expect(writeXlsx(file, compressed).report.issues).toContainEqual(lost);
  expect(() => writeXlsx(file, compressed, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});

it('round-trips worksheet screen headings with frozen panes and separate print headings', () => {
  const source = readFileSync('benchmarks/xlsx-worksheet-headings-2026-12-20/source.xlsx');
  const options = { bookFiles: true, sheetStubs: true };
  const input: SheetJSWorkbook = XLSX.read(source, options);
  const { file, report } = fromSheetJSWithRules(input);
  const view = { showRowColHeaders: false, showGridLines: false, freeze: { rows: 1, columns: 1 } };
  expect(file.sheets[0]).toMatchObject({
    ...view,
    printSettings: { appearance: { headings: true } },
  });
  expect(file.sheets[1].showRowColHeaders).toBeUndefined();
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_SCREEN_HEADERS_IMPORTED', action: 'preserved' }),
  );
  const printed = exportPrint(file, { sheetId: file.sheets[0].id }).text;
  expect(printed).toContain('data-print-heading="row"');
  expect(printed).toContain('data-print-heading="column"');
  file.sheets[0].showFormulas = true;
  file.sheets[0].showZeros = false;
  const written = writeXlsx(file, XLSX);
  expect(written.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_SCREEN_HEADERS_EXPORTED', action: 'preserved' }),
  );
  const converted = fromSheetJSWithRules(XLSX.read(written.bytes, options)).file;
  expect(converted.sheets[0]).toMatchObject({ ...view, showFormulas: true, showZeros: false });
  expect(converted.sheets[1].showRowColHeaders).toBeUndefined();
  const part = input.files!['xl/worksheets/sheet1.xml'];
  const xml = new TextDecoder().decode(part.content);
  for (const changed of [
    xml.replace('showRowColHeaders="0"', 'showRowColHeaders="no"'),
    xml.replace('</sheetViews>', '<sheetView workbookViewId="1"/></sheetViews>'),
  ]) {
    expect(changed).not.toBe(xml);
    part.content = new TextEncoder().encode(changed);
    const invalid = fromSheetJSWithRules(input);
    expect(invalid.file.sheets[0].showRowColHeaders).toBeUndefined();
    expect(invalid.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_SCREEN_HEADERS_DROPPED', action: 'dropped' }),
    );
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
    );
  }
  const saved = readFileSync('benchmarks/xlsx-worksheet-headings-2026-12-20/edited-calc.xlsx');
  const calc = fromSheetJSWithRules(XLSX.read(saved, options)).file;
  expect(calc.sheets[0]).toMatchObject({
    ...view,
    printSettings: { appearance: { headings: true } },
  });
  expect(calc.sheets[1].showRowColHeaders).toBe(false);
});

it('reports screen heading loss when the export path cannot write worksheet XML', () => {
  const file = createWorkbookFile();
  file.sheets[0].showRowColHeaders = false;
  const strict = { unsupported: 'strict' } as const;
  const exported = writeXlsx(file, XLSX, strict);
  expect(
    fromSheetJSWithRules(XLSX.read(exported.bytes, { bookFiles: true }), strict).file.sheets[0]
      .showRowColHeaders,
  ).toBe(false);
  const lost = expect.objectContaining({
    code: 'XLSX_SCREEN_HEADERS_NOT_EXPORTED',
    action: 'dropped',
  });
  expect(toSheetJS(file).report.issues).toContainEqual(lost);
  expect(() => toSheetJS(file, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
  };
  expect(writeXlsx(file, compressed).report.issues).toContainEqual(lost);
  expect(() => writeXlsx(file, compressed, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});

it('round-trips worksheet gridline visibility alongside frozen panes and print gridlines', () => {
  const bytes = readFileSync('benchmarks/xlsx-worksheet-gridlines-2026-12-20/source.xlsx');
  const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  const { file, report } = fromSheetJSWithRules(input);
  expect(file.sheets[0]).toMatchObject({
    showGridLines: false,
    freeze: { rows: 1, columns: 1 },
    printSettings: { appearance: { gridLines: true } },
  });
  expect(file.sheets[1].showGridLines).toBeUndefined();
  expect(report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_GRIDLINES_IMPORTED',
      action: 'preserved',
    }),
  );
  const exported = writeXlsx(file, XLSX);
  const restored = fromSheetJSWithRules(XLSX.read(exported.bytes, { bookFiles: true })).file;
  expect(restored.sheets[0]).toMatchObject({
    showGridLines: false,
    freeze: { rows: 1, columns: 1 },
    printSettings: { appearance: { gridLines: true } },
  });
  const calcBytes = readFileSync('benchmarks/xlsx-worksheet-gridlines-2026-12-20/edited-calc.xlsx');
  const calc = fromSheetJSWithRules(XLSX.read(calcBytes, { bookFiles: true }));
  expect(calc.file.sheets[0]).toMatchObject({
    showGridLines: false,
    freeze: { rows: 1, columns: 1 },
    printSettings: { appearance: { gridLines: true } },
  });
  const part = input.files!['xl/worksheets/sheet1.xml'];
  part.content = new TextEncoder().encode(
    new TextDecoder().decode(part.content).replace('showGridLines="0"', 'showGridLines="no"'),
  );
  const invalid = fromSheetJSWithRules(input);
  expect(invalid.file.sheets[0].showGridLines).toBeUndefined();
  expect(invalid.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_GRIDLINES_DROPPED',
      action: 'dropped',
    }),
  );
});

it('reports worksheet gridline visibility loss on object-only and compressed exports', () => {
  const file = createWorkbookFile();
  file.sheets[0].showGridLines = false;
  const strict = { unsupported: 'strict' } as const;
  const xlsx = writeXlsx(file, XLSX, strict);
  expect(
    fromSheetJSWithRules(XLSX.read(xlsx.bytes, { bookFiles: true }), strict).file.sheets[0]
      .showGridLines,
  ).toBe(false);
  expect(() => toSheetJS(file, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
  };
  expect(writeXlsx(file, compressed).report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_GRIDLINES_NOT_EXPORTED',
      action: 'dropped',
    }),
  );
  expect(() => writeXlsx(file, compressed, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});

it('imports worksheet tab colors and preserves their coexistence with print setup', () => {
  const bytes = readFileSync('benchmarks/xlsx-sheet-tab-color-2026-12-20/source.xlsx');
  const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  const imported = fromSheetJSWithRules(input);
  expect(imported.file.sheets.map(({ tabColor }) => tabColor)).toEqual([
    '#7d2e68',
    '#7ba1ce',
    undefined,
  ]);
  expect(imported.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_TAB_COLOR_RESOLVED',
      action: 'approximated',
    }),
  );
  const xlsx = writeXlsx(imported.file, XLSX);
  expect(xlsx.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_TAB_COLOR_EXPORTED',
      action: 'preserved',
    }),
  );
  const output = fromSheetJSWithRules(XLSX.read(xlsx.bytes, { bookFiles: true })).file;
  expect(output.sheets.map(({ tabColor }) => tabColor)).toEqual(['#7d2e68', '#7ba1ce', undefined]);
  expect(output.sheets[0].printSettings?.scale).toBe('fit-page');
  const saved = readFileSync('benchmarks/xlsx-sheet-tab-color-2026-12-20/edited-calc.xlsx');
  const calc = fromSheetJSWithRules(XLSX.read(saved, { bookFiles: true }));
  expect(calc.file.sheets.map(({ name, tabColor }) => [name, tabColor])).toEqual([
    ['Stock', '#7ba1ce'],
    ['Reference', undefined],
    ['Fulfillment', '#105b98'],
  ]);
  expect(calc.file.sheets[2].printSettings?.scale).toBe('fit-page');

  const part = input.files!['xl/worksheets/sheet1.xml'];
  part.content = new TextEncoder().encode(
    new TextDecoder().decode(part.content).replace('rgb="FF7D2E68"', 'rgb="007D2E68" theme="4"'),
  );
  const ambiguous = fromSheetJSWithRules(input);
  expect(ambiguous.file.sheets[0].tabColor).toBeUndefined();
  expect(ambiguous.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_TAB_COLOR_DROPPED',
      action: 'dropped',
    }),
  );
});

it('reports tab color loss through the object-only or compressed XLSX path', () => {
  const file = createWorkbookFile();
  file.sheets[0].tabColor = '#105b98';
  const strict = { unsupported: 'strict' } as const;
  const xlsx = writeXlsx(file, XLSX, strict);
  expect(
    fromSheetJSWithRules(XLSX.read(xlsx.bytes, { bookFiles: true }), strict).file.sheets[0]
      .tabColor,
  ).toBe('#105b98');
  expect(() => toSheetJS(file, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
  };
  expect(writeXlsx(file, compressed).report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_TAB_COLOR_NOT_EXPORTED',
      action: 'dropped',
    }),
  );
  expect(() => writeXlsx(file, compressed, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});

it('preserves supported SUMPRODUCT formulas without an array-expression warning', () => {
  const formulas = [
    'SUMPRODUCT(B1:B2,C1:C2)',
    'SUMPRODUCT(SUM(B1:B2),2)',
    '"SUMPRODUCT(B1:B2*C1:C2)"',
  ];
  const input = {
    SheetNames: ['Sheet'],
    Sheets: {
      Sheet: {
        '!ref': 'A1:C2',
        A1: { t: 'n', v: 6, f: formulas[0] },
        A2: { t: 'n', v: 4, f: formulas[1] },
        B1: { t: 's', v: 'SUMPRODUCT(B1:B2*C1:C2)', f: formulas[2] },
        B2: { t: 'n', v: 2 },
        C1: { t: 'n', v: 5 },
        C2: { t: 'n', v: 3 },
      },
    },
  };
  const { file } = fromSheetJS(input, { unsupported: 'strict' });
  const exported = writeXlsx(file, XLSX);
  expect(exported.report.issues.map(({ code }) => code)).toEqual(['RECALC_REQUIRED']);
  const { Sheet } = XLSX.read(exported.bytes, { sheetStubs: true }).Sheets;
  expect([Sheet.A1.f, Sheet.A2.f, Sheet.B1.f]).toEqual(formulas);
});

it('recalculates the independent SUMPRODUCT fixture and reports array expressions', async () => {
  const prefix = 'benchmarks/formula-reader-sumproduct-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'sumproduct');
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  const arrayIndex = cases.findIndex(([formula]) => formula === 'SUMPRODUCT(G1:G3*H1:H3)');
  const arrayAddress = `B${arrayIndex + 1}`;
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const source = XLSX.read(bytes, { sheetStubs: true });
    const imported = fromSheetJS(source);
    expect(
      imported.report.issues.filter(({ code }) => code === 'XLSX_SUMPRODUCT_IMPORT_INTEROP'),
    ).toMatchObject([{ address: arrayAddress, action: 'approximated' }]);
    expect(imported.report.issues.map(({ code }) => code)).not.toContain(
      'UNSUPPORTED_FORMULA_FUNCTION',
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(OpenSheetError);

    const book = await new Workbook(imported.file).ready();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('D8').setValues([['Expire reader caches']]);
      expect(await sheet.range(`B1:B${cases.length}`).getValues()).toEqual(
        cases.map(([, value]) => [value]),
      );
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(
        exported.report.issues.filter(({ code }) => code === 'XLSX_SUMPRODUCT_EXPORT_INTEROP'),
      ).toMatchObject([{ address: arrayAddress, action: 'approximated' }]);
      const saved = XLSX.read(exported.bytes, { sheetStubs: true }).Sheets.Semantics;
      expect(cases.map((_, index) => saved[`B${index + 1}`].f)).toEqual(
        cases.map((_, index) => source.Sheets.Semantics[`B${index + 1}`].f),
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it('preserves integer formulas and recalculates the original and Calc-saved XLSX workbooks', async () => {
  const prefix = 'benchmarks/formula-reader-integer-arithmetic-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'integer-arithmetic');
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const input = XLSX.read(bytes, { sheetStubs: true, bookFiles: true });
    const source = input.Sheets.Semantics;
    const addresses = cases.map((_, index) => `B${index + 1}`);
    const expressions = addresses.map((address) => source[address].f);
    const imported = fromSheetJS(input, { unsupported: kind === 'source' ? 'strict' : 'report' });
    expect(imported.report.issues.map(({ code }) => code)).not.toContain(
      'UNSUPPORTED_FORMULA_FUNCTION',
    );
    if (kind === 'recalculated') {
      const negativeZero = cases.findIndex(([formula]) => formula === 'QUOTIENT(-1,2)');
      expect(source[addresses[negativeZero]].v).toBe(-0);
      expect(
        addresses.map((address) => {
          const cell = source[address];
          return cell.t === 'e' ? { error: cell.w } : cell.v === 0 ? 0 : cell.v;
        }),
      ).toEqual(evidence.observations.map(({ actual }: { actual: unknown }) => actual));
    }
    const book = await new Workbook(imported.file).ready();
    try {
      const [sheet] = book.getSheets();
      const output = sheet.range(`B1:B${cases.length}`);
      const expected = cases.map(([expression, result]) => [
        kind === 'recalculated' && expression === 'QUOTIENT(0.29999999999999993,0.1)' ? 3 : result,
      ]);
      expect(await output.getValues()).toEqual(expected);
      await sheet.range('D8').setValues([['Recalculate after an edit']]);
      expect(await output.getValues()).toEqual(expected);
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      const saved = XLSX.read(exported.bytes, { sheetStubs: true }).Sheets.Semantics;
      expect(addresses.map((address) => saved[address].f)).toEqual(expressions);
    } finally {
      await book.deleteStorage();
    }
  }
});

it('recalculates factorials and combinations from source and independently saved XLSX files', async () => {
  const prefix = 'benchmarks/formula-reader-combinatorics-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'combinatorics');
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  const addresses = cases.map((_, index) => `B${index + 1}`);
  const expected = cases.map(([, value]) => [value]);
  const flagged = addresses.filter((_, index) => cases[index][0].startsWith('COMBINA('));
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const workbook = XLSX.read(bytes, { xlfn: true, sheetStubs: true, bookFiles: true });
    const source = workbook.Sheets.Semantics;
    const expressions = addresses.map((address) => source[address].f);
    if (kind === 'recalculated') {
      expect(
        addresses.map((address) => {
          const cell = source[address];
          return cell.t === 'e' ? { error: cell.w } : cell.v;
        }),
      ).toEqual(evidence.observations.map(({ actual }: { actual: unknown }) => actual));
    }
    const imported = fromSheetJS(workbook);
    expect(imported.report.issues.map(({ code }) => code)).not.toContain(
      'UNSUPPORTED_FORMULA_FUNCTION',
    );
    expect(
      imported.report.issues.filter(({ code }) => code === 'XLSX_COMBINA_IMPORT_INTEROP'),
    ).toMatchObject([{ address: flagged[0], count: flagged.length, action: 'approximated' }]);
    expect(() => fromSheetJS(workbook, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [sheet] = book.getSheets();
      const output = sheet.range(`B1:B${cases.length}`);
      expect(await output.getValues()).toEqual(expected);
      await sheet.range('A2').setValues([['8']]);
      const updated = [...expected];
      updated[cases.findIndex(([expression]) => expression === 'FACT(A2)')] = [40320];
      expect(await output.getValues()).toEqual(updated);
      const native = await book.toNativeJSON();
      const exported = writeXlsx(native, XLSX);
      expect(
        exported.report.issues.filter(({ code }) => code === 'XLSX_COMBINA_EXPORT_INTEROP'),
      ).toMatchObject([{ address: flagged[0], count: flagged.length, action: 'approximated' }]);
      expect(() => writeXlsx(native, XLSX, { unsupported: 'strict' })).toThrow(
        'Strict compatibility check failed',
      );
      const saved = XLSX.read(exported.bytes, { xlfn: true, sheetStubs: true }).Sheets.Semantics;
      expect(addresses.map((address) => saved[address].f)).toEqual(expressions);
    } finally {
      await book.deleteStorage();
    }
  }
});

it('retains TYPE and ERROR.TYPE formulas and recalculates independently saved caches', async () => {
  const prefix = 'benchmarks/formula-reader-scalar-type-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'scalar-type');
  const addresses = cases.map((_, index) => `B${index + 1}`);
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const source = XLSX.read(bytes, { xlfn: true, sheetStubs: true, bookFiles: true });
    const sheet = source.Sheets.Semantics;
    if (kind === 'recalculated') {
      expect(
        addresses.map((address) => {
          const cell = sheet[address];
          return cell.t === 'e' ? { error: cell.w } : cell.v;
        }),
      ).toEqual(evidence.observations.map(({ actual }: { actual: unknown }) => actual));
    }
    const imported = fromSheetJS(source);
    expect(imported.report.issues.map(({ code }) => code)).not.toContain(
      'UNSUPPORTED_FORMULA_FUNCTION',
    );
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_TYPE_IMPORT_INTEROP', address: 'B2', count: 17 }),
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [data] = book.getSheets();
      const output = data.range(`B1:B${cases.length}`);
      expect(await output.getValues()).toEqual(cases.map(([, value]) => [value]));
      await data.range('A1').setValues([['TRUE']]);
      expect(await data.range('B2').getValues()).toEqual([[2]]);
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_TYPE_EXPORT_INTEROP', address: 'B2', count: 17 }),
      );
      const saved = XLSX.read(exported.bytes, { xlfn: true, sheetStubs: true }).Sheets.Semantics;
      expect(addresses.map((address) => saved[address].f)).toEqual(
        addresses.map((address) => sheet[address].f),
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it('preserves CHOOSE selections and omitted slots in independent XLSX files', async () => {
  const prefix = 'benchmarks/formula-reader-choose-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'choose');
  const addresses = cases.map((_, index) => `B${index + 1}`);
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const source = XLSX.read(bytes, { xlfn: true, sheetStubs: true, bookFiles: true });
    const sheet = source.Sheets.Semantics;
    if (kind === 'recalculated') {
      expect(
        addresses.map((address) => {
          const cell = sheet[address];
          return cell.t === 'e' ? { error: cell.w } : cell.v;
        }),
      ).toEqual(evidence.observations.map(({ actual }: { actual: unknown }) => actual));
    }
    const imported = fromSheetJS(source);
    expect(imported.report.issues).not.toContainEqual(
      expect.objectContaining({ code: 'UNSUPPORTED_FORMULA_FUNCTION' }),
    );
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_CHOOSE_IMPORT_INTEROP', count: 2 }),
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [data] = book.getSheets();
      const output = data.range(`B1:B${cases.length}`);
      expect(await output.getValues()).toEqual(cases.map(([, value]) => [value]));
      await data.range('A3').setValues([[1]]);
      expect(await data.range('B5').getValues()).toEqual([[10]]);
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_CHOOSE_EXPORT_INTEROP', count: 2 }),
      );
      const saved = XLSX.read(exported.bytes, { xlfn: true, sheetStubs: true }).Sheets.Semantics;
      expect(addresses.map((address) => saved[address].f)).toEqual(
        addresses.map((address) => sheet[address].f),
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it('recalculates ranking formulas from the source and independent XLSX files', async () => {
  const prefix = 'benchmarks/formula-reader-rank-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'rank');
  const addresses = cases.map((_, index) => `B${index + 1}`);
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const source = XLSX.read(bytes, { xlfn: true, sheetStubs: true, bookFiles: true });
    const sheet = source.Sheets.Semantics;
    if (kind === 'recalculated') {
      expect(
        addresses.map((address) => {
          const cell = sheet[address];
          return cell.t === 'e' ? { error: cell.w } : cell.v;
        }),
      ).toEqual(evidence.observations.map(({ actual }: { actual: unknown }) => actual));
    }
    const imported = fromSheetJS(source);
    expect(imported.report.issues).not.toContainEqual(
      expect.objectContaining({ code: 'UNSUPPORTED_FORMULA_FUNCTION' }),
    );
    const logical = addresses[cases.findIndex(([formula]) => formula === 'RANK(1,TRUE)')];
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_RANK_IMPORT_INTEROP', address: logical, count: 1 }),
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [data] = book.getSheets();
      expect(await data.range(`B1:B${cases.length}`).getValues()).toEqual(
        cases.map(([, value]) => [value]),
      );
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_RANK_EXPORT_INTEROP', address: logical, count: 1 }),
      );
      const saved = XLSX.read(exported.bytes, { xlfn: true, sheetStubs: true }).Sheets.Semantics;
      expect(addresses.map((address) => saved[address].f)).toEqual(
        addresses.map((address) => sheet[address].f),
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it('recalculates fixed decimal and currency text from both XLSX reader fixtures', async () => {
  const prefix = 'benchmarks/formula-reader-fixed-text-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'fixed-text');
  const addresses = cases.map((_, index) => `B${index + 1}`);
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  const warningCount = cases.filter(([formula]) => /^(?:FIXED|DOLLAR|SUM)\(/.test(formula)).length;
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const source = XLSX.read(bytes, { xlfn: true, sheetStubs: true, bookFiles: true });
    const sheet = source.Sheets.Semantics;
    if (kind === 'recalculated') {
      expect(
        addresses.map((address) => {
          const cell = sheet[address];
          return cell.t === 'e' ? { error: cell.w } : cell.v;
        }),
      ).toEqual(evidence.observations.map(({ actual }: { actual: unknown }) => actual));
    }
    const imported = fromSheetJS(source);
    expect(imported.report.issues).not.toContainEqual(
      expect.objectContaining({ code: 'UNSUPPORTED_FORMULA_FUNCTION' }),
    );
    expect(
      imported.report.issues.filter(({ code }) => code === 'XLSX_FIXED_TEXT_IMPORT_INTEROP'),
    ).toEqual([expect.objectContaining({ address: 'B1', count: warningCount })]);
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [data] = book.getSheets();
      expect(await data.range(`B1:B${cases.length}`).getValues()).toEqual(
        cases.map(([, value]) => [value]),
      );
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(
        exported.report.issues.filter(({ code }) => code === 'XLSX_FIXED_TEXT_EXPORT_INTEROP'),
      ).toEqual([expect.objectContaining({ address: 'B1', count: warningCount })]);
      const saved = XLSX.read(exported.bytes, { xlfn: true, sheetStubs: true }).Sheets.Semantics;
      expect(addresses.map((address) => saved[address].f)).toEqual(
        addresses.map((address) => sheet[address].f),
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it('recalculates order statistics from both independent XLSX reader fixtures', async () => {
  const path = 'benchmarks/formula-reader-order-statistics-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${path}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'order-statistics');
  const addresses = cases.map((_, index) => `B${index + 1}`);
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  const warningCell =
    addresses[cases.findIndex(([expression]) => expression === 'MEDIAN("7",TRUE,5)')];
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${path}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const options = { xlfn: true, sheetStubs: true, bookFiles: true };
    const source = XLSX.read(bytes, options);
    const sheet = source.Sheets.Semantics;
    if (kind === 'recalculated') {
      expect(
        addresses.map((address) => {
          const cell = sheet[address];
          return cell.t === 'e' ? { error: cell.w } : cell.v;
        }),
      ).toEqual(evidence.observations.map(({ actual }: { actual: unknown }) => actual));
    }
    const imported = fromSheetJS(source);
    expect(imported.report.issues).not.toContainEqual(
      expect.objectContaining({ code: 'UNSUPPORTED_FORMULA_FUNCTION' }),
    );
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_ORDER_STATISTIC_IMPORT_INTEROP',
        address: warningCell,
      }),
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [data] = book.getSheets();
      expect(await data.range(`B1:B${cases.length}`).getValues()).toEqual(
        cases.map(([, value]) => [value]),
      );
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({
          code: 'XLSX_ORDER_STATISTIC_EXPORT_INTEROP',
          address: warningCell,
        }),
      );
      const saved = XLSX.read(exported.bytes, options).Sheets.Semantics;
      expect(addresses.map((address) => saved[address].f)).toEqual(
        addresses.map((address) => sheet[address].f),
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it('keeps percentile formulas and independently measured XLSX caches through conversion', async () => {
  const path = 'benchmarks/formula-reader-percentiles-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${path}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'percentiles');
  const addresses = cases.map((_, index) => `B${index + 1}`);
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  const options = { xlfn: true, sheetStubs: true };
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${path}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const source = XLSX.read(bytes, options);
    const sheet = source.Sheets.Semantics;
    if (kind === 'recalculated') {
      expect(
        addresses.map((address) => {
          const cell = sheet[address];
          return cell.t === 'e' ? { error: cell.w } : cell.v;
        }),
      ).toEqual(evidence.observations.map(({ actual }: { actual: unknown }) => actual));
    }
    const imported = fromSheetJS(source);
    expect(imported.report.issues).not.toContainEqual(
      expect.objectContaining({ code: 'UNSUPPORTED_FORMULA_FUNCTION' }),
    );
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_PERCENTILE_IMPORT_INTEROP', address: 'B4' }),
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [data] = book.getSheets();
      expect(await data.range(`B1:B${cases.length}`).getValues()).toEqual(
        cases.map(([, value]) => [value]),
      );
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_PERCENTILE_EXPORT_INTEROP', address: 'B4' }),
      );
      const saved = XLSX.read(exported.bytes, options).Sheets.Semantics;
      expect(addresses.map((address) => saved[address].f)).toEqual(
        addresses.map((address) => sheet[address].f),
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it.each([
  ['LEN("PERCENTILE.EXC(B1:B4,0.25)")', false],
  ['_xlfn.PERCENTILE.INC(B1:B4,0.25)', false],
  ['_xlfn.QUARTILE.EXC(B1:B4,1)', true],
  ['QUARTILE(B1:B4,-0.25)', true],
  ['PERCENTILE(TRUE,0.5)', true],
  ['_xlfn.QUARTILE.INC(B1:B4*B1:B4,2)', true],
])('classifies percentile compatibility for %s', (formula, warned) => {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.aoa_to_sheet([
      [{ t: 'n', f: formula }, 2],
      [null, 4],
      [null, 6],
      [null, 8],
    ]),
    'Inputs',
  );
  const options = { unsupported: warned ? 'report' : 'strict' } as const;
  const imported = fromSheetJS(workbook, options);
  const expected = warned ? [expect.objectContaining({ address: 'A1', count: 1 })] : [];
  expect(
    imported.report.issues.filter(({ code }) => code === 'XLSX_PERCENTILE_IMPORT_INTEROP'),
  ).toEqual(expected);
  expect(
    writeXlsx(imported.file, XLSX).report.issues.filter(
      ({ code }) => code === 'XLSX_PERCENTILE_EXPORT_INTEROP',
    ),
  ).toEqual(expected);
});

it('keeps dispersion formulas and independently measured XLSX caches through conversion', async () => {
  const path = 'benchmarks/formula-reader-dispersion-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${path}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'dispersion');
  const addresses = cases.map((_, index) => `B${index + 1}`);
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  const warningCell = addresses[cases.findIndex(([expression]) => expression === 'VAR.P("4",2)')];
  const options = { xlfn: true, sheetStubs: true };
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${path}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const source = XLSX.read(bytes, options);
    const sheet = source.Sheets.Semantics;
    if (kind === 'recalculated') {
      expect(
        addresses.map((address) => {
          const cell = sheet[address];
          return cell.t === 'e' ? { error: cell.w } : cell.v;
        }),
      ).toEqual(evidence.observations.map(({ actual }: { actual: unknown }) => actual));
    }
    const imported = fromSheetJS(source);
    expect(imported.report.issues).not.toContainEqual(
      expect.objectContaining({ code: 'UNSUPPORTED_FORMULA_FUNCTION' }),
    );
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_DISPERSION_IMPORT_INTEROP', address: warningCell }),
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [data] = book.getSheets();
      expect(await data.range(`B1:B${cases.length}`).getValues()).toEqual(
        cases.map(([, value]) => [value]),
      );
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_DISPERSION_EXPORT_INTEROP', address: warningCell }),
      );
      const saved = XLSX.read(exported.bytes, options).Sheets.Semantics;
      expect(addresses.map((address) => saved[address].f)).toEqual(
        addresses.map((address) => sheet[address].f),
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it.each([
  ['LEN("VAR.S(2) and STDEV.P(2)")', false],
  ['ROUND(_xlfn.VAR.S("4",2),0)', true],
  ['_xlfn.STDEV.P(B1:B3)', false],
  ['STDEVP(-1E200,-2E200)', true],
  ['VARP(B1:B3*B1:B3)', true],
])('classifies dispersion compatibility for %s', (formula, warned) => {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.aoa_to_sheet([
      [{ t: 'n', f: formula }, 2],
      [null, 4],
      [null, 6],
    ]),
    'Inputs',
  );
  const imported = fromSheetJS(workbook);
  const expected = warned ? [expect.objectContaining({ address: 'A1', count: 1 })] : [];
  expect(
    imported.report.issues.filter(({ code }) => code === 'XLSX_DISPERSION_IMPORT_INTEROP'),
  ).toEqual(expected);
  expect(
    writeXlsx(imported.file, XLSX).report.issues.filter(
      ({ code }) => code === 'XLSX_DISPERSION_EXPORT_INTEROP',
    ),
  ).toEqual(expected);
});

it('flags order statistics in nested calls without flagging quoted names or ordinary calls', () => {
  const source = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    source,
    XLSX.utils.aoa_to_sheet([
      [{ t: 'n', f: 'LEN("MEDIAN(2) and LARGE(2,1)")' }, 2],
      [{ t: 'n', f: 'ROUND(SMALL(B1:B3,1.5),0)' }, 4],
      [{ t: 'n', f: 'MEDIAN(B1:B3)' }, 6],
    ]),
    'Inputs',
  );
  const imported = fromSheetJS(source);
  expect(
    imported.report.issues.filter(({ code }) => code === 'XLSX_ORDER_STATISTIC_IMPORT_INTEROP'),
  ).toEqual([expect.objectContaining({ address: 'A2', count: 1 })]);
  const result = writeXlsx(imported.file, XLSX);
  expect(
    result.report.issues.filter(({ code }) => code === 'XLSX_ORDER_STATISTIC_EXPORT_INTEROP'),
  ).toEqual([expect.objectContaining({ address: 'A2', count: 1 })]);
});

it('flags computed rank arrays without flagging quoted function text', () => {
  const source = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([
    [{ t: 'n', f: 'LEN("RANK(2,B1:B3+0)")' }, 2],
    [{ t: 'n', f: 'SUM(_xlfn.RANK.AVG(2,B1:B3+0))' }, 2],
    [{ t: 'n', f: '_xlfn.RANK.EQ(2,B1:B3)' }, 5],
  ]);
  XLSX.utils.book_append_sheet(source, sheet, 'Ranks');
  const imported = fromSheetJS(source);
  expect(imported.report.issues.filter(({ code }) => code === 'XLSX_RANK_IMPORT_INTEROP')).toEqual([
    expect.objectContaining({ address: 'A2', count: 1 }),
  ]);
  const exported = writeXlsx(imported.file, XLSX);
  expect(exported.report.issues.filter(({ code }) => code === 'XLSX_RANK_EXPORT_INTEROP')).toEqual([
    expect.objectContaining({ address: 'A2', count: 1 }),
  ]);
});

it('recalculates ADDRESS and preserves formula text in independent XLSX files', async () => {
  const prefix = 'benchmarks/formula-reader-address-2026-12-20-1900';
  const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'address');
  const addresses = cases.map((_, index) => `B${index + 1}`);
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const source = XLSX.read(bytes, { xlfn: true, sheetStubs: true, bookFiles: true });
    const sheet = source.Sheets.Semantics;
    if (kind === 'recalculated') {
      expect(
        addresses.map((address) => {
          const cell = sheet[address];
          return cell.t === 'e' ? { error: cell.w } : cell.v;
        }),
      ).toEqual(evidence.observations.map(({ actual }: { actual: unknown }) => actual));
    }
    const imported = fromSheetJS(source);
    expect(imported.report.issues).not.toContainEqual(
      expect.objectContaining({ code: 'UNSUPPORTED_FORMULA_FUNCTION' }),
    );
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_ADDRESS_IMPORT_INTEROP', count: 20 }),
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [data] = book.getSheets();
      expect(await data.range(`B1:B${cases.length}`).getValues()).toEqual(
        cases.map(([, value]) => [value]),
      );
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_ADDRESS_EXPORT_INTEROP', count: 20 }),
      );
      const saved = XLSX.read(exported.bytes, { xlfn: true, sheetStubs: true }).Sheets.Semantics;
      expect(addresses.map((address) => saved[address].f)).toEqual(
        addresses.map((address) => sheet[address].f),
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it('recalculates and exports COUNTBLANK from independent XLSX files', async () => {
  const prefix = 'benchmarks/formula-reader-countblank-2026-12-13';
  const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'count-blank');
  const expected = cases.map(([, value]) => [value]);
  expect(evidence.observations.map(({ expression }: { expression: string }) => expression)).toEqual(
    cases.map(([expression]) => expression),
  );
  for (const kind of ['source', 'recalculated'] as const) {
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence[`${kind}Sha256`]);
    const input = XLSX.read(bytes, { sheetStubs: true });
    const imported = fromSheetJS(input);
    expect(imported.report.issues.map(({ code }) => code)).not.toContain(
      'UNSUPPORTED_FORMULA_FUNCTION',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('D8').setValues([['Expire reader caches']]);
      expect(await sheet.range(`B1:B${cases.length}`).getValues()).toEqual(expected);
      const output = writeXlsx(await book.toNativeJSON(), XLSX);
      const saved = XLSX.read(output.bytes).Sheets.Semantics;
      expect(cases.map((_, index) => saved[`B${index + 1}`].f)).toEqual(
        cases.map((_, index) => input.Sheets.Semantics[`B${index + 1}`].f),
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it('recalculates and exports all scalar predicates from independent XLSX evidence', async () => {
  const prefix = 'benchmarks/formula-reader-predicates-2026-12-05';
  const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  const hashes = [evidence.sourceSha256, evidence.recalculatedSha256];
  const cases = formulaCorpus.filter(([, , tag]) => tag === 'scalar-predicates');
  expect(evidence.observations).toHaveLength(cases.length);
  for (const [index, kind] of ['source', 'recalculated'].entries()) {
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(hashes[index]);
    const input = XLSX.read(bytes, { xlfn: true, sheetStubs: true });
    const source = input.Sheets.Semantics;
    const imported = fromSheetJS(input);
    expect(imported.report.issues.map(({ code }) => code)).not.toContain(
      'UNSUPPORTED_FORMULA_FUNCTION',
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('D8').setValues([['Expire reader caches']]);
      const expected = cases.map(([, value]) => [value]);
      expect(await sheet.range(`B1:B${cases.length}`).getValues()).toEqual(expected);
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      const saved = XLSX.read(exported.bytes, { xlfn: true }).Sheets.Semantics;
      for (const [index, [expression, expected]] of cases.entries()) {
        const ref = `B${index + 1}`;
        const readerValue = expression === 'ISNUMBER(TRUE)' ? true : expected;
        expect(evidence.observations[index]).toMatchObject({
          expression,
          expected,
          actual: readerValue,
          agrees: readerValue === expected,
        });
        expect(source[ref].v).toBe(kind === 'source' ? undefined : readerValue);
        expect(parseFormula(saved[ref].f)).toEqual(parseFormula(source[ref].f));
      }
    } finally {
      await book.deleteStorage();
    }
  }
});

it.each(['source', 'recalculated'])(
  'reports and recalculates XLOOKUP in the independent %s workbook',
  async (kind) => {
    const prefix = 'benchmarks/formula-reader-stable-2026-12-03-1900';
    const evidence: {
      sourceSha256: string;
      recalculatedSha256: string;
      observations: { expression: string; expected: unknown; agrees?: boolean }[];
    } = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(
      kind === 'source' ? evidence.sourceSha256 : evidence.recalculatedSha256,
    );
    const source = XLSX.read(bytes, { xlfn: true }).Sheets.Semantics;
    const cases = evidence.observations.flatMap(({ expression, expected, agrees }, index) =>
      expression.startsWith('XLOOKUP(') ? [{ ref: `B${index + 1}`, expected, agrees }] : [],
    );
    expect(cases).toHaveLength(23);
    expect(cases.filter(({ agrees }) => agrees === false)).toHaveLength(4);
    const subset: XLSX.WorkSheet = Object.fromEntries(
      Object.entries(source).filter(([address]) => /^(?:A[1-7]|[D-I][1-5])$/.test(address)),
    );
    subset['!ref'] = `A1:I${cases.at(-1)!.ref.slice(1)}`;
    for (const { ref } of cases) subset[ref] = source[ref];
    subset.C1 = { t: 'n', f: 'IF(TRUE,"XLOOKUP(2,I1:I5,H1:H5)","")' };
    const input = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(input, subset, 'Semantics');
    const { file, report } = fromSheetJS(input);
    expect(report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_LOOKUP_IMPORT_INTEROP',
        count: cases.length,
        address: cases[0].ref,
      }),
    );
    expect(() => fromSheetJS(input, { unsupported: 'strict' })).toThrow(OpenSheetError);
    const book = await new Workbook(file).ready();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('C2').setValues([['Expire reader caches']]);
      for (const { ref, expected } of cases)
        expect(await sheet.range(ref).getValues(), ref).toEqual([[expected]]);
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({
          code: 'XLSX_LOOKUP_EXPORT_INTEROP',
          count: cases.length,
          address: cases[0].ref,
        }),
      );
      const saved = XLSX.read(exported.bytes, { xlfn: true }).Sheets.Semantics;
      for (const { ref } of cases) {
        expect(saved[ref].f, ref).toMatch(/^_xlfn\.XLOOKUP\(/);
        expect(parseFormula(saved[ref].f), ref).toEqual(parseFormula(source[ref].f));
      }
    } finally {
      await book.deleteStorage();
    }
  },
);

it.each(['source', 'recalculated'])(
  'reports possible logical-text changes when round-tripping the %s XLSX workbook',
  async (kind) => {
    const prefix = 'benchmarks/formula-reader-text-join-2026-12-04';
    const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(
      kind === 'source' ? evidence.sourceSha256 : evidence.recalculatedSha256,
    );
    const parsed = XLSX.read(bytes, { xlfn: true });
    const { file, report } = fromSheetJS(parsed);
    expect(report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_TEXT_JOIN_IMPORT_INTEROP',
        count: 8,
        address: 'B1',
      }),
    );
    expect(() => fromSheetJS(parsed, { unsupported: 'strict' })).toThrow(OpenSheetError);
    const expected = formulaCorpus
      .filter(([, , tag]) => tag === 'text-join-reader')
      .map(([, value]) => [value]);
    const book = await new Workbook(file).ready();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('C1').setValues([['Expire cached values']]);
      expect(await sheet.range(`B1:B${expected.length}`).getValues()).toEqual(expected);
      const snapshot = await book.toNativeJSON();
      const exported = writeXlsx(snapshot, XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({
          code: 'XLSX_TEXT_JOIN_EXPORT_INTEROP',
          count: 8,
          address: 'B1',
        }),
      );
      expect(() => writeXlsx(snapshot, XLSX, { unsupported: 'strict' })).toThrow(OpenSheetError);
      const saved = XLSX.read(exported.bytes, { xlfn: true }).Sheets.Semantics;
      for (let row = 1; row <= expected.length; row++) {
        const ref = `B${row}`;
        expect(saved[ref].f, ref).toMatch(/^_xlfn\.(CONCAT|TEXTJOIN)\(/);
        expect(parseFormula(saved[ref].f), ref).toEqual(
          parseFormula(parsed.Sheets.Semantics[ref].f),
        );
      }
    } finally {
      await book.deleteStorage();
    }
  },
);

it('omits the logical-text issue for joins that cannot stringify a logical argument', () => {
  const source = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([[null, null, null, null]]);
  sheet['!ref'] = 'A1:D1';
  sheet.A1 = { t: 'n', f: '_xlfn.CONCAT("TRUE",-2,1+2)' };
  sheet.B1 = { t: 'n', f: '_xlfn.TEXTJOIN("|",A2,"FALSE","",0)' };
  sheet.C1 = { t: 'n', f: 'IF(TRUE,"TEXTJOIN(A1)","CONCAT(A2)")' };
  sheet.D1 = { t: 'n', f: '_xlfn.CONCAT("a","b")' };
  XLSX.utils.book_append_sheet(source, sheet, 'Controls');
  const imported = fromSheetJS(source, { unsupported: 'strict' });
  expect(imported.report.summary.approximated).toBe(0);
  expect(writeXlsx(imported.file, XLSX).report.issues.map(({ code }) => code)).toEqual([
    'RECALC_REQUIRED',
  ]);
});

it.each([
  ['source', 'lookup-hlookup', 'formula-reader-hlookup-2026-12-03'],
  ['recalculated', 'lookup-hlookup', 'formula-reader-hlookup-2026-12-03'],
  ['source', 'lookup-empty-legacy-mode', 'opensheet-legacy-lookup-probe-2026-12-13'],
  ['recalculated', 'lookup-empty-legacy-mode', 'opensheet-legacy-lookup-probe-2026-12-13'],
] as const)(
  'recalculates and round-trips the %s XLSX workbook for %s',
  async (kind, caseTag, artifact) => {
    const prefix = `benchmarks/${artifact}`;
    const evidence = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
    const bytes = readFileSync(`${prefix}.${kind}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(
      kind === 'source' ? evidence.sourceSha256 : evidence.recalculatedSha256,
    );
    const cases = formulaCorpus.filter(([, , tag]) => tag === caseTag);
    const source = XLSX.read(bytes);
    const { file, report } = fromSheetJS(source);
    expect(report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_LOOKUP_IMPORT_INTEROP', count: cases.length }),
    );
    const book = await new Workbook(file).ready();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('C1').setValues([['Expire imported caches']]);
      expect(await sheet.range(`B1:B${cases.length}`).getValues()).toEqual(
        cases.map(([, expected]) => [expected]),
      );
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_LOOKUP_EXPORT_INTEROP', count: cases.length }),
      );
      const saved = XLSX.read(exported.bytes, { xlfn: true }).Sheets.Semantics;
      for (let row = 1; row <= cases.length; row++) {
        const ref = `B${row}`;
        const original = source.Sheets.Semantics[ref].f;
        expect(parseFormula(saved[ref].f), ref).toEqual(parseFormula(original));
        if (caseTag === 'lookup-empty-legacy-mode')
          expect(saved[ref].f, ref).toBe(cases[row - 1][0]);
      }
    } finally {
      await book.deleteStorage();
    }
  },
);

it.each(['source', 'recalculated'])(
  'recalculates and round-trips text delimiters in the %s XLSX workbook',
  async (kind) => {
    const input = XLSX.read(
      readFileSync(`benchmarks/formula-reader-text-delimiters-2026-12-03.${kind}.xlsx`),
      { xlfn: true },
    );
    const { file, report } = fromSheetJS(input);
    expect(report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_TEXT_DELIMITER_IMPORT_INTEROP', count: 25 }),
    );
    const book = await new Workbook(file).ready();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('C1').setValues([['Expire imported caches']]);
      expect(await sheet.range('B1:B2').getValues()).toEqual([['a'], ['c']]);
      expect(await sheet.range('B12:B13').getValues()).toEqual([['alpha'], ['alpha']]);
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_TEXT_DELIMITER_EXPORT_INTEROP', count: 25 }),
      );
      const saved = XLSX.read(exported.bytes, { xlfn: true }).Sheets.Semantics;
      expect(saved.B1.f).toMatch(/^_xlfn\.TEXTBEFORE\(/);
      expect(saved.B2.f).toMatch(/^_xlfn\.TEXTAFTER\(/);
      expect(saved.B5.f).toContain(',,');
      expect(parseFormula(saved.B5.f)).toEqual(parseFormula(input.Sheets.Semantics.B5.f));
    } finally {
      await book.deleteStorage();
    }
  },
);

it.each(['source', 'recalculated'])(
  'round-trips XMATCH in the %s workbook with a lookup warning',
  async (kind) => {
    const input = XLSX.read(
      readFileSync(`benchmarks/formula-reader-xmatch-2026-12-03.${kind}.xlsx`),
      {
        xlfn: true,
      },
    );
    const source = input.Sheets.Semantics;
    expect(source.B1.f).toMatch(/^_xlfn\.XMATCH\(/);
    expect(source.B2.f).toContain(',,');
    const { file, report } = fromSheetJS(input);
    expect(report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_LOOKUP_IMPORT_INTEROP', count: 19, address: 'B1' }),
    );
    const book = await new Workbook(file).ready();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('D1').setValues([['new']]);
      await sheet.range('D4').setValues([['alpha']]);
      expect(await sheet.range('B1:B2').getValues()).toEqual([[3], [4]]);
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_LOOKUP_EXPORT_INTEROP', count: 19, address: 'B1' }),
      );
      const saved = XLSX.read(exported.bytes, { xlfn: true }).Sheets.Semantics;
      expect(saved.B1.f).toMatch(/^_xlfn\.XMATCH\(/);
      expect(saved.B2.f).toContain(',,');
      expect(parseFormula(saved.B2.f)).toEqual(parseFormula(source.B2.f));
    } finally {
      await book.deleteStorage();
    }
  },
);

it.each(['1900', '1904'])(
  'preserves sectional formats through strict XLSX conversion in %s mode',
  async (system) => {
    const source = XLSX.read(
      readFileSync(`benchmarks/numeric-format-sections-2026-12-03.${system}.xlsx`),
      {
        bookFiles: true,
        cellNF: true,
      },
    );
    const { file } = fromSheetJS(source, { unsupported: 'strict' });
    expect(file.dateSystem ?? '1900').toBe(system);
    const book = await new Workbook(file).ready();
    try {
      const [sheet] = book.getSheets();
      expect(await sheet.range('A1:A3').getDisplayValues()).toEqual([
        ['($1,234.56)'],
        ['$1,234.56'],
        ['—'],
      ]);
      expect(await sheet.range('A1:A3').getValues()).toEqual([[-1234.56], [1234.56], [0]]);
      const exported = writeXlsx(await book.toNativeJSON(), XLSX, { unsupported: 'strict' });
      const reopened = XLSX.read(exported.bytes, { bookFiles: true, cellNF: true });
      expect(reopened.Workbook?.WBProps?.date1904 ?? false).toBe(system === '1904');
      const saved = reopened.Sheets.Numbers;
      for (let row = 1; row <= 12; row++) {
        const ref = `A${row}`;
        expect(saved[ref].z, ref).toBe(source.Sheets.Numbers[ref].z);
        expect(saved[ref].v, ref).toBe(source.Sheets.Numbers[ref].v);
      }
    } finally {
      await book.deleteStorage();
    }
  },
);

it.each(
  [
    ['datetime-format-elapsed', 'Durations'],
    ['numeric-format-exponential', 'Numbers'],
  ].flatMap(([fixture, sheetName]) =>
    ['1900', '1904'].map((system) => ({ fixture, sheetName, system })),
  ),
)(
  'preserves $fixture numeric values and codes through strict XLSX conversion in $system mode',
  async ({ fixture, sheetName, system }) => {
    const prefix = `benchmarks/${fixture}-2026-12-03.${system}`;
    const options = { bookFiles: true, cellNF: true };
    const source = XLSX.read(readFileSync(`${prefix}.xlsx`), options);
    const { file } = fromSheetJS(source, { unsupported: 'strict' });
    expect(file.dateSystem ?? '1900').toBe(system);
    const book = await new Workbook(file).ready();
    try {
      const [sheet] = book.getSheets();
      const expected = parseDelimited(readFileSync(`${prefix}.csv`, 'utf8'));
      expect(await sheet.range(`A1:A${expected.length}`).getDisplayValues()).toEqual(expected);
      const exported = writeXlsx(await book.toNativeJSON(), XLSX, { unsupported: 'strict' });
      const reopened = XLSX.read(exported.bytes, options);
      expect(reopened.Workbook?.WBProps?.date1904 ?? false).toBe(system === '1904');
      for (let row = 1; row <= expected.length; row++) {
        const ref = `A${row}`;
        const { t, v, z } = source.Sheets[sheetName][ref];
        expect(reopened.Sheets[sheetName][ref], ref).toMatchObject({ t, v, z });
      }
    } finally {
      await book.deleteStorage();
    }
  },
);

it('restores supported XLSX base styles and reports the remaining styles and protection', async () => {
  for (const [fixture, expectedCells] of [
    ['source.xlsx', 2],
    ['calc-saved.xlsx', 7],
  ] as const) {
    const calcAlignment = fixture === 'calc-saved.xlsx' ? { verticalAlign: 'bottom' } : {};
    const bytes = readFileSync(`benchmarks/xlsx-base-style-reader-2026-12-03/${fixture}`);
    for (const cellStyles of [false, true]) {
      const input = XLSX.read(bytes, {
        bookFiles: true,
        cellStyles,
        cellNF: true,
        sheetStubs: true,
      });
      const { file, report } = fromSheetJSWithRules(input);
      expect(report.issues.filter(({ code }) => code === 'STYLE_NOT_IMPORTED')).toEqual([
        expect.objectContaining({
          sheetId: file.sheets[0].id,
          count: expectedCells,
          address: fixture === 'source.xlsx' ? 'A5' : 'A1',
        }),
      ]);
      expect(report.issues).toEqual(
        expect.arrayContaining([
          expect.objectContaining({
            code: 'XLSX_BASE_STYLES_IMPORTED',
            count: fixture === 'source.xlsx' ? 4 : 5,
          }),
          expect.objectContaining({ code: 'XLSX_AXIS_STYLES_NOT_IMPORTED', count: 4 }),
          expect.objectContaining({ code: 'XLSX_SHEET_PROTECTION_NOT_IMPORTED', count: 1 }),
        ]),
      );
      expect(report.issues.some(({ code }) => code === 'XLSX_STYLE_INSPECTION_INCOMPLETE')).toBe(
        false,
      );
      expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
        expect.objectContaining({
          code: 'UNSUPPORTED_FEATURE',
          details: expect.objectContaining({
            issues: expect.arrayContaining([
              expect.objectContaining({ code: 'XLSX_SHEET_PROTECTION_NOT_IMPORTED' }),
            ]),
          }),
        }),
      );
      const workbook = await createWorkbook();
      try {
        await workbook.importJSON(file);
        const [sheet, plain] = workbook.getSheets();
        expect(await sheet.range('A1:A6').getValues()).toEqual([
          ['bold'],
          ['wrapped'],
          [1234.5],
          ['shaded'],
          ['name'],
          ['editable'],
        ]);
        expect((await workbook.getCell(sheet.id, 2, 0))?.numberFormat).toBe('#,##0.00');
        expect((await workbook.getCell(plain.id, 0, 0))?.numberFormat).toBe('0.00');
        expect(await sheet.getConditionalStyles('A1:A6')).toEqual([
          { bold: true },
          { align: 'center', wrap: true, ...calcAlignment },
          {},
          { background: '#abcdef' },
          calcAlignment,
          {},
        ]);
        expect(await sheet.getConditionalStyles('B1')).toEqual([{ italic: true }]);
        expect((await workbook.getCell(sheet.id, 0, 1))?.input).toEqual({ type: 'blank' });
      } finally {
        await workbook.deleteStorage();
      }
    }
  }
});

it('discloses styles with unverifiable references and ignores unused style definitions', () => {
  const bytes = readFileSync('benchmarks/xlsx-base-style-reader-2026-12-03/source.xlsx');
  const edit = (part: string, mutate: (xml: string) => string) => {
    const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true, cellNF: true });
    const entry = input.files![part];
    entry.content = new TextEncoder().encode(mutate(new TextDecoder().decode(entry.content)));
    return fromSheetJSWithRules(input);
  };
  const worksheet = 'xl/worksheets/sheet1.xml';
  const invalid = edit(worksheet, (xml) => xml.replace('r="A1" s="3"', 'r="A1" s="99999"'));
  expect(invalid.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_STYLE_INSPECTION_INCOMPLETE', count: 1 }),
  );
  const mismatchedRow = edit(worksheet, (xml) => xml.replace('<row r="1">', '<row r="2">'));
  expect(mismatchedRow.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_STYLE_INSPECTION_INCOMPLETE' }),
  );
  expect(mismatchedRow.report.issues.some(({ code }) => code === 'XLSX_BASE_STYLES_IMPORTED')).toBe(
    false,
  );
  const untrusted = edit('xl/_rels/workbook.xml.rels', (xml) =>
    xml.replace('Target="styles.xml"', 'Target="styles.xml" TargetMode="External"'),
  );
  expect(untrusted.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_STYLE_INSPECTION_INCOMPLETE' }),
  );
  expect(untrusted.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_SHEET_PROTECTION_NOT_IMPORTED', count: 1 }),
  );
  const defaultOverride = edit('xl/styles.xml', (xml) =>
    xml.replace(/(<cellXfs\b[^>]*><xf\b[^>]*?fontId=")0"/, (_, prefix) => `${prefix}1"`),
  );
  expect(
    defaultOverride.report.issues.filter(({ code }) => code === 'XLSX_DEFAULT_STYLE_NOT_IMPORTED'),
  ).toHaveLength(2);
  const plain = edit(worksheet, (xml) =>
    xml.replaceAll(/\s(?:style|s)="[0-9]+"/g, '').replace(/<sheetProtection[^>]*\/>/, ''),
  );
  expect(
    plain.report.issues.some(({ feature }) => ['style', 'sheet-protection'].includes(feature)),
  ).toBe(false);
});

it('keeps supported direct style fields when their neighbors are unrepresentable', async () => {
  const bytes = readFileSync('benchmarks/xlsx-direct-styles-reader-2026-12-03/source.xlsx');
  const read = (sheetStubs: boolean): SheetJSWorkbook =>
    XLSX.read(bytes, { bookFiles: true, sheetStubs, cellNF: true, cellStyles: false, dense: true });
  const direct = read(true);
  const { file, report } = fromSheetJSWithRules(direct);
  expect(report.issues.filter(({ code }) => code === 'STYLE_NOT_IMPORTED')).toEqual([
    expect.objectContaining({ sheetId: file.sheets[1].id, count: 2, address: 'A2' }),
  ]);
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_STYLE_COLORS_FIXED', count: 1 }),
  );
  expect(fromSheetJSWithRules(read(false)).report.issues).toContainEqual(
    expect.objectContaining({ code: 'STYLE_NOT_IMPORTED', count: 1, address: 'B2' }),
  );
  const defuse = read(true);
  const part = defuse.files!['xl/worksheets/sheet2.xml'];
  part.content = new TextEncoder().encode(
    new TextDecoder().decode(part.content).replaceAll(/\ss="[0-9]+"/g, ''),
  );
  expect(fromSheetJSWithRules(defuse, { unsupported: 'strict' }).report.summary.dropped).toBe(0);
  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [supported, partial] = book.getSheets();
    const style = {
      bold: true,
      italic: true,
      underline: true,
      color: '#1a2b3c',
      background: '#abcdef',
      fontSize: 20,
      align: 'left',
      wrap: true,
    };
    expect(await supported.getConditionalStyles('A1:B2')).toEqual([
      style,
      style,
      {},
      { italic: true },
    ]);
    expect(await partial.getConditionalStyles('A1:A3')).toEqual([
      { bold: true, color: '#2d6ab6' },
      { align: 'right' },
      {},
    ]);
    const first = await book.getCell(supported.id, 0, 0);
    const second = await book.getCell(supported.id, 0, 1);
    expect(first?.styleId).toBeTruthy();
    expect(second?.styleId).toBe(first?.styleId);
    expect(first?.numberFormat).toBe('0.00');
    const native = await book.toNativeJSON();
    const output = writeXlsx(native, XLSX);
    expect(output.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_BASE_STYLES_EXPORTED', count: 3 }),
    );
    const restored = fromSheetJSWithRules(
      XLSX.read(output.bytes, {
        bookFiles: true,
        cellNF: true,
        sheetStubs: true,
      }),
    ).file;
    await book.importJSON(restored);
    expect(await book.getSheets()[0].getConditionalStyles('A1:B2')).toEqual([
      style,
      style,
      {},
      { italic: true },
    ]);
  } finally {
    await book.deleteStorage();
  }
});

it('resolves verified theme slots and tints in cell and conditional styles', async () => {
  const bytes = readFileSync('benchmarks/xlsx-theme-colors-reader-2026-12-03/source.xlsx');
  const input = XLSX.read(bytes, { bookFiles: true, cellStyles: false, cellNF: true });
  const { file, report } = fromSheetJSWithRules(input);
  expect(report.issues.filter(({ code }) => code === 'XLSX_STYLE_COLORS_FIXED')).toEqual([
    expect.objectContaining({
      feature: 'conditional-formatting',
      action: 'approximated',
      count: 1,
    }),
    expect.objectContaining({ feature: 'style', action: 'approximated', count: 5 }),
  ]);
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'STYLE_NOT_IMPORTED', address: 'A5', count: 1 }),
  );
  expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
    expect.objectContaining({
      details: expect.objectContaining({
        issues: expect.arrayContaining([
          expect.objectContaining({ code: 'XLSX_STYLE_COLORS_FIXED' }),
        ]),
      }),
    }),
  );
  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    expect(await sheet.getConditionalStyles('A1:A7')).toEqual([
      { bold: true, color: '#24a0d1', background: '#a0a0a0' },
      { color: '#606060', background: '#223344' },
      { color: '#c0c0c0' },
      { color: '#e2f4f6', background: '#061728' },
      { bold: true },
      { color: '#501000' },
      { color: '#345678' },
    ]);
    expect(await sheet.getConditionalStyles('B1:B2')).toEqual(
      Array(2).fill({ italic: true, color: '#a12470', background: '#a0a0a0' }),
    );
    expect((await book.getCell(sheet.id, 0, 0))?.numberFormat).toBe('0.00');
    const output = writeXlsx(await book.toNativeJSON(), XLSX);
    const reopened = fromSheetJSWithRules(
      XLSX.read(output.bytes, { bookFiles: true, cellNF: true }),
    );
    expect(reopened.report.issues.some(({ code }) => code === 'XLSX_STYLE_COLORS_FIXED')).toBe(
      false,
    );
    expect(reopened.file.styles).toContainEqual({
      bold: true,
      color: '#24a0d1',
      background: '#a0a0a0',
    });
    expect(
      reopened.file.schemaVersion === 5 && reopened.file.sheets[0].conditionalFormats,
    ).toMatchObject([{ style: { italic: true, color: '#a12470', background: '#a0a0a0' } }]);
  } finally {
    await book.deleteStorage();
  }
});

it('ignores unverified theme parts while still resolving direct RGB tints', () => {
  const bytes = readFileSync('benchmarks/xlsx-theme-colors-reader-2026-12-03/source.xlsx');
  const edit = (part: string, mutate: (xml: string) => string) => {
    const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
    const entry = input.files![part];
    const raw = new TextDecoder().decode(entry.content);
    const changed = mutate(raw);
    expect(changed).not.toBe(raw);
    entry.content = new TextEncoder().encode(changed);
    return fromSheetJSWithRules(input);
  };
  for (const [part, mutate] of [
    [
      'xl/_rels/workbook.xml.rels',
      (xml: string) =>
        xml.replace('Target="theme/theme1.xml"', 'Target="theme/theme1.xml" TargetMode="External"'),
    ],
    [
      '[Content_Types].xml',
      (xml: string) => xml.replace('officedocument.theme+xml', 'officedocument.styles+xml'),
    ],
    [
      'xl/theme/theme1.xml',
      (xml: string) => xml.replace('<a:clrScheme ', '<a:clrScheme xmlns:a="urn:bad" '),
    ],
    [
      'xl/theme/theme1.xml',
      (xml: string) => xml.replace('a:accent2', 'a:accent1').replace('/a:accent2', '/a:accent1'),
    ],
  ] as const) {
    const { file, report } = edit(part, mutate);
    expect(file.schemaVersion).toBe(3);
    expect(file.styles).toContainEqual({ color: '#c0c0c0' });
    expect(file.styles).not.toContainEqual(expect.objectContaining({ color: '#24a0d1' }));
    expect(report.issues.filter(({ code }) => code === 'XLSX_STYLE_COLORS_FIXED')).toEqual([
      expect.objectContaining({ feature: 'style', count: 1 }),
    ]);
    expect(report.issues).toContainEqual(
      expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 1 }),
    );
  }
  const prefix = edit('xl/theme/theme1.xml', (xml) =>
    xml.replace('xmlns:a=', 'xmlns:custom=').replaceAll(/(<\/?)(?:a:)/g, '$1custom:'),
  );
  expect(prefix.file.styles).toContainEqual(expect.objectContaining({ color: '#24a0d1' }));
  const invalid = edit('xl/styles.xml', (xml) =>
    xml.replace('theme="5" tint="0.25"', 'theme="5" tint="1.25"'),
  );
  expect(invalid.file.styles).toContainEqual({ bold: true, color: '#24a0d1' });
  expect(invalid.file.styles).not.toContainEqual(
    expect.objectContaining({ bold: true, background: '#a0a0a0' }),
  );
});

it.each([
  ['custom', '#123456', '#8899aa', '#091a2b', undefined, 2],
  ['implicit', '#9999ff', '#993366', '#0000cc', '#ffffcc', 1],
] as const)(
  'maps the %s XLSX indexed palette into direct and conditional styles',
  async (name, color, background, tinted, borderColor, losses) => {
    const bytes = readFileSync(`benchmarks/xlsx-indexed-colors-reader-2026-12-03/${name}.xlsx`);
    const input = XLSX.read(bytes, { bookFiles: true, cellStyles: false, cellNF: true });
    const { file, report } = fromSheetJSWithRules(input);
    expect(report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ code: 'XLSX_STYLE_COLORS_FIXED', feature: 'style', count: 3 }),
        expect.objectContaining({
          code: 'XLSX_STYLE_COLORS_FIXED',
          feature: 'conditional-formatting',
          count: 1,
        }),
        expect.objectContaining({ code: 'STYLE_NOT_IMPORTED', address: 'A3', count: losses }),
      ]),
    );
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({
        details: expect.objectContaining({
          issues: expect.arrayContaining([
            expect.objectContaining({ code: 'XLSX_STYLE_COLORS_FIXED' }),
          ]),
        }),
      }),
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      expect(await sheet.getConditionalStyles('A1:A4')).toEqual([
        { bold: true, color, background },
        { border: true, ...(borderColor ? { borderColor } : {}) },
        { italic: true },
        { color: tinted },
      ]);
      expect(await sheet.getConditionalStyles('B1:B2')).toEqual([
        { italic: true, color: background, background: color },
        {},
      ]);
      expect((await book.getCell(sheet.id, 0, 0))?.numberFormat).toBe('0.00');
      const output = writeXlsx(file, XLSX);
      const reopened = fromSheetJSWithRules(XLSX.read(output.bytes, { bookFiles: true }));
      expect(reopened.file.styles).toContainEqual({ bold: true, color, background });
      expect(reopened.file.styles).toContainEqual({
        border: true,
        ...(borderColor ? { borderColor } : {}),
      });
      expect(reopened.report.issues.some(({ code }) => code === 'XLSX_STYLE_COLORS_FIXED')).toBe(
        false,
      );
    } finally {
      await book.deleteStorage();
    }
  },
);

it('keeps indexed palette positions and declines to guess entries in ambiguous tables', () => {
  const bytes = readFileSync('benchmarks/xlsx-indexed-colors-reader-2026-12-03/custom.xlsx');
  const edit = (mutate: (xml: string) => string, part = 'xl/styles.xml') => {
    const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true, cellStyles: false });
    const entry = input.files![part];
    const xml = new TextDecoder().decode(entry.content);
    const changed = mutate(xml);
    expect(changed).not.toBe(xml);
    entry.content = new TextEncoder().encode(changed);
    return fromSheetJSWithRules(input);
  };
  const partial = edit((xml) =>
    xml.replace(
      /(<indexedColors>)(.*?)(<\/indexedColors>)/,
      (_whole, start: string, body: string, end: string) =>
        start +
        body
          .match(/<rgbColor[^>]*\/>/g)!
          .slice(0, 25)
          .join('') +
        end,
    ),
  );
  expect(partial.file.styles).toContainEqual({ bold: true, color: '#123456' });
  expect(partial.file.styles).not.toContainEqual(
    expect.objectContaining({ background: '#993366' }),
  );
  const invalidSlot = edit((xml) =>
    xml.replace('rgb="00123456"', 'xmlns="urn:other" rgb="00123456"'),
  );
  expect(invalidSlot.file.styles).toContainEqual({ bold: true, background: '#8899aa' });
  for (const mutate of [
    (xml: string) => xml.replace('</indexedColors>', '</indexedColors><indexedColors/>'),
    (xml: string) => xml.replace('</indexedColors>', '<rgbColor rgb="00FFFFFF"/></indexedColors>'),
    (xml: string) => xml.replace('<colors>', '<colors xmlns="urn:other">'),
    (xml: string) =>
      xml
        .replace(/<(\/?)colors(?=>)/g, '<$1x:colors')
        .replace(
          '<x:colors>',
          '<x:colors xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        ),
    (xml: string) => xml.replace('<indexedColors>', '<indexedColors>invalid'),
  ]) {
    const { file, report } = edit(mutate);
    expect(file.styles).toContainEqual({ bold: true });
    expect(report.issues.some(({ code }) => code === 'XLSX_STYLE_COLORS_FIXED')).toBe(false);
  }
  const unbound = edit(
    (xml) => xml.replace('spreadsheetml.styles+xml', 'officedocument.theme+xml'),
    '[Content_Types].xml',
  );
  expect(unbound.report.issues.some(({ code }) => code === 'XLSX_STYLE_COLORS_FIXED')).toBe(false);
});

it('counts each present XLSX external link part once, independently of its path', () => {
  const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml';
  const manifest = `<Types>
    <Default Extension="link" ContentType="${type}"/>
    <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="${type}"/>
    <Override PartName="/custom/old%20link.xml" ContentType="${type}"/>
    <Override PartName="/custom/missing.xml" ContentType="${type}"/>
    <Override PartName="/custom/control.link" ContentType="application/xml"/>
  </Types>`;
  const part = { content: new Uint8Array([1]) };
  const input = {
    SheetNames: ['Inventory'],
    Sheets: { Inventory: { A1: { t: 'n', v: 42 } } },
    files: {
      '[Content_Types].xml': { content: new TextEncoder().encode(manifest) },
      'xl/externalLinks/externalLink1.xml': part,
      'xl/externalLinks/_rels/externalLink1.xml.rels': part,
      'custom/old link.xml': part,
      'custom/default.link': part,
      'custom/control.link': part,
    },
  };
  const loss = { code: 'XLSX_EXTERNAL_LINK_PARTS_DROPPED', action: 'dropped', count: 3 };
  const { report } = fromSheetJS(input);
  expect(report.summary.dropped).toBe(3);
  expect(report.issues.filter(({ code }) => code === loss.code)).toEqual([
    expect.objectContaining(loss),
  ]);
  expect(() => fromSheetJS(input, { unsupported: 'strict' })).toThrow(
    expect.objectContaining({
      code: 'UNSUPPORTED_FEATURE',
      details: expect.objectContaining({
        issues: expect.arrayContaining([expect.objectContaining(loss)]),
      }),
    }),
  );
  const { report: parsedOnly } = fromSheetJS(
    { ...input, files: undefined },
    { unsupported: 'strict' },
  );
  expect(parsedOnly.summary.dropped).toBe(0);
});

it.each(['source.xlsx', 'source-calc.xlsx'])(
  'flattens verified named styles and direct overrides in %s',
  async (name) => {
    const bytes = readFileSync(`benchmarks/xlsx-named-styles-reader-2026-12-03/${name}`);
    const calcAlignment = name === 'source-calc.xlsx' ? { verticalAlign: 'bottom' } : {};
    const input = XLSX.read(bytes, { bookFiles: true, cellStyles: false, cellNF: true });
    const { file, report } = fromSheetJSWithRules(input);
    expect(report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_NAMED_STYLE_FLATTENED',
        action: 'approximated',
        count: 4,
      }),
    );
    expect(report.issues).toContainEqual(
      expect.objectContaining({
        code: 'STYLE_NOT_IMPORTED',
        address: name === 'source.xlsx' ? 'A3' : 'A1',
        count: name === 'source.xlsx' ? 1 : 4,
      }),
    );
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({
        details: expect.objectContaining({
          issues: expect.arrayContaining([
            expect.objectContaining({ code: 'XLSX_NAMED_STYLE_FLATTENED' }),
          ]),
        }),
      }),
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      expect(await sheet.getConditionalStyles('A1:A4')).toEqual([
        {
          bold: true,
          color: '#123456',
          background: '#ddeeff',
          border: true,
          align: 'right',
          wrap: true,
          ...calcAlignment,
        },
        {
          italic: true,
          color: '#654321',
          background: '#ddeeff',
          border: true,
          align: 'right',
          wrap: true,
          ...calcAlignment,
        },
        {
          bold: true,
          color: '#123456',
          background: '#ddeeff',
          border: true,
          align: 'center',
          ...calcAlignment,
        },
        {
          bold: true,
          color: '#123456',
          background: '#eeddcc',
          border: true,
          align: 'right',
          wrap: true,
          ...calcAlignment,
        },
      ]);
      expect((await book.getCell(sheet.id, 0, 0))?.numberFormat).toBe('0.00');
      expect((await book.getCell(sheet.id, 1, 0))?.numberFormat).toBe('0.0%');
      const output = writeXlsx(file, XLSX);
      const reopened = fromSheetJSWithRules(XLSX.read(output.bytes, { bookFiles: true }));
      expect(reopened.file.styles).toContainEqual({
        bold: true,
        color: '#123456',
        background: '#ddeeff',
        border: true,
        align: 'right',
        wrap: true,
        ...calcAlignment,
      });
      expect(reopened.report.issues.some(({ code }) => code === 'XLSX_NAMED_STYLE_FLATTENED')).toBe(
        false,
      );
    } finally {
      await book.deleteStorage();
    }
  },
);

it('inherits sparse named style groups and reports conflicting records without picking a color', async () => {
  const bytes = readFileSync('benchmarks/xlsx-named-styles-reader-2026-12-03/sparse.xlsx');
  const input = XLSX.read(bytes, { bookFiles: true, cellStyles: false, cellNF: true });
  const { file, report } = fromSheetJSWithRules(input);
  expect(report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'XLSX_NAMED_STYLE_FLATTENED', count: 4 }),
      expect.objectContaining({ code: 'STYLE_NOT_IMPORTED', address: 'A1', count: 4 }),
    ]),
  );
  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    expect(await sheet.getConditionalStyles('A1:A4')).toEqual([
      { bold: true, color: '#123456', background: '#ddeeff', border: true },
      { background: '#ddeeff', border: true, align: 'right', wrap: true },
      { bold: true, color: '#123456', background: '#ddeeff', border: true, align: 'center' },
      { bold: true, color: '#123456', border: true, align: 'right', wrap: true },
    ]);
  } finally {
    await book.deleteStorage();
  }
});

it.each(['source.xlsx', 'source-calc.xlsx'])(
  'round-trips explicit vertical alignment in %s',
  async (name) => {
    const bytes = readFileSync(`benchmarks/xlsx-vertical-alignment-reader-2026-12-03/${name}`);
    const read = (data: Uint8Array) =>
      fromSheetJSWithRules(XLSX.read(data, { bookFiles: true, cellNF: true, sheetStubs: true }));
    const { file, report } = read(bytes);
    expect(report.issues).toContainEqual(
      expect.objectContaining({
        code: 'STYLE_NOT_IMPORTED',
        address: name === 'source-calc.xlsx' ? 'B1' : 'D1',
        count: name === 'source-calc.xlsx' ? 5 : 1,
      }),
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      const styles = [
        { align: 'right', verticalAlign: 'top' },
        { wrap: true, verticalAlign: 'middle' },
        { verticalAlign: 'bottom' },
        { align: 'left', ...(name === 'source-calc.xlsx' ? { wrap: true } : {}) },
        { verticalAlign: 'bottom' },
      ];
      expect(await sheet.getConditionalStyles('A1:E1')).toEqual(styles);
      expect(await sheet.getConditionalStyles('A2')).toEqual([{}]);
      expect((await book.getCell(sheet.id, 0, 0))?.numberFormat).toBe('0.00');
      expect((await book.getCell(sheet.id, 0, 4))?.input).toEqual({ type: 'blank' });
      const html = exportRange(await book.toJSON(), { sheetId: sheet.id, format: 'html' }).text;
      for (const alignment of ['top', 'middle', 'bottom'])
        expect(html).toContain(`vertical-align:${alignment}`);
      const reimported = read(writeXlsx(file, XLSX).bytes);
      expect(reimported.report.issues.some(({ code }) => code === 'STYLE_NOT_IMPORTED')).toBe(
        false,
      );
      await book.importJSON(reimported.file);
      expect(await book.getSheets()[0].getConditionalStyles('A1:E1')).toEqual(styles);
    } finally {
      await book.deleteStorage();
    }
  },
);

it('round-trips direct and conditional strikethrough with independently authored XLSX', async () => {
  const read = (data: Uint8Array) =>
    XLSX.read(data, { bookFiles: true, cellNF: true, sheetStubs: true });
  const input = read(readFileSync('benchmarks/xlsx-strike-reader-2026-12-03/source.xlsx'));
  const { file, report } = fromSheetJSWithRules(input);
  const exported = writeXlsx(file, XLSX);
  const reopened = fromSheetJSWithRules(read(exported.bytes));
  for (const review of [report, exported.report, reopened.report]) {
    expect(review.issues.filter(({ code }) => code.startsWith('STYLE_NOT_'))).toEqual([]);
    expect(
      review.issues.filter(({ action }) => action === 'dropped').map(({ code }) => code),
    ).toEqual([]);
  }
  const base = fromSheetJS(input).file;
  const html = exportRange(base, { sheetId: base.sheets[0].id, format: 'html' }).text;
  expect(html).toContain('text-decoration:underline line-through');
  const book = await createWorkbook();
  try {
    for (const snapshot of [file, reopened.file]) {
      await book.importJSON(snapshot);
      const [sheet] = book.getSheets();
      expect(await sheet.getConditionalStyles('A1:E1')).toEqual([
        { underline: true, strike: true, color: '#123456' },
        { bold: true, strike: false },
        { strike: true },
        { strike: false },
        { strike: true },
      ]);
      expect(await sheet.getConditionalStyles('C2')).toEqual([{}]);
      expect(book.getStyle((await book.getCell(sheet.id, 0, 3))?.styleId)).toEqual({
        strike: true,
      });
      expect((await book.getCell(sheet.id, 0, 1))?.numberFormat).toBe('0.00');
      expect((await book.getCell(sheet.id, 0, 4))?.input).toEqual({ type: 'blank' });
    }
  } finally {
    await book.deleteStorage();
  }
});

it('declines to flatten a named style when the master or its binding is ambiguous', () => {
  const bytes = readFileSync('benchmarks/xlsx-named-styles-reader-2026-12-03/source.xlsx');
  for (const mutate of [
    (xml: string) =>
      xml.replace('name="Invoice Amount" xfId="1"', 'name="Invoice Amount" xfId="5"'),
    (xml: string) => xml.replace('name="Invoice Amount" xfId="1"', 'name="Normal" xfId="1"'),
    (xml: string) =>
      xml.replace('name="Invoice Amount" xfId="1"', 'name="Invoice Amount" xfId="0"'),
    (xml: string) => xml.replace('<cellStyles count=', '<cellStyles xmlns="urn:other" count='),
  ]) {
    const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true, cellStyles: false });
    const entry = input.files!['xl/styles.xml'];
    const xml = new TextDecoder().decode(entry.content);
    const changed = mutate(xml);
    expect(changed).not.toBe(xml);
    entry.content = new TextEncoder().encode(changed);
    const { file, report } = fromSheetJSWithRules(input);
    expect(file.styles).not.toContainEqual(expect.objectContaining({ color: '#123456' }));
    expect(report.issues).toContainEqual(
      expect.objectContaining({
        code: 'STYLE_NOT_IMPORTED',
        address: 'A1',
        count: 4,
      }),
    );
    expect(report.issues.some(({ code }) => code === 'XLSX_NAMED_STYLE_FLATTENED')).toBe(false);
  }
});

it.each([
  ['source.xlsx', 'B3'],
  ['source-calc.xlsx', 'B4'],
] as const)(
  'reports worksheet structures and keeps the cells in %s',
  async (filename, sortAddress) => {
    const bytes = readFileSync(`benchmarks/xlsx-workbook-structures-reader-2026-12-03/${filename}`);
    const input = XLSX.read(bytes, { bookFiles: true, cellStyles: true, cellNF: true });
    const result = fromSheetJSWithRules(input);
    const filtered = result.file.sheets.find(({ name }) => name === 'Region & Month')!;
    const expected = [
      { code: 'XLSX_TABLE_PARTS_DROPPED', action: 'dropped', count: 2 },
      {
        code: 'XLSX_WORKSHEET_FILTER_IMPORTED',
        action: 'approximated',
        sheetId: filtered.id,
        address: 'B3',
        count: 1,
      },
      {
        code: 'XLSX_WORKSHEET_SORT_STATE_DROPPED',
        action: 'dropped',
        sheetId: filtered.id,
        address: sortAddress,
        count: 1,
      },
    ];
    for (const issue of expected)
      expect(result.report.issues).toContainEqual(expect.objectContaining(issue));
    expect(result.report.issues).not.toContainEqual(
      expect.objectContaining({ code: 'UNSUPPORTED_METADATA', feature: '!autofilter' }),
    );
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({
        details: expect.objectContaining({
          issues: expect.arrayContaining(
            expected.map(({ sheetId: _sheetId, ...issue }) => expect.objectContaining(issue)),
          ),
        }),
      }),
    );
    expect(filtered.filter).toEqual({
      mode: 'all',
      headerRows: 1,
      range: { startRow: 2, endRow: 6, startColumn: 1, endColumn: 4 },
      criteria: [{ column: 1, operator: 'eq', value: 'North' }],
    });
    const book = await createWorkbook();
    try {
      await book.importJSON(result.file);
      const [orders, regions, plain] = book.getSheets();
      expect(await orders.range('A2:B4').getValues()).toEqual([
        ['Desk', 42],
        ['Lamp', 25],
        ['Cable', 10],
      ]);
      expect(await regions.range('B4:D6').getValues()).toEqual([
        ['North', 'Jan', 30],
        ['South', 'Jan', 20],
        ['North', 'Feb', 10],
      ]);
      expect(await plain.range('A1:A2').getValues()).toEqual([['Unfiltered'], [9]]);
      expect((await book.getCell(orders.id, 1, 1))?.numberFormat).toBe('0.00');
    } finally {
      await book.deleteStorage();
    }
  },
);

it('scopes filter and sort reporting while counting declared table package parts', () => {
  const bytes = readFileSync('benchmarks/xlsx-workbook-structures-reader-2026-12-03/source.xlsx');
  const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  const files = input.files!;
  const edit = (path: string, mutate: (xml: string) => string) => {
    const xml = new TextDecoder().decode(files[path].content);
    const changed = mutate(xml);
    expect(changed).not.toBe(xml);
    files[path].content = new TextEncoder().encode(changed);
  };
  delete files['xl/tables/table1.xml'];
  files['xl/other/custom-table.bin'] = files['xl/tables/table2.xml'];
  edit('[Content_Types].xml', (xml) =>
    xml.replace('/xl/tables/table1.xml', '/xl/other/custom-table.bin'),
  );
  edit('xl/worksheets/sheet2.xml', (xml) =>
    xml.replace(/(<sortState\b[^>]*>.*?<\/sortState>)(<\/autoFilter>)/, '$2$1'),
  );
  edit('xl/worksheets/sheet3.xml', (xml) =>
    xml.replace(
      '</worksheet>',
      '<extLst><ext><autoFilter ref="A1:A2"/></ext></extLst></worksheet>',
    ),
  );
  const result = fromSheetJS(input);
  expect(result.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_TABLE_PARTS_DROPPED', count: 2 }),
  );
  for (const code of ['XLSX_WORKSHEET_FILTER_IMPORTED', 'XLSX_WORKSHEET_SORT_STATE_DROPPED']) {
    const [issue, ...duplicates] = result.report.issues.filter((issue) => issue.code === code);
    expect(issue).toMatchObject({ sheetId: result.file.sheets[1].id, address: 'B3', count: 1 });
    expect(duplicates).toHaveLength(0);
  }
  edit('xl/worksheets/sheet2.xml', (xml) =>
    xml.replace('<autoFilter ', '<autoFilter xmlns="urn:foreign" '),
  );
  const incomplete = fromSheetJS(input);
  expect(incomplete.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_WORKSHEET_FILTER_INSPECTION_INCOMPLETE', count: 1 }),
  );
  expect(
    incomplete.report.issues.some(({ code }) => code === 'XLSX_WORKSHEET_FILTER_IMPORTED'),
  ).toBe(false);
  const parsedOnly = fromSheetJS({ ...input, files: undefined }).report.issues;
  expect(parsedOnly).toContainEqual(
    expect.objectContaining({ code: 'UNSUPPORTED_METADATA', feature: '!autofilter' }),
  );
  expect(parsedOnly.some(({ code }) => code === 'XLSX_TABLE_PARTS_DROPPED')).toBe(false);
});

it.each(['source.xlsx', 'source-calc.xlsx'])(
  'restores scoped XLSX filters and the separate hidden flag in %s',
  async (name) => {
    const bytes = readFileSync(`benchmarks/xlsx-worksheet-filter-reader-2026-12-03/${name}`);
    const input = XLSX.read(bytes, { bookFiles: true, cellStyles: false, sheetStubs: true });
    const { file, report } = fromSheetJSWithRules(input);
    const [orders, options, mixed] = file.sheets;
    expect(orders.filter).toEqual({
      mode: 'all',
      headerRows: 1,
      range: { startRow: 2, endRow: 7, startColumn: 1, endColumn: 3 },
      criteria: [
        { column: 1, operator: 'eq', value: 'North' },
        { column: 2, operator: 'gte', value: 10 },
        { column: 2, operator: 'lt', value: 40 },
      ],
    });
    expect(options.filter).toEqual({
      mode: 'any',
      headerRows: 1,
      range: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 1 },
      criteria: [
        { column: 0, operator: 'isBlank' },
        { column: 0, operator: 'eq', value: 'Open' },
        { column: 0, operator: 'eq', value: 'Review' },
      ],
    });
    expect(mixed.filter).toBeNull();
    expect(report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          code: 'XLSX_WORKSHEET_FILTER_IMPORTED',
          sheetId: orders.id,
          action: 'approximated',
          address: 'B3',
        }),
        expect.objectContaining({
          code: 'XLSX_WORKSHEET_FILTER_DROPPED',
          sheetId: mixed.id,
          action: 'dropped',
          address: 'A1',
        }),
      ]),
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [first, second] = book.getSheets();
      const manual = () => {
        const sheet = book.sheetData(first.id);
        return sheet.rows[sheet.rowOrder[3]]?.hidden;
      };
      expect(book.filteredRows(first.id)).toEqual([4, 5]);
      expect(book.filteredRows(second.id)).toEqual([2]);
      expect(manual()).toBe(true);
      await first.range('C6').setValues([[12]]);
      expect(book.filteredRows(first.id)).toEqual([4]);
      await first.setFilter(null);
      expect(book.filteredRows(first.id)).toEqual([]);
      expect(manual()).toBe(true);
      await book.undo();
      expect(book.filteredRows(first.id)).toEqual([4]);
    } finally {
      await book.deleteStorage();
    }
  },
);

function xlsxHiddenRows(sheet: XLSX.WorkSheet) {
  return sheet['!rows']?.flatMap((row, index) => (row?.hidden ? [index + 1] : [])) ?? [];
}

it('writes scoped worksheet criteria and their visibility without moving rows', async () => {
  const bytes = readFileSync('benchmarks/xlsx-worksheet-filter-reader-2026-12-03/source.xlsx');
  const input = XLSX.read(bytes, { bookFiles: true, cellStyles: false, sheetStubs: true });
  const { file } = fromSheetJSWithRules(input);
  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [orders, options] = book.getSheets();
    await orders.range('C6').setFormulas([['6+6']]);
    await orders.setFreeze(2, 1);
    const native = await book.toNativeJSON();
    const before = book.revision;
    const result = writeXlsx(native, XLSX);
    expect(book.revision).toBe(before);
    const output = XLSX.read(result.bytes, { bookFiles: true, cellStyles: true, sheetStubs: true });
    expect(xlsxHiddenRows(output.Sheets.Orders)).toEqual([4, 5]);
    expect(xlsxHiddenRows(output.Sheets.Options)).toEqual([3]);
    expect(output.Sheets.Orders.C6.f).toBe('6+6');
    expect(output.Sheets.Orders.C8.v).toBe(1);
    expect(
      result.report.issues.filter(({ code }) => code === 'XLSX_WORKSHEET_FILTER_EXPORTED'),
    ).toEqual([
      expect.objectContaining({ action: 'approximated', address: 'B3' }),
      expect.objectContaining({ action: 'approximated', address: 'A1' }),
    ]);
    expect(() => writeXlsx(native, XLSX, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({
        details: expect.objectContaining({
          issues: expect.arrayContaining([
            expect.objectContaining({ code: 'XLSX_WORKSHEET_FILTER_EXPORTED' }),
          ]),
        }),
      }),
    );
    const reread = fromSheetJSWithRules(output).file;
    expect(reread.sheets[0].filter).toEqual(native.sheets[0].filter);
    expect(reread.sheets[0].freeze).toEqual({ rows: 2, columns: 1 });
    expect(reread.sheets[1].filter).toEqual(native.sheets[1].filter);
    expect(reread.sheets[2].filter).toBeNull();
    expect(await options.range('A6').getValues()).toEqual([['Outside']]);
  } finally {
    await book.deleteStorage();
  }
});

it('omits unsupported or unpatchable filters without baking their hidden rows', async () => {
  const book = await createWorkbook();
  try {
    const [sheet] = book.getSheets();
    const range = sheet.range('A1:B5').bounds;
    await sheet.range('A1:B3').setValues([
      ['Status', 'Units'],
      ['Open', 2],
      ['Closed', 8],
    ]);
    await sheet.setRowHidden(1, true);
    await sheet.setFilter({
      mode: 'all',
      headerRows: 1,
      range,
      criteria: [{ column: 0, operator: 'eq', value: 'Open' }],
    });
    const file = await book.toNativeJSON();
    const native = writeXlsx(file, XLSX);
    const parsed = XLSX.read(native.bytes, { cellStyles: true });
    expect(xlsxHiddenRows(parsed.Sheets[sheet.name])).toEqual([2, 3, 4, 5]);
    const fallback = writeXlsx(file, {
      ...XLSX,
      write(input, options) {
        return XLSX.write(input, { ...options, compression: true });
      },
    });
    expect(fallback.report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_WORKSHEET_FILTER_PATCH_SKIPPED',
        action: 'dropped',
      }),
    );
    const fallbackSheet = XLSX.read(fallback.bytes, { cellStyles: true }).Sheets[sheet.name];
    expect(fallbackSheet['!autofilter']).toBeUndefined();
    expect(xlsxHiddenRows(fallbackSheet)).toEqual([2]);
    await sheet.setFilter({
      mode: 'any',
      headerRows: 1,
      range,
      criteria: [
        { column: 0, operator: 'eq', value: 'Open' },
        { column: 1, operator: 'gte', value: 7 },
      ],
    });
    const unsupported = writeXlsx(await book.toNativeJSON(), XLSX);
    expect(unsupported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'VIEW_NOT_EXPORTED', action: 'dropped' }),
    );
    expect(XLSX.read(unsupported.bytes).Sheets[sheet.name]['!autofilter']).toBeUndefined();
  } finally {
    await book.deleteStorage();
  }
});

it('declines ambiguous and unsupported raw filter representations', () => {
  const bytes = readFileSync('benchmarks/xlsx-worksheet-filter-reader-2026-12-03/source.xlsx');
  for (const mutate of [
    (xml: string) => xml.replace('ref="B3:C7"', 'ref="C7:B3"'),
    (xml: string) => xml.replace('val="North"', 'val="100"'),
    (xml: string) => xml.replace('and="1"', 'and="0"'),
    (xml: string) => xml.replace('colId="1"', 'colId="0"'),
    (xml: string) => xml.replace('hidden="1"', 'hidden="bogus"'),
    (xml: string) => xml.replace('<row r="5">', '<row r="4">'),
    (xml: string) => xml.replace('<filters ', '<filters xmlns="urn:other" '),
  ]) {
    const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
    const entry = input.files!['xl/worksheets/sheet1.xml'];
    const xml = new TextDecoder().decode(entry.content);
    const changed = mutate(xml);
    expect(changed).not.toBe(xml);
    entry.content = new TextEncoder().encode(changed);
    const { file, report } = fromSheetJS(input);
    expect(file.sheets[0].filter).toBeNull();
    expect(report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_WORKSHEET_FILTER_DROPPED',
        sheetId: file.sheets[0].id,
      }),
    );
  }
});

it('keeps generated number formats and reports unsupported or unverified XLSX base style patches', async () => {
  const book = await createWorkbook();
  try {
    const [sheet] = book.getSheets();
    await sheet.range('A1:C1').setValues([[1234.5, 0.25, 127]]);
    await sheet.range('A1').setStyle({ bold: true, numberFormat: '#,##0.00' });
    await sheet.range('B1').setStyle({ bold: true, fontSize: 16, numberFormat: '0.0%' });
    await sheet.range('C1').setStyle({ bold: true, numberFormat: '#,##0.00' });
    await sheet.range('A2').setStyle({ italic: true, background: '#abcdee' });
    await sheet.setFreeze(1, 1);
    await sheet.setConditionalFormats([
      {
        id: 'high',
        range: sheet.range('A1').bounds,
        condition: { kind: 'number', operator: 'gt', first: 2000 },
        style: { background: '#ff0000' },
        stopIfTrue: false,
      },
    ]);
    const input = await book.toNativeJSON();
    const bytes = writeXlsx(input, XLSX, { unsupported: 'strict' }).bytes;
    const parsed: SheetJSWorkbook = XLSX.read(bytes, {
      bookFiles: true,
      cellNF: true,
      sheetStubs: true,
    });
    const [name] = parsed.SheetNames;
    expect(parsed.Sheets[name].A1.z).toBe('#,##0.00');
    expect(parsed.Sheets[name].B1.z).toBe('0.0%');
    expect(parsed.Sheets[name].C1.z).toBe('#,##0.00');
    expect(parsed.Sheets[name].A2.t).toBe('z');
    const xml = new TextDecoder().decode(parsed.files!['xl/worksheets/sheet1.xml'].content);
    const slot = (ref: string) => new RegExp(`<c r="${ref}" s="(\\d+)"`).exec(xml)?.[1];
    expect(slot('A1')).toBeTruthy();
    expect(slot('A1')).toBe(slot('C1'));
    expect(slot('A1')).not.toBe(slot('B1'));
    const reimported = fromSheetJSWithRules(parsed).file;
    expect(reimported.styles).toContainEqual({ bold: true, fontSize: 16 });
    expect(reimported.sheets[0].freeze).toEqual({ rows: 1, columns: 1 });
    expect(reimported.schemaVersion === 5 && reimported.sheets[0].conditionalFormats).toMatchObject(
      [
        {
          condition: { kind: 'number', operator: 'gt', first: 2000 },
          style: { background: '#ff0000' },
        },
      ],
    );
    const compressed = {
      ...XLSX,
      write: (workbook: XLSX.WorkBook) =>
        XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
    };
    expect(writeXlsx(input, compressed).report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_BASE_STYLE_PATCH_SKIPPED', count: 4 }),
    );
    expect(() => writeXlsx(input, compressed, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const unverified = {
      ...XLSX,
      CFB: {
        ...XLSX.CFB,
        read: (data: Uint8Array, options: { type: 'array' }) => {
          const archive = XLSX.CFB.read(data, options);
          const index = archive.FullPaths.indexOf('Root Entry/xl/worksheets/sheet1.xml');
          const content = new TextDecoder().decode(archive.FileIndex[index].content);
          archive.FileIndex[index].content = new TextEncoder().encode(
            content.replace('<c r="A2"', '<c  r="A2"'),
          );
          return archive;
        },
      },
    };
    const fallback = writeXlsx(input, unverified);
    expect(fallback.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_BASE_STYLE_PATCH_SKIPPED', count: 4 }),
    );
    expect(XLSX.read(fallback.bytes, { cellNF: true }).Sheets[name].A1.z).toBe('#,##0.00');
    expect(
      fromSheetJSWithRules(XLSX.read(fallback.bytes, { bookFiles: true })).file.schemaVersion,
    ).toBe(5);
    await sheet.range('A1').setStyle({ bold: true, border: true });
    const withBorder = await book.toNativeJSON();
    const outlined = writeXlsx(withBorder, XLSX, { unsupported: 'strict' });
    expect(outlined.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_BASE_STYLES_EXPORTED', count: 4 }),
    );
    const restored = fromSheetJSWithRules(XLSX.read(outlined.bytes, { bookFiles: true })).file;
    expect(restored.styles).toContainEqual({ bold: true, border: true });
  } finally {
    await book.deleteStorage();
  }
});

it('round-trips uniform thin outlines and reports unrepresentable sides and colors', async () => {
  for (const name of ['source.xlsx', 'calc-saved.xlsx']) {
    const input = XLSX.read(
      readFileSync(`benchmarks/xlsx-uniform-border-reader-2026-12-03/${name}`),
      { bookFiles: true, sheetStubs: true, cellNF: true },
    );
    const { file, report } = fromSheetJSWithRules(input);
    expect(report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_BORDER_COLOR_APPROXIMATED', count: 1 }),
    );
    if (name === 'source.xlsx') {
      expect(report.issues).toContainEqual(
        expect.objectContaining({ code: 'STYLE_NOT_IMPORTED', count: 5, address: 'D1' }),
      );
    }
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      expect(
        (await sheet.getConditionalStyles('A1:H1')).map((style) => style.border === true),
      ).toEqual([true, true, true, false, false, false, false, name === 'calc-saved.xlsx']);
      expect(await sheet.getConditionalStyles('D1')).toContainEqual(
        expect.objectContaining({ bold: true }),
      );
      expect(await sheet.getConditionalStyles('B1')).toEqual([
        { bold: true, border: true, borderColor: '#222222' },
      ]);
      expect(
        exportRange(await book.toJSON(), { sheetId: sheet.id, format: 'html' }).text,
      ).toContain('border:1px solid #222222');
      expect((await book.getCell(sheet.id, 1, 1))?.input).toEqual({ type: 'blank' });
      expect((await sheet.getConditionalStyles('B2'))[0].border).toBe(true);
      const output = writeXlsx(await book.toNativeJSON(), XLSX);
      const xlsx: SheetJSWorkbook = XLSX.read(output.bytes, {
        bookFiles: true,
        sheetStubs: true,
        cellNF: true,
      });
      const styles = new TextDecoder().decode(xlsx.files!['xl/styles.xml'].content);
      expect(styles).toContain('<borders count="3">');
      expect(styles.match(/rgb="FF8CA098"/g)).toHaveLength(4);
      expect(styles.match(/rgb="FF222222"/g)).toHaveLength(4);
      expect(xlsx.Sheets['Border profiles'].A1.z).toBe('0.00');
      const reopened = fromSheetJSWithRules(xlsx);
      expect(
        reopened.report.issues.some(({ code }) => code === 'XLSX_BORDER_COLOR_APPROXIMATED'),
      ).toBe(false);
      await book.importJSON(reopened.file);
      const [restored] = book.getSheets();
      expect(
        (await restored.getConditionalStyles('A1:H1')).map((style) => style.border === true),
      ).toEqual([true, true, true, false, false, false, false, name === 'calc-saved.xlsx']);
      expect((await restored.getConditionalStyles('B2'))[0].border).toBe(true);
      expect((await restored.getConditionalStyles('B1'))[0].borderColor).toBe('#222222');
    } finally {
      await book.deleteStorage();
    }
  }
});

it('omits an outline whose side contains malformed raw style data', () => {
  const input: SheetJSWorkbook = XLSX.read(
    readFileSync('benchmarks/xlsx-uniform-border-reader-2026-12-03/source.xlsx'),
    { bookFiles: true, sheetStubs: true },
  );
  const part = input.files!['xl/styles.xml'];
  const xml = new TextDecoder().decode(part.content);
  const needle = '<left style="thin"><color rgb="FF8CA098"/></left>';
  expect(xml).toContain(needle);
  part.content = new TextEncoder().encode(
    xml.replace(needle, '<left style="thin">unexpected</left>'),
  );
  const { report } = fromSheetJSWithRules(input);
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'STYLE_NOT_IMPORTED', count: 7, address: 'A1' }),
  );
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_BORDER_COLOR_APPROXIMATED', count: 1 }),
  );
});

it('discloses literal boolean round-trip differences without rewriting the exported cells', () => {
  const sheet = XLSX.utils.aoa_to_sheet([[true, false, 'TRUE()']]);
  const { file } = fromSheetJS(XLSX.utils.book_new(sheet, 'Orders'));
  const { report, workbook } = toSheetJS(file);
  expect(workbook.Sheets.Orders.A1).toMatchObject({ t: 'b', v: true });
  expect(workbook.Sheets.Orders.B1).toMatchObject({ t: 'b', v: false });
  expect(workbook.Sheets.Orders.C1).toMatchObject({ t: 's', v: 'TRUE()' });
  expect(report.issues.filter((issue) => issue.code === 'BOOLEAN_LITERAL_INTEROP')).toEqual([
    expect.objectContaining({ action: 'approximated', address: 'A1', count: 2 }),
  ]);
  expect(() => toSheetJS(file, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('identifies the pinned XLSX writer sheet-name restrictions without rejecting valid internal apostrophes', () => {
  for (const name of [
    '',
    'x'.repeat(32),
    "'prefix",
    "suffix'",
    'HiStOrY',
    'bad:name',
    'a/b',
    'a\\b',
    'a?b',
    'a*b',
    'a[b]',
    null as any,
  ])
    expect(unsupportedXlsxSheetName(name), String(name)).toBe(true);
  for (const name of ['Sheet', "O'Brien", 'History 2', 'x'.repeat(31)])
    expect(unsupportedXlsxSheetName(name), name).toBe(false);
});

it('counts independent workbook- and sheet-scoped defined names as dropped', () => {
  const source = XLSX.read(readFileSync('benchmarks/xlsx-defined-names-openpyxl-2026-11-12.xlsx'), {
    type: 'buffer',
    bookFiles: true,
  });
  const imported = fromSheetJS(source);
  expect(imported.report.issues).toContainEqual(
    expect.objectContaining({ code: 'NAMES_UNSUPPORTED', action: 'dropped', count: 3 }),
  );
  expect(imported.report.summary.dropped).toBe(3);
  expect(toSheetJS(imported.file).report.issues).toContainEqual(
    expect.objectContaining({ code: 'NAMES_UNSUPPORTED', action: 'dropped', count: 3 }),
  );
  expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
  for (const names of ['invalid', { length: 2 }, 5, [null], [{}], [{ Name: '' }], new Array(1)]) {
    const invalid = { ...source, Workbook: { ...source.Workbook, Names: names } };
    expect(() => fromSheetJS(invalid)).toThrow('Invalid defined-name collection');
  }
});

it('round-trips absolute named rectangles, local shadowing, and broken targets through XLSX', () => {
  const source = {
    SheetNames: ["O'Brien", 'Other'],
    Sheets: {
      "O'Brien": {
        '!ref': 'A1:B3',
        A1: { t: 'n', v: 3 },
        A2: { t: 'n', v: 5 },
        B1: { t: 'n', f: 'SUM(Forecast)' },
        B2: { t: 'n', f: '-LocalValue^2' },
        B3: { t: 'n', f: 'Missing' },
      },
      Other: { '!ref': 'A1', A1: { t: 'n', f: "SUM(Forecast)+'O''Brien'!LocalValue" } },
    },
    Workbook: {
      Names: [
        { Name: 'Forecast', Sheet: null, Ref: "'O''Brien'!$A$1:$A$2" },
        { Name: 'Forecast', Sheet: 0, Ref: "'O''Brien'!$A$2" },
        { Name: 'LocalValue', Sheet: 0, Ref: "'O''Brien'!$A$1" },
        { Name: 'Missing', Ref: '#REF!' },
        { Name: 'BlankTarget', Ref: "'O''Brien'!$B$150" },
      ],
    },
  };
  const first = fromSheetJSWithRules(source, { unsupported: 'strict' });
  expect(first.file.schemaVersion).toBe(6);
  const written = writeXlsx(first.file, XLSX);
  expect(written.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_NAMED_RANGES_EXPORTED',
      count: 5,
    }),
  );
  const parsed = XLSX.read(written.bytes, { type: 'array', bookFiles: true });
  expect(parsed.Workbook?.Names).toEqual(
    source.Workbook.Names.map(({ Sheet, ...rest }) => (Sheet == null ? rest : { ...rest, Sheet })),
  );
  const second = fromSheetJSWithRules(parsed, { unsupported: 'strict' });
  for (const { file, report } of [first, second]) {
    expect(report.summary.dropped).toBe(0);
    const reader = new FileReader(file);
    const [data, other] = file.sheets;
    expect(reader.getSheetById(data.id)?.range('B1:B3').getValues()).toEqual([
      [5],
      [9],
      [{ error: '#REF!' }],
    ]);
    expect(reader.getSheetById(other.id)?.range('A1').getValues()).toEqual([[11]]);
    expect(reader.getSheetById(data.id)?.range('B150').getValues()).toEqual([[null]]);
  }
  if (first.file.schemaVersion !== 6) throw new Error('Expected named-range workbook');
  const withRules = structuredClone(first.file);
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };
  withRules.sheets[0].validation.push({
    id: 'named-validation',
    range,
    rule: { kind: 'formula', expression: 'A1<=LocalValue', allowBlank: false, policy: 'reject' },
  });
  withRules.sheets[0].conditionalFormats.push({
    id: 'named-conditional',
    range,
    condition: { kind: 'formula', expression: 'A1=LocalValue' },
    style: { bold: true },
    stopIfTrue: false,
  });
  const { report } = writeXlsx(withRules, XLSX);
  expect(report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'XLSX_NAMED_RANGES_EXPORTED', count: 5 }),
      expect.objectContaining({ code: 'XLSX_VALIDATION_NOT_EXPORTED', count: 1 }),
      expect.objectContaining({ code: 'XLSX_CONDITIONAL_NOT_EXPORTED', count: 1 }),
    ]),
  );
});

it('reports unsupported definitions without letting a formula fall through a lost local shadow', () => {
  const source = {
    SheetNames: ['First', 'Second'],
    Sheets: {
      First: { '!ref': 'A1:B1', A1: { t: 'n', v: 4 }, B1: { t: 'n', f: 'Units+1' } },
      Second: {
        '!ref': 'A1:A3',
        A1: { t: 'n', f: 'Units+1' },
        A2: { t: 'n', f: 'Dup' },
        A3: { t: 'n', f: 'Relative' },
      },
    },
    Workbook: {
      Names: [
        { Name: 'Units', Ref: 'First!$A$1', Comment: 'Published units', Hidden: true },
        { Name: 'Units', Sheet: 0, Ref: 'SUM(First!$A$1)' },
        { Name: 'Dup', Ref: 'First!$A$1' },
        { Name: 'DUP', Ref: 'First!$A$1' },
        { Name: 'Relative', Ref: 'First!A1' },
        { Name: 'Union', Ref: 'First!$A$1,Second!$A$2' },
        { Name: 'External', Ref: "'[elsewhere.xlsx]First'!$A$1" },
      ],
    },
  };
  const { file, report } = fromSheetJSWithRules(source);
  expect(file).toMatchObject({ schemaVersion: 6, namedRanges: [{ name: 'Units' }] });
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'NAMES_UNSUPPORTED', count: 6 }),
  );
  expect(report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'XLSX_DEFINED_NAME_COMMENTS_DROPPED', count: 1 }),
      expect.objectContaining({ code: 'XLSX_DEFINED_NAME_VISIBILITY_DROPPED', count: 1 }),
    ]),
  );
  const reader = new FileReader(file);
  expect(reader.value(file.sheets[0].id, 0, 1)).toEqual({ error: '#NAME?' });
  expect(reader.value(file.sheets[1].id, 0, 0)).toBe(5);
  expect(() => fromSheetJSWithRules(source, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('reports formulas that reference independently authored defined names without flagging quoted text', () => {
  const source = XLSX.read(
    readFileSync('benchmarks/xlsx-defined-name-formulas-openpyxl-2026-11-12.xlsx'),
    {
      type: 'buffer',
      bookFiles: true,
      sheetStubs: true,
      cellStyles: true,
    },
  );
  const imported = fromSheetJS(source);
  expect(imported.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'DEFINED_NAME_REFERENCE_DROPPED',
      action: 'dropped',
      address: 'B1',
      count: 2,
    }),
  );
  expect(imported.report.issues).toContainEqual(
    expect.objectContaining({ code: 'NAMES_UNSUPPORTED', count: 3 }),
  );
  const output = toSheetJS(imported.file);
  expect(output.report.issues).toContainEqual(
    expect.objectContaining({ code: 'DEFINED_NAME_REFERENCE_DROPPED', count: 2 }),
  );
});

it('limits local defined-name warnings to their sheet and discloses an incomplete index', () => {
  const source = {
    SheetNames: ['First', 'Second'],
    Sheets: {
      First: { '!ref': 'A1', A1: { t: 'n', f: 'LocalOnly+1', v: 0 } },
      Second: {
        '!ref': 'A1:A2',
        A1: { t: 'n', f: 'LocalOnly+1', v: 0 },
        A2: { t: 'n', f: 'GlobalName+1', v: 0 },
      },
    },
    Workbook: {
      Names: [{ Name: 'LocalOnly', Sheet: 0 }, { Name: 'GlobalName' }, { Name: 'not valid' }],
    },
  };
  const result = fromSheetJS(source);
  const references = result.report.issues.filter(
    (issue) => issue.code === 'DEFINED_NAME_REFERENCE_DROPPED',
  );
  expect(references.map((issue) => [issue.sheetId, issue.address, issue.count])).toEqual([
    [result.file.sheets[0].id, 'A1', 1],
    [result.file.sheets[1].id, 'A2', 1],
  ]);
  expect(result.report.issues).toContainEqual(
    expect.objectContaining({ code: 'DEFINED_NAME_SCAN_INCOMPLETE' }),
  );
});

it('reports an independently authored sheet-qualified local name but not external or cell references', () => {
  const source = XLSX.read(
    readFileSync('benchmarks/xlsx-qualified-names-openpyxl-2026-11-12.xlsx'),
    {
      type: 'buffer',
      bookFiles: true,
      sheetStubs: true,
      cellStyles: true,
    },
  );
  const result = fromSheetJS(source);
  const issues = result.report.issues.filter(
    (issue) => issue.code === 'DEFINED_NAME_REFERENCE_DROPPED',
  );
  expect(issues).toHaveLength(1);
  expect(issues[0]).toMatchObject({ sheetId: result.file.sheets[1].id, address: 'A1', count: 1 });
  expect(result.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'UNSUPPORTED_EXTERNAL_OR_STRUCTURED_REFERENCE',
      address: 'A3',
    }),
  );
});

it('reports an independently authored sheet-qualified global name without flagging controls', () => {
  const source = XLSX.read(
    readFileSync('benchmarks/xlsx-qualified-global-openpyxl-2026-11-12.xlsx'),
    {
      type: 'buffer',
      bookFiles: true,
      sheetStubs: true,
      cellStyles: true,
    },
  );
  const result = fromSheetJS(source);
  const issues = result.report.issues.filter(
    (issue) => issue.code === 'DEFINED_NAME_REFERENCE_DROPPED',
  );
  expect(issues).toHaveLength(1);
  expect(issues[0]).toMatchObject({ sheetId: result.file.sheets[1].id, address: 'A1', count: 1 });
  expect(result.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'UNSUPPORTED_EXTERNAL_OR_STRUCTURED_REFERENCE',
      address: 'A4',
    }),
  );
  expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('reports independently authored Unicode name references by sheet without flagging controls', () => {
  const source = XLSX.read(readFileSync('benchmarks/xlsx-unicode-names-openpyxl-2026-11-12.xlsx'), {
    type: 'buffer',
    bookFiles: true,
    sheetStubs: true,
    cellStyles: true,
  });
  const result = fromSheetJS(source);
  const issues = result.report.issues.filter(
    (issue) => issue.code === 'DEFINED_NAME_REFERENCE_DROPPED',
  );
  expect(issues.map(({ sheetId, address, count }) => [sheetId, address, count])).toEqual([
    [result.file.sheets[0].id, 'B1', 2],
    [result.file.sheets[1].id, 'A1', 2],
  ]);
  expect(result.report.issues).not.toContainEqual(
    expect.objectContaining({ code: 'DEFINED_NAME_SCAN_INCOMPLETE' }),
  );
  expect(result.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'UNSUPPORTED_EXTERNAL_OR_STRUCTURED_REFERENCE',
      address: 'A4',
    }),
  );
  expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('reports independently authored backslash-prefixed names without flagging controls', () => {
  const source = XLSX.read(
    readFileSync('benchmarks/xlsx-backslash-names-openpyxl-2026-11-12.xlsx'),
    {
      type: 'buffer',
      bookFiles: true,
      sheetStubs: true,
      cellStyles: true,
    },
  );
  const result = fromSheetJS(source);
  const issues = result.report.issues.filter(
    (issue) => issue.code === 'DEFINED_NAME_REFERENCE_DROPPED',
  );
  expect(issues.map(({ sheetId, address, count }) => [sheetId, address, count])).toEqual([
    [result.file.sheets[0].id, 'B1', 2],
    [result.file.sheets[1].id, 'A1', 2],
  ]);
  expect(result.report.issues).not.toContainEqual(
    expect.objectContaining({ code: 'DEFINED_NAME_SCAN_INCOMPLETE' }),
  );
  expect(result.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'UNSUPPORTED_EXTERNAL_OR_STRUCTURED_REFERENCE',
      address: 'A4',
    }),
  );
  expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('reports long serialized formulas at the observed reader boundary', () => {
  const formulas = [8191, 8192, 8193].map(
    (length) => (length % 2 ? '1' : '+1') + '+0'.repeat(Math.floor((length - 1) / 2)),
  );
  const source = {
    SheetNames: ['Length'],
    Sheets: {
      Length: {
        '!ref': 'A1:A3',
        A1: { t: 'n', f: formulas[0], v: 1 },
        A2: { t: 'n', f: formulas[1], v: 1 },
        A3: { t: 'n', f: formulas[2], v: 1 },
      },
    },
  };
  const file = fromSheetJS(source).file;
  const converted = toSheetJS(file);
  expect(converted.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_FORMULA_LENGTH_INTEROP', count: 2, address: 'A2' }),
  );
  for (let i = 0; i < formulas.length; i++)
    expect(converted.workbook.Sheets.Length[`A${i + 1}`].f).toBe(formulas[i]);
  expect(() => toSheetJS(file, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('reports and blocks XLSX text beyond the writer limit before invoking the writer', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Text', rows: 3, columns: 1 }] });
  try {
    const sheet = book.getSheets()[0];
    await sheet
      .range('A1:A3')
      .setValues([['a'.repeat(32767)], ['b'.repeat(32768)], ['😀'.repeat(16384)]]);
    const file = await book.toJSON();
    const report = toSheetJS(file).report;
    expect(report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_TEXT_LENGTH_BLOCKED',
        action: 'blocked',
        address: 'A2',
        count: 2,
      }),
    );
    expect(report.summary.blocked).toBe(2);
    const writer = { ...XLSX, write: vi.fn() };
    expect(() => writeXlsx(file, writer)).toThrow(
      expect.objectContaining({
        code: 'UNSUPPORTED_FEATURE',
        message: expect.stringContaining('First location: Text!A2'),
        details: report,
      }),
    );
    expect(() => writeXlsx(file, writer, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_FEATURE', details: report }),
    );
    expect(writer.write).not.toHaveBeenCalled();
    await sheet.range('A2:A3').clear({ all: true });
    const bytes = writeXlsx(await book.toJSON(), XLSX).bytes;
    expect(XLSX.read(bytes, { type: 'array' }).Sheets.Text.A1.v).toBe('a'.repeat(32767));
  } finally {
    await book.deleteStorage();
  }
});

it('discards retained worksheets after an XLSX text blocker without changing the report', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'First' }, { name: 'Second' }] });
  try {
    const [first, second] = book.getSheets();
    await first.range('A1:B1').setValues([[42, '_x0041_']]);
    await second.range('A1:B1').setValues([['x'.repeat(32768), 7]]);
    const file = await book.toJSON();
    const full = buildSheetJS(file, {}, true);
    const rejected = buildSheetJS(file, {}, true, false, true);
    expect(rejected.report).toEqual(full.report);
    expect(rejected.xlsxTextTooLong).toEqual({ sheetName: 'Second', address: 'A1' });
    expect(
      Object.values(rejected.workbook.Sheets).flatMap((sheet) => Object.keys(sheet)),
    ).not.toContain('A1');
    expect(full.workbook.Sheets.First.A1.v).toBe(42);
    expect(full.workbook.Sheets.Second.B1.v).toBe(7);
    await second.range('A1').setValues([['valid']]);
    const valid = buildSheetJS(await book.toJSON(), {}, true, false, true);
    expect(valid.xlsxTextTooLong).toBeUndefined();
    expect(valid.workbook.Sheets.First.A1.v).toBe(42);
    expect(valid.workbook.Sheets.Second.B1.v).toBe(7);
  } finally {
    await book.deleteStorage();
  }
});

it('reports an independently authored unfrozen active worksheet and selection', () => {
  const input = XLSX.read(readFileSync('benchmarks/xlsx-unfrozen-view-openpyxl-2026-11-12.xlsx'), {
    type: 'buffer',
    bookFiles: true,
  });
  const converted = fromSheetJS(input);
  expect(converted.file.sheets[0].freeze).toEqual({ rows: 0, columns: 0 });
  expect(converted.report.issues).toContainEqual(
    expect.objectContaining({ code: 'WORKSHEET_ACTIVE_TAB_DROPPED' }),
  );
  expect(converted.report.issues).toContainEqual(
    expect.objectContaining({ code: 'WORKSHEET_SELECTION_DROPPED' }),
  );
  expect(() => fromSheetJS(input, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('reports and blocks names rejected by the XLSX writer without renaming references', async () => {
  const book = await createWorkbook({
    sheets: [
      { name: "'Prefix" },
      { name: "Suffix'" },
      { name: 'HiStOrY' },
      { name: "O'Brien" },
      { name: 'History 2' },
    ],
  });
  try {
    const sheets = book.getSheets();
    await sheets[2].range('A1').setValues([[6]]);
    await sheets[3].range('A1').setFormulas([["'HiStOrY'!A1+1"]]);
    expect(await sheets[3].range('A1').getValues()).toEqual([[7]]);
    const file = await book.toJSON(),
      before = structuredClone(file);
    const converted = toSheetJS(file);
    const blocked = converted.report.issues.filter(
      (issue) => issue.code === 'XLSX_SHEET_NAME_BLOCKED',
    );
    expect(converted.report.summary.blocked).toBe(3);
    expect(blocked.map((issue) => issue.sheetId)).toEqual(
      sheets.slice(0, 3).map((sheet) => sheet.id),
    );
    expect(converted.workbook.SheetNames).toEqual(sheets.map((sheet) => sheet.name));
    expect(() => toSheetJS(file, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const writer = {
      ...XLSX,
      write: vi.fn(() => {
        throw new Error('writer must not run');
      }),
    };
    let failure: unknown;
    try {
      writeXlsx(file, writer);
    } catch (error) {
      failure = error;
    }
    expect(failure).toMatchObject({
      code: 'UNSUPPORTED_FEATURE',
      message: expect.stringContaining('Rename sheets'),
      details: { summary: { blocked: 3 } },
    });
    expect(writer.write).not.toHaveBeenCalled();
    expect(file).toEqual(before);
    await book.renameSheet(sheets[0].id, 'Prefix');
    await book.renameSheet(sheets[1].id, 'Suffix');
    await book.renameSheet(sheets[2].id, 'Archive');
    expect(await sheets[3].range('A1').getValues()).toEqual([[7]]);
    const exported = writeXlsx(await book.toJSON(), XLSX);
    expect(exported.report.summary.blocked).toBe(0);
    const parsed = XLSX.read(exported.bytes, { type: 'array' });
    expect(parsed.SheetNames).toEqual(['Prefix', 'Suffix', 'Archive', "O'Brien", 'History 2']);
    expect(parsed.Sheets["O'Brien"].A1.f).toContain('Archive');
  } finally {
    await book.deleteStorage();
  }
});

it('blocks an unsupported sheet name alongside grouped cell warnings', async () => {
  const book = await createWorkbook({ sheets: [{ name: "'Blocked", rows: 201, columns: 1 }] });
  try {
    await book
      .getSheets()[0]
      .range('A1:A201')
      .setValues(Array.from({ length: 201 }, () => ['x\0y']));
    const file = await book.toJSON(),
      report = toSheetJS(file).report;
    expect(report.issues).toHaveLength(2);
    expect(report.issues.some((issue) => issue.code === 'XLSX_SHEET_NAME_BLOCKED')).toBe(true);
    expect(report.summary.approximated).toBe(201);
    expect(report.summary.blocked).toBe(1);
    expect(report.omittedIssueOccurrences).toBe(0);
    const writer = {
      ...XLSX,
      write: vi.fn(() => {
        throw new Error('writer must not run');
      }),
    };
    const expectedReport = buildSheetJS(file, {}, true).report;
    const reportOnly = buildSheetJS(file, {}, true, true);
    expect(reportOnly.report).toEqual(expectedReport);
    expect(
      Object.keys(reportOnly.workbook.Sheets["'Blocked"]).filter((key) => !key.startsWith('!')),
    ).toHaveLength(0);
    expect(() => writeXlsx(file, writer)).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_FEATURE', details: expectedReport }),
    );
    expect(() => writeXlsx(file, writer, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({
        code: 'UNSUPPORTED_FEATURE',
        message: 'Strict compatibility check failed',
        details: expectedReport,
      }),
    );
    expect(writer.write).not.toHaveBeenCalled();
  } finally {
    await book.deleteStorage();
  }
});
describe('SheetJS', () => {
  it('reports potentially different power precedence on import and export', () => {
    for (const expression of [
      '2^3^2',
      '-2^2',
      '+1^++1',
      '2^(-3^2)',
      '2^3e-2^2',
      '2^+3^2',
      'SUM(2^-3,1)',
    ])
      expect(mayDifferInPowerPrecedence(expression), expression).toBe(true);
    for (const expression of [
      '2^3',
      '2^(3^2)',
      'SUM(2^3,4^5)',
      '2^3+4^5',
      '1e-3+2^3',
      '"-2^2"&"2^3^2"',
      "'a^-b'!A1+2^3",
    ])
      expect(mayDifferInPowerPrecedence(expression), expression).toBe(false);
    const source = {
      SheetNames: ['Data'],
      Sheets: {
        Data: {
          A1: { t: 'n', f: '2^3^2', v: 64 },
          A2: { t: 'n', f: '-2^2', v: 4 },
          A3: { t: 'n', f: '2^(3^2)', v: 512 },
          A4: { t: 'n', f: '2^+3^2', v: 64 },
          '!ref': 'A1:A4',
        },
      },
    };
    const imported = fromSheetJS(source);
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'IMPORT_FORMULA_PRECEDENCE_NORMALIZED', count: 3 }),
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).not.toThrow();
    const snapshot = decodeWorkbookFile(imported.file);
    for (const [index, expected] of [64, 4, 512, 64].entries()) {
      const input = snapshot.sheets[0].cells[`${index}:0`].input;
      expect(input.type).toBe('formula');
      if (input.type === 'formula')
        expect(evaluateFormula(parseFormula(input.expression), () => null)).toBe(expected);
    }
    const exported = toSheetJS(imported.file);
    expect(exported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'EXPORT_FORMULA_PRECEDENCE_NORMALIZED' }),
    );
    for (const [index, expected] of [64, 4, 512, 64].entries())
      expect(
        evaluateFormula(
          parseSpreadsheetFormula(exported.workbook.Sheets.Data[`A${index + 1}`].f),
          () => null,
        ),
      ).toBe(expected);
    const unsupported = {
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', f: 'UNKNOWN(1)^-2' }, '!ref': 'A1' } },
    };
    const fallback = fromSheetJS(unsupported);
    expect(fallback.report.issues).toContainEqual(
      expect.objectContaining({ code: 'IMPORT_FORMULA_POWER_PRECEDENCE' }),
    );
    expect(() => fromSheetJS(unsupported, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
  });
  it('preserves independently recalculated spreadsheet precedence on import', () => {
    const input = XLSX.read(
      readFileSync('benchmarks/formula-precedence-2026-11-11-libreoffice.xlsx'),
      {
        type: 'buffer',
      },
    );
    const { file } = fromSheetJS(input);
    const snapshot = decodeWorkbookFile(file);
    for (const [row, expected] of [64, 4, 512, 4].entries()) {
      const cell = snapshot.sheets[0].cells[`${row}:0`].input;
      expect(cell.type).toBe('formula');
      if (cell.type === 'formula')
        expect(evaluateFormula(parseFormula(cell.expression), () => null)).toBe(expected);
    }
  });
  it('reports formula precedence risk when a known function has an incomplete pair', () => {
    const expression = 'IFS(TRUE,2^3^2,FALSE)';
    const input = {
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', f: expression }, '!ref': 'A1' } },
    };
    const imported = fromSheetJS(input);
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'IMPORT_FORMULA_POWER_PRECEDENCE', address: 'A1' }),
    );
    expect(decodeWorkbookFile(imported.file).sheets[0].cells['0:0'].input).toEqual({
      type: 'formula',
      expression,
    });
    expect(() => fromSheetJS(input, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const exported = toSheetJS(imported.file);
    expect(exported.workbook.Sheets.Data.A1.f).toBe(`_xlfn.${expression}`);
    expect(exported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'EXPORT_FORMULA_POWER_PRECEDENCE', address: 'A1' }),
    );
  });
  it('preserves unary-plus precedence in an independently authored workbook', () => {
    const input = XLSX.read(readFileSync('benchmarks/plus-precedence-2026-11-11-source.xlsx'), {
      type: 'buffer',
      sheetStubs: true,
    });
    const { file } = fromSheetJS(input);
    const snapshot = decodeWorkbookFile(file);
    for (const [row, expected] of [64, 1].entries()) {
      const cell = snapshot.sheets[0].cells[`${row}:0`].input;
      expect(cell.type).toBe('formula');
      if (cell.type === 'formula')
        expect(evaluateFormula(parseFormula(cell.expression), () => null)).toBe(expected);
    }
    expect(snapshot.sheets[0].cells['0:0'].cached).toBeUndefined();
  });
  it('does not mistake a formula stub value for a cached calculation', () => {
    const source = {
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'z', f: 'UNKNOWN(1)', v: 0 }, '!ref': 'A1' } },
    };
    const cell = decodeWorkbookFile(fromSheetJS(source).file).sheets[0].cells['0:0'];
    expect(cell.input).toEqual({ type: 'formula', expression: 'UNKNOWN(1)' });
    expect(cell.cached).toBeUndefined();
    const file = XLSX.read(readFileSync('benchmarks/formula-uncached-openpyxl-2026-11-11.xlsx'), {
      type: 'buffer',
      sheetStubs: true,
    });
    const independent = decodeWorkbookFile(fromSheetJS(file).file).sheets[0].cells['2:0'];
    expect(independent.input).toEqual({ type: 'formula', expression: 'UNSUPPORTED(1)' });
    expect(independent.cached).toBeUndefined();
  });
  it('inspects worksheet markup without treating comments or quoted attributes as rules', () => {
    const source = {
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', v: 1 }, '!ref': 'A1' } },
      files: {
        'xl/worksheets/sheet1.xml': {
          content: new TextEncoder().encode(
            `<?xml version="1.0"?><worksheet><!-- <dataValidation/> --><![CDATA[<conditionalFormatting/>]]><x attr="> <dataValidation/>"></x><ns:dataValidation/><conditionalFormatting/></worksheet>`,
          ),
        },
      },
    };
    const { report } = fromSheetJS(source);
    expect(report.issues.filter((issue) => issue.feature === 'data-validation')).toEqual([
      expect.objectContaining({ count: 1 }),
    ]);
    expect(report.issues.filter((issue) => issue.feature === 'conditional-formatting')).toEqual([
      expect.objectContaining({ count: 1 }),
    ]);
  });
  it('finds declared worksheet parts with quoted greater-than signs in the manifest', () => {
    const encode = (text: string) => new TextEncoder().encode(text);
    const source = {
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', v: 1 }, '!ref': 'A1' } },
      files: {
        '[Content_Types].xml': {
          content: encode(
            '<Types><Override Extra=">" PartName="/xl/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
          ),
        },
        'xl/custom.xml': { content: encode('<worksheet><dataValidation/></worksheet>') },
      },
    };
    expect(fromSheetJS(source).report.issues).toContainEqual(
      expect.objectContaining({ feature: 'data-validation', count: 1 }),
    );
  });
  it('matches worksheet and manifest part names using the parser case rules', () => {
    const encode = (text: string) => new TextEncoder().encode(text);
    const source = {
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', v: 1 }, '!ref': 'A1' } },
      files: {
        '[content_types].xml': {
          content: encode(
            '<Types><Override PartName="/XL/Custom.XML" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
          ),
        },
        'xl/custom.xml': {
          content: encode('<worksheet><dataValidation/><conditionalFormatting/></worksheet>'),
        },
      },
    };
    const { report } = fromSheetJS(source);
    expect(report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ feature: 'data-validation', count: 1 }),
        expect.objectContaining({ feature: 'conditional-formatting', count: 1 }),
      ]),
    );
    expect(() =>
      fromSheetJS({
        ...source,
        files: { ...source.files, '/XL/CUSTOM.XML': { content: encode('<worksheet/>') } },
      }),
    ).toThrow('Ambiguous XLSX part names');
  });
  it('scans a long unassigned manifest attribute without hiding declared worksheet rules', () => {
    const encode = (text: string) => new TextEncoder().encode(text);
    const source = {
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', v: 1 }, '!ref': 'A1' } },
      files: {
        '[Content_Types].xml': {
          content: encode(
            `<Types><Override ${'A'.repeat(100_000)} PartName="/xl/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
          ),
        },
        'xl/custom.xml': { content: encode('<worksheet><dataValidation/></worksheet>') },
      },
    };
    expect(fromSheetJS(source).report.issues).toContainEqual(
      expect.objectContaining({ feature: 'data-validation', count: 1 }),
    );
  });
  it.each([
    '<!--'.repeat(20_000),
    '<![CDATA['.repeat(10_000),
    '<?'.repeat(20_000),
    '<tag "unterminated',
  ])('rejects unterminated worksheet markup', (xml) => {
    const source = {
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', v: 1 }, '!ref': 'A1' } },
      files: { 'xl/worksheets/sheet1.xml': { content: new TextEncoder().encode(xml) } },
    };
    expect(() => fromSheetJS(source)).toThrow('Unterminated XLSX XML markup');
  });
  it('reports unknown formula functions while excluding quoted text and supported prefixes', () => {
    const source = {
      SheetNames: ['Data'],
      Sheets: {
        Data: {
          A1: { t: 'n', f: 'SUM(1,UNKNOWN(2))', v: 3 },
          A2: { t: 'n', f: '_xlfn.LET(1,2,3)', v: 3 },
          A3: { t: 's', f: '"UNKNOWN(2)"', v: 'UNKNOWN(2)' },
          A4: { t: 'n', f: '_xlfn.IFNA(1,2)', v: 1 },
          A5: { t: 'n', f: "'Sheet (Q1)'!A1+SUM(1,2)", v: 3 },
          '!ref': 'A1:A5',
        },
      },
    };
    const { report } = fromSheetJS(source);
    expect(report.issues).toContainEqual(
      expect.objectContaining({
        code: 'UNSUPPORTED_FORMULA_FUNCTION',
        action: 'dropped',
        address: 'A1',
        count: 2,
      }),
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
  });
  it('scans long non-call identifiers while still finding nested and prefixed calls', () => {
    const source = {
      SheetNames: ['Data'],
      Sheets: {
        Data: {
          A1: { t: 'n', f: 'A'.repeat(32_000), v: 0 },
          A2: { t: 'n', f: 'SUM(1,_xlfn.UNKNOWN (2))', v: 0 },
          A3: { t: 's', f: '"say ""UNKNOWN(1)"""', v: '' },
          A4: { t: 'n', f: "'Unknown (sheet)'!A1+_xlfn.IFNA(1,2)", v: 0 },
          '!ref': 'A1:A4',
        },
      },
    };
    const { report } = fromSheetJS(source);
    expect(report.issues.filter((issue) => issue.code === 'UNSUPPORTED_FORMULA_FUNCTION')).toEqual([
      expect.objectContaining({ address: 'A2', count: 1 }),
    ]);
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
  });
  it('rejects oversized formulas before conversion while accepting the exact text limit', () => {
    const source = (length: number) => ({
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', f: 'A'.repeat(length), v: 0 }, '!ref': 'A1' } },
    });
    expect(() => fromSheetJS(source(32_768))).not.toThrow();
    expect(() => fromSheetJS(source(32_769))).toThrow('Formula exceeds text limit');
  });
  it('reports external and structured formula references without matching quoted text', () => {
    const source = {
      SheetNames: ['Data'],
      Sheets: {
        Data: {
          A1: { t: 'n', f: "'[other.xlsx]Sheet 1'!A1", v: 42 },
          A2: { t: 'n', f: 'SUM(Table1[Amount])', v: 4 },
          A3: { t: 's', f: '"[literal]"', v: '[literal]' },
          A4: { t: 's', f: '"say ""[literal]"""', v: 'say "[literal]"' },
          '!ref': 'A1:A4',
        },
      },
    };
    const imported = fromSheetJS(source);
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({
        code: 'UNSUPPORTED_EXTERNAL_OR_STRUCTURED_REFERENCE',
        action: 'dropped',
        address: 'A1',
        count: 2,
      }),
    );
    const snapshot = decodeWorkbookFile(imported.file);
    expect(snapshot.sheets[0].cells['0:0'].input).toEqual({
      type: 'formula',
      expression: "'[other.xlsx]Sheet 1'!A1",
    });
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    expect(() => toSheetJS(imported.file, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
  });
  it('scans long unmatched brackets and quoted bracket text without losing real references', () => {
    const source = {
      SheetNames: ['Data'],
      Sheets: {
        Data: {
          A1: { t: 'n', f: '['.repeat(32_000), v: 0 },
          A2: { t: 's', f: '"[literal]"&"say ""[still literal]"""', v: '' },
          A3: { t: 'n', f: 'SUM(Table1[[#All],[Amount]])', v: 0 },
          '!ref': 'A1:A3',
        },
      },
    };
    const { report } = fromSheetJS(source);
    expect(
      report.issues.filter(
        (issue) => issue.code === 'UNSUPPORTED_EXTERNAL_OR_STRUCTURED_REFERENCE',
      ),
    ).toEqual([expect.objectContaining({ address: 'A3', count: 1 })]);
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
  });
  it('round-trips notes and approved hyperlinks and reports malformed links', () => {
    const imported = fromSheetJS({
      SheetNames: ['Data'],
      Sheets: {
        Data: {
          A1: {
            t: 's',
            v: 'Source',
            l: { Target: 'https://example.com', Tooltip: 'Reference' },
            c: [{ a: 'Author', t: '备注\nline two' }],
          },
          B1: { t: 's', v: 'Unsafe', l: { Target: 'javascript:alert(1)' } },
          C1: { t: 's', v: 'Malformed', l: { Target: 'https://' } },
          '!ref': 'A1:C1',
        },
      },
    });
    const snapshot = decodeWorkbookFile(imported.file);
    expect(snapshot.sheets[0].cells['0:0'].note).toBe('备注\nline two');
    expect(snapshot.sheets[0].cells['0:0'].link).toEqual({
      target: 'https://example.com',
      tooltip: 'Reference',
    });
    expect(snapshot.sheets[0].cells['0:1'].link).toBeUndefined();
    expect(snapshot.sheets[0].cells['0:2'].link).toBeUndefined();
    expect(imported.report.summary.dropped).toBeGreaterThanOrEqual(2);
    const exported = toSheetJS(imported.file);
    const bytes = XLSX.write(exported.workbook, { type: 'array', bookType: 'xlsx' });
    const restored = decodeWorkbookFile(fromSheetJS(XLSX.read(bytes, { type: 'array' })).file);
    expect(restored.sheets[0].cells['0:0'].note).toBe('备注\nline two');
    expect(restored.sheets[0].cells['0:0'].link?.target).toBe('https://example.com');
  });

  it('recalculates independently saved future text functions with raw OOXML names', async () => {
    const input = XLSX.read(
      readFileSync(
        new URL(
          '../benchmarks/formula-reader-2026-10-23-text-prefixed.recalculated.xlsx',
          import.meta.url,
        ),
      ),
      { type: 'buffer', xlfn: true },
    );
    const cases: [string, string][] = [
      ['_xlfn.CONCAT("x","y")', 'xy'],
      ['TEXTJOIN(0,TRUE,"a","b")', 'a0b'],
    ];
    const sheet = input.Sheets.Semantics;
    const addresses = cases.map(([expression, expected]) => {
      const cell = Object.keys(sheet).find(
        (key) => /^C\d+$/.test(key) && sheet[key].v === expression,
      );
      expect(cell, expression).toBeDefined();
      const address = 'B' + cell!.slice(1);
      expect(sheet[address].f).toMatch(/_xlfn\./);
      expect(sheet[address].v).toBe(expected);
      return address;
    });
    let book = await new Workbook(fromSheetJS(input).file).ready();
    try {
      await book
        .getSheets()[0]
        .range('D1')
        .setValues([['expire caches']]);
      for (const [i, address] of addresses.entries())
        expect(await book.getSheets()[0].range(address).getValues()).toEqual([[cases[i][1]]]);
      const id = book.id;
      await book.close();
      book = await new Workbook(undefined, {}, id).ready();
      for (const [i, address] of addresses.entries())
        expect(await book.getSheets()[0].range(address).getValues()).toEqual([[cases[i][1]]]);
    } finally {
      await book.close();
    }
  });

  it('reports DATEDIF compatibility only for formula calls and rejects them in strict mode', () => {
    const source = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([[1], [2]]);
    sheet.B1 = { t: 'n', f: 'IFERROR(DATEDIF(A1,A2,"D"),0)', v: 1 };
    sheet.B2 = { t: 's', f: '"DATEDIF("', v: 'DATEDIF(' };
    sheet['!ref'] = 'A1:B2';
    XLSX.utils.book_append_sheet(source, sheet, 'Periods');
    const imported = fromSheetJS(source);
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_DATEDIF_IMPORT_INTEROP', address: 'B1', count: 1 }),
    );
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(OpenSheetError);
    const output = writeXlsx(imported.file, XLSX);
    expect(output.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_DATEDIF_EXPORT_INTEROP', address: 'B1', count: 1 }),
    );
    expect(() => writeXlsx(imported.file, XLSX, { unsupported: 'strict' })).toThrow(OpenSheetError);
    const exported = XLSX.read(output.bytes, { xlfn: true });
    expect(exported.Sheets.Periods.B1.f).toBe(sheet.B1.f);
    expect(exported.Sheets.Periods.B2.f).toBe(sheet.B2.f);
  });

  it.each(['1900', '1904'] as const)(
    'retains YEARFRAC with compatibility reporting in the %s date system',
    async (dateSystem) => {
      const source = XLSX.utils.book_new();
      source.Workbook = { WBProps: { date1904: dateSystem === '1904' } };
      const sheet = XLSX.utils.aoa_to_sheet([[61], [59]]);
      sheet.B1 = { t: 'n', f: 'YEARFRAC(A1,A2,1)', v: 0 };
      sheet.B2 = { t: 'n', f: 'IFERROR(YEARFRAC(A1,A2,2),0)', v: 0 };
      sheet.B3 = { t: 's', f: '"YEARFRAC("', v: 'YEARFRAC(' };
      sheet['!ref'] = 'A1:B3';
      XLSX.utils.book_append_sheet(source, sheet, 'Periods');
      const imported = fromSheetJS(source);
      expect(imported.file.dateSystem).toBe(dateSystem);
      expect(imported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_YEARFRAC_IMPORT_INTEROP', address: 'B1', count: 2 }),
      );
      expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(OpenSheetError);
      const book = await new Workbook(imported.file).ready();
      try {
        const snapshot = await book.toNativeJSON();
        const output = writeXlsx(snapshot, XLSX);
        expect(output.report.issues).toContainEqual(
          expect.objectContaining({
            code: 'XLSX_YEARFRAC_EXPORT_INTEROP',
            address: 'B1',
            count: 2,
          }),
        );
        expect(() => writeXlsx(snapshot, XLSX, { unsupported: 'strict' })).toThrow(OpenSheetError);
        const exported = XLSX.read(output.bytes, { xlfn: true });
        expect(!!exported.Workbook?.WBProps?.date1904).toBe(dateSystem === '1904');
        for (const cell of ['B1', 'B2', 'B3'])
          expect(exported.Sheets.Periods[cell].f).toBe(sheet[cell].f);
        const reopened = await new Workbook(fromSheetJS(exported).file).ready();
        try {
          const periods = reopened.getSheets()[0];
          await periods.range('A1').setValues([[62]]);
          expect(await periods.range('B1:B3').getValues()).toEqual([
            [3 / 366],
            [3 / 360],
            ['YEARFRAC('],
          ]);
        } finally {
          await reopened.deleteStorage();
        }
      } finally {
        await book.deleteStorage();
      }
    },
  );

  it.each(['1900', '1904'] as const)(
    'retains DAYS360 and the %s date system in XLSX',
    async (dateSystem) => {
      const source = XLSX.utils.book_new();
      source.Workbook = { WBProps: { date1904: dateSystem === '1904' } };
      const sheet = XLSX.utils.aoa_to_sheet([[0], [1]]);
      sheet.B1 = { t: 'n', f: 'DAYS360(A1,A2)', v: 1 };
      sheet.B2 = { t: 'n', f: 'DAYS360(A1,A2,TRUE)', v: 1 };
      sheet.B3 = { t: 's', f: '"DAYS360("', v: 'DAYS360(' };
      sheet['!ref'] = 'A1:B3';
      XLSX.utils.book_append_sheet(source, sheet, 'Periods');
      const { file, report } = fromSheetJS(source);
      expect(file.dateSystem).toBe(dateSystem);
      expect(report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_DAYS360_IMPORT_INTEROP', count: 2, address: 'B1' }),
      );
      expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(OpenSheetError);
      const book = await new Workbook(file).ready();
      try {
        const [periods] = book.getSheets();
        await periods
          .range('A1:A2')
          .setValues([[dateSystem === '1904' ? 59 : 60], [dateSystem === '1904' ? 60 : 61]]);
        expect(await periods.range('B1:B3').getValues()).toEqual([[1], [2], ['DAYS360(']]);
        const snapshot = await book.toNativeJSON();
        const { bytes, report } = writeXlsx(snapshot, XLSX);
        expect(report.issues).toContainEqual(
          expect.objectContaining({ code: 'XLSX_DAYS360_EXPORT_INTEROP', count: 2, address: 'B1' }),
        );
        expect(() => writeXlsx(snapshot, XLSX, { unsupported: 'strict' })).toThrow(OpenSheetError);
        const exported = XLSX.read(bytes, { xlfn: true });
        expect(!!exported.Workbook?.WBProps?.date1904).toBe(dateSystem === '1904');
        for (const cell of ['B1', 'B2', 'B3'])
          expect(exported.Sheets.Periods[cell].f).toBe(sheet[cell].f);
        const reopened = await new Workbook(fromSheetJS(exported).file).ready();
        try {
          const [reimported] = reopened.getSheets();
          await reimported.range('A1:A2').setValues([[0], [2]]);
          expect(await reimported.range('B1:B3').getValues()).toEqual([[2], [2], ['DAYS360(']]);
        } finally {
          await reopened.deleteStorage();
        }
      } finally {
        await book.deleteStorage();
      }
    },
  );

  it.each(['1900', '1904'] as const)(
    'round-trips DATEVALUE and reports locale-dependent date parsing (%s)',
    async (dateSystem) => {
      const source = XLSX.utils.book_new();
      source.Workbook = { WBProps: { date1904: dateSystem === '1904' } };
      const sheet = XLSX.utils.aoa_to_sheet([['2024-02-29'], ['02/03/2024']]);
      sheet.B1 = { t: 'n', f: 'DATEVALUE(A1)', v: 0 };
      sheet.B2 = { t: 'n', f: 'IFERROR(DATEVALUE(A2),-1)', v: 0 };
      sheet.B3 = { t: 's', f: '"DATEVALUE("', v: 'DATEVALUE(' };
      sheet['!ref'] = 'A1:B3';
      XLSX.utils.book_append_sheet(source, sheet, 'Dates');
      const { file, report } = fromSheetJS(source);
      expect(file.dateSystem).toBe(dateSystem);
      expect(report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_DATEVALUE_IMPORT_INTEROP', count: 2, address: 'B1' }),
      );
      expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(OpenSheetError);
      const book = await new Workbook(file).ready();
      try {
        const snapshot = await book.toNativeJSON();
        const { bytes, report } = writeXlsx(snapshot, XLSX);
        expect(report.issues).toContainEqual(
          expect.objectContaining({
            code: 'XLSX_DATEVALUE_EXPORT_INTEROP',
            count: 2,
            address: 'B1',
          }),
        );
        const exported = XLSX.read(bytes, { xlfn: true });
        expect(!!exported.Workbook?.WBProps?.date1904).toBe(dateSystem === '1904');
        for (const cell of ['B1', 'B2', 'B3'])
          expect(exported.Sheets.Dates[cell].f).toBe(sheet[cell].f);
        const reopened = await new Workbook(fromSheetJS(exported).file).ready();
        try {
          const [dates] = reopened.getSheets();
          await dates.range('A1').setValues([['2024-03-01 12:00']]);
          expect(await dates.range('B1:B3').getValues()).toEqual([
            [dateSystem === '1904' ? 43890 : 45352],
            [-1],
            ['DATEVALUE('],
          ]);
        } finally {
          await reopened.deleteStorage();
        }
      } finally {
        await book.deleteStorage();
      }
    },
  );

  it('round-trips NUMBERVALUE and reports differing numeric text rules in XLSX', async () => {
    const source = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([['2.500,27'], ['3.5%']]);
    sheet.B1 = { t: 'n', f: '_xlfn.NUMBERVALUE(A1,",",".")', v: 2500.27 };
    sheet.B2 = { t: 'n', f: 'NUMBERVALUE(A2, , )', v: 0.035 };
    sheet.B3 = { t: 's', f: '"NUMBERVALUE("', v: 'NUMBERVALUE(' };
    sheet['!ref'] = 'A1:B3';
    XLSX.utils.book_append_sheet(source, sheet, 'Numbers');
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const imported = fromSheetJS(source);
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_NUMBERVALUE_IMPORT_INTEROP', count: 2, address: 'B1' }),
    );
    const book = await new Workbook(imported.file).ready();
    try {
      const [numbers] = book.getSheets();
      await numbers.range('A2').setValues([['9%%']]);
      expect(await numbers.range('B1:B3').getValues()).toEqual([
        [2500.27],
        [0.0009],
        ['NUMBERVALUE('],
      ]);
      const snapshot = await book.toNativeJSON();
      const { bytes, report } = writeXlsx(snapshot, XLSX);
      expect(report.issues).toContainEqual(
        expect.objectContaining({
          code: 'XLSX_NUMBERVALUE_EXPORT_INTEROP',
          count: 2,
          address: 'B1',
        }),
      );
      expect(() => writeXlsx(snapshot, XLSX, { unsupported: 'strict' })).toThrow(
        'Strict compatibility check failed',
      );
      const exported = XLSX.read(bytes, { bookFiles: true, xlfn: true });
      expect(exported.Sheets.Numbers.B1.f).toBe(sheet.B1.f);
      expect(exported.Sheets.Numbers.B2.f).toBe('_xlfn.NUMBERVALUE(A2,".",",")');
      expect(exported.Sheets.Numbers.B3.f).toBe(sheet.B3.f);
      const reopened = await new Workbook(fromSheetJS(exported).file).ready();
      try {
        const [reimported] = reopened.getSheets();
        await reimported.range('A1').setValues([['3.000,5']]);
        expect(await reimported.range('B1:B3').getValues()).toEqual([
          [3000.5],
          [0.0009],
          ['NUMBERVALUE('],
        ]);
      } finally {
        await reopened.deleteStorage();
      }
    } finally {
      await book.deleteStorage();
    }
  });

  it.each([
    ['NUMBERVALUE(A1)', '_xlfn.NUMBERVALUE(A1,".",",")'],
    ['NUMBERVALUE(A1,)', '_xlfn.NUMBERVALUE(A1,".",",")'],
    ['NUMBERVALUE(A1,, "_")', '_xlfn.NUMBERVALUE(A1,".", "_")'],
    ['NUMBERVALUE(A1,"·",)', '_xlfn.NUMBERVALUE(A1,"·",",")'],
    ['NUMBERVALUE(A1,".", "")', '_xlfn.NUMBERVALUE(A1,".", "")'],
    [
      'NUMBERVALUE(A1,,IF(TRUE,"_",NUMBERVALUE("7")))',
      '_xlfn.NUMBERVALUE(A1,".",IF(TRUE,"_",_xlfn.NUMBERVALUE("7",".",",")))',
    ],
    [
      'IF(TRUE,NUMBERVALUE(\'NUMBERVALUE(,)\'!A1), "NUMBERVALUE(A1)")',
      'IF(TRUE,_xlfn.NUMBERVALUE(\'NUMBERVALUE(,)\'!A1,".",","), "NUMBERVALUE(A1)")',
    ],
    ['NUMBERVALUE(,,)', '_xlfn.NUMBERVALUE(,,)'],
    ['NUMBERVALUE(A1,,,)', '_xlfn.NUMBERVALUE(A1,,,)'],
    ['NUMBERVALUE("1e2,3")', '_xlfn.NUMBERVALUE("1e2,3")'],
    ['NUMBERVALUE(Table1[Text])', '_xlfn.NUMBERVALUE(Table1[Text])'],
  ])('exports default NUMBERVALUE separators for %s', (native, exported) => {
    expect(toXlsxFormula(native)).toBe(exported);
    expect(toXlsxFormula(exported)).toBe(exported);
  });

  it('reports SWITCH comparison differences without changing the XLSX formula', () => {
    const source = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([['Paid']]);
    sheet.B1 = { t: 's', f: '_xlfn.SWITCH(A1,"Paid","Complete","Open")', v: 'Complete' };
    sheet.B2 = { t: 's', f: '"SWITCH("', v: 'SWITCH(' };
    sheet['!ref'] = 'A1:B2';
    XLSX.utils.book_append_sheet(source, sheet, 'Statuses');
    const { file, report: imported } = fromSheetJS(source);
    expect(imported.issues.filter(({ code }) => code === 'XLSX_SWITCH_IMPORT_INTEROP')).toEqual([
      expect.objectContaining({ count: 1, address: 'B1' }),
    ]);
    expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(OpenSheetError);
    const { bytes, report: exported } = writeXlsx(file, XLSX);
    expect(exported.issues.filter(({ code }) => code === 'XLSX_SWITCH_EXPORT_INTEROP')).toEqual([
      expect.objectContaining({ count: 1, address: 'B1' }),
    ]);
    expect(() => writeXlsx(file, XLSX, { unsupported: 'strict' })).toThrow(OpenSheetError);
    const saved = XLSX.read(bytes, { xlfn: true }).Sheets.Statuses;
    expect([saved.B1.f, saved.B2.f]).toEqual([sheet.B1.f, sheet.B2.f]);
  });

  it('preserves XOR in XLSX round trips with the future-function prefix', async () => {
    const source = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([[1], [0], ['ignored']]);
    sheet.B1 = { t: 'b', f: '_xlfn.XOR(A1:A3)', v: true };
    sheet.B2 = { t: 'b', f: 'EXACT("XOR(","XOR(")', v: true };
    sheet['!ref'] = 'A1:B3';
    XLSX.utils.book_append_sheet(source, sheet, 'Logic');
    const book = await new Workbook(fromSheetJS(source, { unsupported: 'strict' }).file).ready();
    try {
      const [logic] = book.getSheets();
      await logic.range('A2').setValues([[2]]);
      expect(await logic.range('B1:B2').getValues()).toEqual([[false], [true]]);
      const { bytes, report } = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(
        report.issues.filter((issue) => issue.action === 'approximated').map((issue) => issue.code),
      ).toEqual(['RECALC_REQUIRED']);
      const exported = XLSX.read(bytes, { bookFiles: true, xlfn: true });
      expect(exported.Sheets.Logic.B1.f).toBe('_xlfn.XOR(A1:A3)');
      expect(exported.Sheets.Logic.B2.f).toBe(sheet.B2.f);
      const reopened = await new Workbook(
        fromSheetJS(exported, { unsupported: 'strict' }).file,
      ).ready();
      try {
        const [reimported] = reopened.getSheets();
        await reimported.range('A1').setValues([[0]]);
        expect(await reimported.range('B1:B2').getValues()).toEqual([[true], [true]]);
      } finally {
        await reopened.deleteStorage();
      }
    } finally {
      await book.deleteStorage();
    }
  });

  it('recalculates and preserves the XLSX names of Unicode conversion and exact comparison', async () => {
    const source = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([[128578]]);
    sheet.B1 = { t: 'n', f: '_xlfn.UNICHAR(A1)' };
    sheet.C1 = { t: 'n', f: '_xlfn.UNICODE(B1)' };
    sheet.D1 = { t: 'n', f: 'EXACT(B1,"🙂")' };
    sheet.E1 = { t: 'n', f: 'EXACT("UNICODE(","UNICODE(")' };
    sheet['!ref'] = 'A1:E1';
    XLSX.utils.book_append_sheet(source, sheet, 'Characters');
    const book = await new Workbook(fromSheetJS(source).file).ready();
    try {
      const [characters] = book.getSheets();
      expect(await characters.range('B1:E1').getValues()).toEqual([['🙂', 128578, true, true]]);
      const bytes = writeXlsx(await book.toNativeJSON(), XLSX).bytes;
      const reopened = XLSX.read(bytes, { xlfn: true }).Sheets.Characters;
      for (const cell of ['B1', 'C1', 'D1', 'E1']) expect(reopened[cell].f).toBe(sheet[cell].f);
      await characters.range('A1').setValues([[65]]);
      expect(await characters.range('B1:E1').getValues()).toEqual([['A', 65, false, true]]);
    } finally {
      await book.deleteStorage();
    }
  });

  it('recalculates and preserves the OOXML names of independently saved multiple rounding formulas', async () => {
    const input = XLSX.read(
      readFileSync(
        new URL(
          '../benchmarks/formula-reader-round-multiple-2026-12-02.recalculated.xlsx',
          import.meta.url,
        ),
      ),
      { type: 'buffer', xlfn: true },
    );
    const source = input.Sheets.Semantics;
    expect(source.B1.f).toBe('_xlfn.CEILING.MATH(24.3,5)');
    expect(source.B2.f).toBe('_xlfn.FLOOR.MATH(24.3,5)');
    const book = await new Workbook(fromSheetJS(input).file).ready();
    try {
      const sheet = book.getSheets()[0];
      await sheet.range('D1').setValues([['invalidate cached values']]);
      expect(await sheet.range('B1:B2').getValues()).toEqual([[25], [20]]);
      const exported = toSheetJS(await book.toJSON()).workbook.Sheets.Semantics;
      expect(exported.B1.f).toBe(source.B1.f);
      expect(exported.B2.f).toBe(source.B2.f);
    } finally {
      await book.close();
    }
  });
  it('recalculates and exports independently saved truncation and parity formulas', async () => {
    const input = XLSX.read(
      readFileSync(
        new URL(
          '../benchmarks/formula-reader-trunc-parity-2026-12-02.recalculated.xlsx',
          import.meta.url,
        ),
      ),
      { type: 'buffer', xlfn: true },
    );
    const source = input.Sheets.Semantics;
    const formulas = ['TRUNC(-8.9)', 'MROUND(10,3)', 'EVEN(-1.01)', 'ODD(2)'];
    expect(formulas.map((_, row) => source[`B${row + 1}`].f)).toEqual(formulas);
    const book = await new Workbook(fromSheetJS(input).file).ready();
    try {
      const sheet = book.getSheets()[0];
      await sheet.range('C1').setValues([['invalidate imported caches']]);
      expect(await sheet.range('B1:B4').getValues()).toEqual([[-8], [9], [-2], [3]]);
      const exported = toSheetJS(await book.toJSON()).workbook.Sheets.Semantics;
      expect(formulas.map((_, row) => exported[`B${row + 1}`].f)).toEqual(formulas);
    } finally {
      await book.close();
    }
  });
  it.each([
    ['1900', 'B17', 'B26', 1, 2, 1],
    ['1904', 'B6', 'B9', 6, 10, 53],
  ] as const)(
    'recalculates and exports independently saved week formulas in the %s date system',
    async (system, week, iso, weekdayValue, weekValue, isoValue) => {
      const input = XLSX.read(
        readFileSync(
          new URL(
            `../benchmarks/formula-reader-week-${system}-2026-12-02.recalculated.xlsx`,
            import.meta.url,
          ),
        ),
        { type: 'buffer', xlfn: true },
      );
      const source = input.Sheets.Semantics;
      expect(source.B1.f).toMatch(/^WEEKDAY\(/);
      expect(source[week].f).toMatch(/^WEEKNUM\(/);
      expect(source[iso].f).toMatch(/^_xlfn\.ISOWEEKNUM\(/);
      const { file } = fromSheetJS(input);
      expect(file.dateSystem ?? '1900').toBe(system);
      const book = await new Workbook(file).ready();
      try {
        const sheet = book.getSheets()[0];
        await sheet.range('C1').setValues([['invalidate imported caches']]);
        expect(await sheet.range('B1').getValues()).toEqual([[weekdayValue]]);
        expect(await sheet.range(week).getValues()).toEqual([[weekValue]]);
        expect(await sheet.range(iso).getValues()).toEqual([[isoValue]]);
        const { workbook } = toSheetJS(await book.toJSON());
        expect(workbook.Workbook?.WBProps?.date1904 ?? false).toBe(system === '1904');
        const exported = workbook.Sheets.Semantics;
        for (const cell of ['B1', week, iso]) expect(exported[cell].f).toBe(source[cell].f);
      } finally {
        await book.close();
      }
    },
  );
  it.each([
    ['1900', 'B11', 45299],
    ['1904', 'B4', 3],
  ] as const)(
    'round-trips working calendar formulas in the %s date system',
    async (system, count, day) => {
      const input = XLSX.read(
        readFileSync(
          `benchmarks/formula-reader-working-calendar-2026-12-03-${system}.recalculated.xlsx`,
        ),
        { xlfn: true },
      );
      const source = input.Sheets.Semantics;
      expect(source.B1.f).toMatch(/^WORKDAY\(/);
      expect(source[count].f).toMatch(/^NETWORKDAYS\(/);
      expect(input.Workbook?.WBProps?.date1904 ?? false).toBe(system === '1904');
      const book = await new Workbook(fromSheetJS(input).file).ready();
      try {
        const [sheet] = book.getSheets();
        await sheet.range('C1').setValues([['Invalidate imported caches']]);
        expect(await sheet.range('B1').getValues()).toEqual([[day]]);
        expect(await sheet.range(count).getValues()).toEqual([[3]]);
        const exported = XLSX.read(writeXlsx(await book.toNativeJSON(), XLSX).bytes, {
          xlfn: true,
        });
        expect(exported.Workbook?.WBProps?.date1904 ?? false).toBe(system === '1904');
        for (const address of ['B1', count])
          expect(exported.Sheets.Semantics[address].f).toBe(source[address].f);
      } finally {
        await book.deleteStorage();
      }
    },
  );
  it.each([
    ['1900', 'B10', 45298, 45300],
    ['1904', 'B4', 2, 43838],
  ] as const)(
    'recalculates and round-trips custom weekends in the %s date system',
    async (system, count, firstResult, omittedWeekendResult) => {
      const input = XLSX.read(
        readFileSync(
          `benchmarks/formula-reader-custom-working-calendar-2026-12-03-${system}.recalculated.xlsx`,
        ),
        { xlfn: true },
      );
      expect(input.Workbook?.WBProps?.date1904 ?? false).toBe(system === '1904');
      const book = await new Workbook(fromSheetJS(input).file).ready();
      try {
        const [sheet] = book.getSheets();
        await sheet.range('C1').setValues([['Invalidate imported caches']]);
        expect(await sheet.range('B1:B2').getValues()).toEqual([
          [firstResult],
          [omittedWeekendResult],
        ]);
        expect(await sheet.range(count).getValues()).toEqual([[3]]);
        const exported = XLSX.read(writeXlsx(await book.toNativeJSON(), XLSX).bytes, {
          xlfn: true,
        });
        expect(exported.Workbook?.WBProps?.date1904 ?? false).toBe(system === '1904');
        expect(exported.Sheets.Semantics.B1.f).toMatch(/^WORKDAY\.INTL\(/);
        expect(exported.Sheets.Semantics.B2.f).toMatch(/^WORKDAY\.INTL\(.*,,.*\)$/);
        expect(exported.Sheets.Semantics[count].f).toMatch(/^NETWORKDAYS\.INTL\(/);
      } finally {
        await book.deleteStorage();
      }
    },
  );
  it('recalculates conditional extrema after a Calc save and preserves their XLSX names', async () => {
    const input = XLSX.read(
      readFileSync('benchmarks/formula-reader-conditional-extrema-2026-12-03.recalculated.xlsx'),
      { xlfn: true },
    );
    const source = input.Sheets.Semantics;
    expect(source.B1.f).toMatch(/^_xlfn\.MINIFS\(/);
    expect(source.B2.f).toMatch(/^_xlfn\.MAXIFS\(/);
    const book = await new Workbook(fromSheetJS(input).file).ready();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('H3').setValues([[19]]);
      expect(await sheet.range('B1:B2').getValues()).toEqual([[19], [20]]);
      const exported = XLSX.read(writeXlsx(await book.toNativeJSON(), XLSX).bytes, { xlfn: true });
      for (const ref of ['B1', 'B2']) expect(exported.Sheets.Semantics[ref].f).toBe(source[ref].f);
    } finally {
      await book.deleteStorage();
    }
  });
  it('keeps LibreOffice boolean formulas valid after imported caches expire and reopen', async () => {
    const input = XLSX.read(
      readFileSync(
        new URL('../benchmarks/formula-reader-2026-10-23.recalculated.xlsx', import.meta.url),
      ),
      { type: 'buffer' },
    );
    // Independently generated reader fixture, not an OpenSheet self-roundtrip.
    expect(input.Sheets.Semantics.A1.f).toBe('TRUE()');
    expect(input.Sheets.Semantics.A7.f).toBe('FALSE()');
    const file = fromSheetJS(input).file;
    let book = await new Workbook(file).ready();
    try {
      await book
        .getSheets()[0]
        .range('D1')
        .setValues([['invalidate imported caches']]);
      expect(await book.getSheets()[0].range('A1').getValues()).toEqual([[true]]);
      expect(await book.getSheets()[0].range('A7').getValues()).toEqual([[false]]);
      const id = book.id;
      await book.close();
      book = await new Workbook(undefined, {}, id).ready();
      expect(await book.getSheets()[0].range('A1').getValues()).toEqual([[true]]);
      expect(await book.getSheets()[0].range('A7').getValues()).toEqual([[false]]);
    } finally {
      await book.close();
    }
  });
  it('round-trips formulas without a cached value', async () => {
    const original = fromSheetJS({
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', f: '1+2' } } },
    });
    const exported = toSheetJS(original.file);
    const restored = await new Workbook(fromSheetJS(exported.workbook).file).ready();
    expect(await restored.getSheets()[0].range('A1').getValues()).toEqual([[3]]);
    const bytes = XLSX.write(exported.workbook, { type: 'array', bookType: 'xlsx' });
    const binary = await new Workbook(
      fromSheetJS(XLSX.read(bytes, { type: 'array', sheetStubs: true })).file,
    ).ready();
    expect(await binary.getSheets()[0].range('A1').getValues()).toEqual([[3]]);
  });
  it('performs real XLSX write/read round trips with types, dates, merges, formats and sheet order', async () => {
    const b = await createWorkbook({ sheets: [{ name: 'Data' }, { name: 'Other' }] }),
      s = b.getSheets()[0];
    await s.range('A1:D2').setValues([
      ['0001', 42, false, null],
      ['date', 45000, true, ''],
    ]);
    await s.range('B2').setStyle({ numberFormat: 'yyyy-mm-dd' });
    await s.range('A4:B4').merge();
    const output = toSheetJS(await b.toJSON());
    const bytes = XLSX.write(output.workbook, { type: 'array', bookType: 'xlsx' });
    const imported = fromSheetJS(
      XLSX.read(bytes, { type: 'array', cellNF: true, sheetStubs: true }),
    );
    const restored = await new Workbook(imported.file).ready();
    expect(restored.getSheets().map((s) => s.name)).toEqual(['Data', 'Other']);
    expect(await restored.getSheets()[0].range('A1:D2').getValues()).toEqual([
      ['0001', 42, false, null],
      ['date', 45000, true, ''],
    ]);
    expect((await restored.getCell(restored.getSheets()[0].id, 1, 1))?.numberFormat).toBe(
      'yyyy-mm-dd',
    );
    expect(decodeWorkbookFile(imported.file).sheets[0].merges).toHaveLength(1);
  });
  it('reads dense and sparse layouts identically', async () => {
    const bytes = XLSX.write(
      XLSX.utils.book_new(
        XLSX.utils.aoa_to_sheet([
          [1, 'text', false],
          ['', null, 2],
        ]),
        'Data',
      ),
      { type: 'array', bookType: 'xlsx' },
    );
    for (const dense of [true, false]) {
      const imported = fromSheetJS(XLSX.read(bytes, { type: 'array', dense }));
      expect(
        await (await new Workbook(imported.file).ready()).getSheets()[0].range('A1:C2').getValues(),
      ).toEqual([
        [1, 'text', false],
        ['', null, 2],
      ]);
    }
  });
  it('rejects malformed dense sheet data instead of silently dropping it', () => {
    for (const data of [undefined, null, false, 'bad', { 0: [{ t: 'n', v: 1 }], length: 1 }]) {
      expect(() =>
        fromSheetJS({ SheetNames: ['Data'], Sheets: { Data: { '!data': data } } } as any),
      ).toThrow(/Invalid dense worksheet data/);
    }
    for (const row of [false, 'bad', { 0: { t: 'n', v: 1 }, length: 1 }]) {
      expect(() =>
        fromSheetJS({ SheetNames: ['Data'], Sheets: { Data: { '!data': [row] } } } as any),
      ).toThrow(/Invalid dense worksheet row/);
    }
    expect(() =>
      fromSheetJS({
        SheetNames: ['Data'],
        Sheets: { Data: { '!data': [null, undefined, [{ t: 'n', v: 1 }]] } },
      } as any),
    ).not.toThrow();
  });
  it('ignores malicious !ref without allocating a rectangle', () => {
    const data = fromSheetJS({
      SheetNames: ['Data'],
      Sheets: { Data: { '!ref': 'A1:XFD1048576', A1: { t: 'n', v: 1 } } },
    });
    expect(decodeWorkbookFile(data.file).sheets[0].rowOrder).toHaveLength(100);
    expect(() =>
      fromSheetJS({ SheetNames: ['Data'], Sheets: { Data: { A100001: { t: 'n', v: 1 } } } }),
    ).toThrow();
  });
  it('accepts own special sheet names but rejects inherited worksheets', async () => {
    const inherited = Object.create({ Ghost: { A1: { t: 's', v: 'inherited' } } });
    expect(() => fromSheetJS({ SheetNames: ['Ghost'], Sheets: inherited })).toThrow(
      /Missing worksheet/,
    );
    expect(() => fromSheetJS({ SheetNames: ['__proto__'], Sheets: {} })).toThrow(
      /Missing worksheet/,
    );
    const sheets = Object.create(null);
    sheets.__proto__ = { A1: { t: 's', v: 'own value' } };
    const imported = fromSheetJS({ SheetNames: ['__proto__'], Sheets: sheets });
    const book = await new Workbook(imported.file).ready();
    expect(await book.getSheets()[0].range('A1').getValues()).toEqual([['own value']]);
    book.dispose();
    const sheet = Object.assign(Object.create({ '!data': [[{ t: 's', v: 'inherited' }]] }), {
      A1: { t: 's', v: 'own cell' },
    });
    const safe = await new Workbook(
      fromSheetJS({ SheetNames: ['Data'], Sheets: { Data: sheet } }).file,
    ).ready();
    expect(await safe.getSheets()[0].range('A1').getValues()).toEqual([['own cell']]);
    safe.dispose();
  });
  it('converts 1904 dates without treating serials as Unix time', async () => {
    const result = fromSheetJS({
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', v: 0, z: 'yyyy-mm-dd' } } },
      Workbook: { WBProps: { date1904: true } },
    });
    const b = await new Workbook(result.file).ready();
    expect(await b.getSheets()[0].range('A1').getDisplayValues()).toEqual([['1904-01-01']]);
  });
  it('surfaces loss and supports strict mode', () => {
    const input = {
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 's', v: 'styled', s: { font: { bold: true } } } } },
    };
    expect(fromSheetJS(input).report.summary.dropped).toBeGreaterThan(0);
    expect(() => fromSheetJS(input, { unsupported: 'strict' })).toThrow();
    expect(() =>
      fromSheetJS(
        { SheetNames: ['Data'], Sheets: { Data: { A1: { t: 's', v: 'ok' } } } },
        { unsupported: 'strict' },
      ),
    ).not.toThrow();
  });
  it('enforces read-only for array formula imports', async () => {
    const { file: snapshot } = fromSheetJS({
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', v: 2, f: 'SUM(A2:A3)', F: 'A1:A1' } } },
    });
    const b = await new Workbook(snapshot).ready();
    b.setReadOnly(false);
    await expect(
      async () =>
        await b
          .getSheets()[0]
          .range('A1')
          .setValues([[3]]),
    ).rejects.toThrow(/read only/);
  });
  it('does not propagate stale formula caches', async () => {
    const { file: snapshot } = fromSheetJS({
      SheetNames: ['Data'],
      Sheets: { Data: { A1: { t: 'n', v: 123, f: 'UNSUPPORTED(1)' } } },
    });
    const b = await new Workbook(snapshot).ready(),
      s = b.getSheets()[0];
    expect((await s.range('A1').getDisplayValues())[0][0]).toBe('123 †');
    expect(await b.search(s.id, '123 †')).toEqual({ count: 1, match: { row: 0, column: 0 } });
    await s.range('B1').setValues([[2]]);
    expect((await s.range('A1').getDisplayValues())[0][0]).toBe('#NAME?');
    expect((await b.search(s.id, '123 †')).count).toBe(0);
    expect(await b.search(s.id, '#NAME?')).toEqual({ count: 1, match: { row: 0, column: 0 } });
    expect(toSheetJS(await b.toJSON()).workbook.Sheets.Data.A1.v).toBeUndefined();
  });
  it('exports deep formulas without calculating or writing cached results', async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Data', rows: 130, columns: 1 }] });
    try {
      const sheet = book.getSheets()[0];
      await sheet.range('A1').setValues([[1]]);
      await sheet
        .range('A2:A130')
        .setFormulas(Array.from({ length: 129 }, (_, i) => [`A${i + 1}+1`]));
      const file = await book.toJSON();
      const calculate = vi.spyOn(FormulaCalculation.prototype, 'value');
      try {
        const result = toSheetJS(file);
        expect(calculate).not.toHaveBeenCalled();
        expect(result.workbook.Sheets.Data.A130).toMatchObject({ f: 'A129+1', t: 'n' });
        expect(result.workbook.Sheets.Data.A130.v).toBeUndefined();
        expect(result.report.issues).toContainEqual(
          expect.objectContaining({ code: 'RECALC_REQUIRED', count: 129 }),
        );
        const written = XLSX.read(
          XLSX.write(result.workbook, { type: 'buffer', bookType: 'xlsx' }),
          { type: 'buffer', cellFormula: true, sheetStubs: true },
        );
        expect(written.Sheets.Data.A130.f).toBe('A129+1');
        expect(written.Sheets.Data.A130.v).toBeUndefined();
      } finally {
        calculate.mockRestore();
      }
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });
});
describe('formats', () => {
  it('parses CSV quotes, multiline fields, empty cells and CRLF', () => {
    expect(parseDelimited('"a,b",c\r\n"line\n2","a""b"\r\n')).toEqual([
      ['a,b', 'c'],
      ['line\n2', 'a"b'],
    ]);
    expect(() => parseDelimited('"unfinished')).toThrow();
  });
  it.each([',', '\t'])(
    'preserves trailing single-column empty rows using separator %s',
    (separator) => {
      for (const rows of [[['first'], [''], ['']], [[''], ['']], [['']]]) {
        const { text } = stringifyDelimited(rows, separator);
        expect(parseDelimited(text, separator)).toEqual(rows);
      }
    },
  );
  it.each([',', '\t'])(
    'round-trips generated rectangular delimited data with separator %s',
    (separator) => {
      let state = 0x4123abcd;
      const random = (n: number) => {
        state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
        return state % n;
      };
      const values = ['', 'x', 'x,y', 'x\ty', 'a"b', 'line\r\nnext', '=1+2'];
      for (let trial = 0; trial < 300; trial++) {
        const height = 1 + random(10);
        const width = 1 + random(3);
        const rows = Array.from({ length: height }, () =>
          Array.from({ length: width }, () => values[random(values.length)]),
        );
        if (trial % 2 === 0) rows[height - 1] = Array(width).fill('');
        expect(parseDelimited(stringifyDelimited(rows, separator, false).text, separator)).toEqual(
          rows,
        );
      }
    },
  );
  it.each([',', '\t'])('preserves a leading data BOM with separator %s', (separator) => {
    const rows = [['\uFEFFvalue'], ['\uFEFF'], ['tail']];
    const text = stringifyDelimited(rows, separator, false).text;
    expect(parseDelimited(text, separator)).toEqual(rows);
    expect(parseDelimited('\uFEFF' + text, separator)).toEqual(rows);
  });
  it('enforces row and column limits on the final field without a newline', () => {
    expect(parseDelimited(Array(1000).fill('x').join(','))[0]).toHaveLength(1000);
    expect(() => parseDelimited(Array(1001).fill('x').join(','))).toThrow(/exceeds limits/);
    expect(() => parseDelimited(`${Array(1001).fill('x').join(',')}\n`)).toThrow(/exceeds limits/);
    expect(parseDelimited(Array(100000).fill('x').join('\n'))).toHaveLength(100000);
    expect(() => parseDelimited(Array(100001).fill('x').join('\n'))).toThrow(/exceeds limits/);
    expect(() => parseDelimited(`${Array(100001).fill('x').join('\n')}\n`)).toThrow(
      /exceeds limits/,
    );
  });
  it('enforces the rectangular cell budget while parsing, including late wide rows', () => {
    const wide = Array(1000).fill('x').join(',');
    const exact = Array(200).fill(wide).join('\n');
    expect(parseDelimited(exact)).toHaveLength(200);
    expect(() => parseDelimited(`${exact}\nx\n"unfinished`)).toThrow('Too many cells');
    const narrow = Array(201).fill('x').join('\n');
    expect(() => parseDelimited(`${narrow}\n${wide}\n"unfinished`)).toThrow('Too many cells');
    expect(parseDelimited('a\nb,c')).toEqual([
      ['a', ''],
      ['b', 'c'],
    ]);
  });
  it('escapes HTML and LaTeX while keeping raw values intact', async () => {
    const b = await createWorkbook(),
      s = b.getSheets()[0];
    await s.range('A1:B2').setValues([
      ['A&B', '<script>'],
      ['50%', 'a_b'],
    ]);
    const html = exportRange(await b.toJSON(), { sheetId: s.id, format: 'html' }).text;
    expect(html).toContain('&lt;script&gt;');
    expect(html).not.toContain('<script>');
    const tex = exportRange(await b.toJSON(), { sheetId: s.id, format: 'latex' });
    expect(tex.text).toContain('A\\&B');
    expect(tex.text).toContain('50\\%');
    expect(tex.text).toContain('a\\_b');
    expect(tex.requiredPackages).toEqual(['booktabs']);
  });
  it('generates merged HTML and LaTeX', async () => {
    const b = await createWorkbook(),
      s = b.getSheets()[0];
    await s.range('A1').setValues([['Group']]);
    await s.range('A1:B2').merge();
    const html = exportRange(await b.toJSON(), {
      sheetId: s.id,
      range: 'A1:C3',
      format: 'html',
    }).text;
    expect(html).toContain('rowspan="2" colspan="2"');
    const tex = exportRange(await b.toJSON(), {
      sheetId: s.id,
      range: 'A1:C3',
      format: 'latex',
    });
    expect(tex.text).toContain('\\multicolumn{2}{c}{\\multirow{2}{*}{Group}}');
  });
  it('protects CSV formula injection without corrupting numeric negatives', () => {
    const result = stringifyDelimited([['=HYPERLINK("bad")', -5, '+1']]);
    expect(result.sanitized).toBe(2);
    expect(result.text).toContain(',-5,');
    expect(stringifyDelimited([['=1']], ',', false).text).toBe('=1');
  });
  it.each([',', '\t'])(
    'escapes dangerous text prefixes and preserves field boundaries with %j',
    (separator) => {
      const dangerous = [
        '=1',
        '+1',
        '-1',
        '@SUM(1)',
        '\ttext',
        '\rtext',
        '\ntext',
        '\0text',
        '＝1',
        '＋1',
        '－1',
        '＠SUM(1)',
        '  ＝1',
        ' \t=1',
      ];
      const breakout = `ordinary${separator}"${separator}=1\nnext`;
      const original = [...dangerous, breakout, -5, 'plain'];
      const safe = stringifyDelimited([original], separator);
      expect(safe.sanitized).toBe(dangerous.length);
      expect(parseDelimited(safe.text, separator)).toEqual([
        [...dangerous.map((value) => `'${value}`), breakout, '-5', 'plain'],
      ]);
      const raw = stringifyDelimited([original], separator, false);
      expect(raw.sanitized).toBe(0);
      expect(parseDelimited(raw.text, separator)).toEqual([
        [...dangerous, breakout, '-5', 'plain'],
      ]);
    },
  );
});

it('preserves empty notes and reports XLSX loss of empty link tooltips', async () => {
  const book = await createWorkbook();
  try {
    const sheet = book.getSheets()[0];
    await sheet.range('A1').setValues([['linked']]);
    await sheet.range('A1').setNote('');
    await sheet.range('B1').setNote('');
    await sheet.range('A1').setLink({ target: 'https://example.com/', tooltip: '' });
    const awaitedFile = await book.toJSON();
    const output = toSheetJS(awaitedFile);
    expect(output.workbook.Sheets[sheet.name].A1.c).toEqual([{ a: 'OpenSheet', t: '' }]);
    expect(output.workbook.Sheets[sheet.name].B1).toMatchObject({
      t: 'z',
      c: [{ a: 'OpenSheet', t: '' }],
    });
    expect(output.report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          code: 'EMPTY_LINK_TOOLTIP_DROPPED',
          action: 'dropped',
          address: 'A1',
        }),
      ]),
    );
    expect(() => toSheetJS(awaitedFile, { unsupported: 'strict' })).toThrowError(
      expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
    );
    const bytes = XLSX.write(output.workbook, { type: 'buffer', bookType: 'xlsx' });
    const imported = fromSheetJS(XLSX.read(bytes, { type: 'buffer' }));
    const restored = decodeWorkbookFile(imported.file).sheets[0].cells['0:0'];
    expect(restored.note).toBe('');
    expect(restored.link).toEqual({ target: 'https://example.com/' });
    expect(decodeWorkbookFile(imported.file).sheets[0].cells['0:1'].note).toBe('');
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});

it('exports Unicode link targets as reported, equivalent ASCII URLs', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Links', rows: 4, columns: 1 }] });
  try {
    const sheet = book.getSheets()[0];
    await sheet.range('A1:A4').setValues([['one'], ['two'], ['ascii'], ['long']]);
    const targets = [
      'https://例子.测试/é/🙂?x=1&y=2#片段',
      'mailto:用户@example.com?subject=你好',
      'https://example.com/a%20b?x=1&y=2#frag',
      'https://example.com/' + 'é'.repeat(1000),
    ];
    for (let i = 0; i < targets.length; i++)
      await sheet.range(`A${i + 1}`).setLink({ target: targets[i] });
    const file = await book.toJSON();
    const result = writeXlsx(file, XLSX);
    expect(result.report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ code: 'XLSX_LINK_URL_NORMALIZED', count: 2, address: 'A1' }),
        expect.objectContaining({ code: 'XLSX_LINK_URL_UNSAFE_LENGTH', count: 1, address: 'A4' }),
      ]),
    );
    const sheetjs = XLSX.read(result.bytes, { type: 'array' }).Sheets.Links;
    expect(sheetjs.A1.l.Target).toBe(new URL(targets[0]).href);
    expect(sheetjs.A2.l.Target).toBe(new URL(targets[1]).href);
    expect(sheetjs.A3.l.Target).toBe(targets[2]);
    expect(sheetjs.A4.l.Target).not.toBe(targets[3]);
    const imported = fromSheetJS(XLSX.read(result.bytes, { type: 'array' }));
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_LINK_URL_IMPORT_UNCERTAIN', count: 1, address: 'A4' }),
    );
    const restored = new FileReader(imported.file);
    try {
      const sheetId = imported.file.sheets[0].id;
      expect(restored.getCell(sheetId, 0, 0)?.link?.target).toBe(new URL(targets[0]).href);
      expect(restored.getCell(sheetId, 1, 0)?.link?.target).toBe(new URL(targets[1]).href);
      expect(restored.getCell(sheetId, 2, 0)?.link?.target).toBe(targets[2]);
    } finally {
      restored.dispose();
    }
    expect(() => writeXlsx(file, XLSX, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    expect((await sheet.range('A1').getLinks())[0][0]?.target).toBe(targets[0]);
  } finally {
    await book.deleteStorage();
  }
});

it('reports nonempty link tooltip round-trip risk without confusing empty or absent tooltips', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Data', rows: 4, columns: 1 }] });
  try {
    const sheet = book.getSheets()[0];
    await sheet.range('A1:A4').setValues([['one'], ['empty'], ['absent'], ['two']]);
    await sheet.range('A1').setLink({ target: 'https://example.com/', tooltip: 'ordinary tip' });
    await sheet.range('A2').setLink({ target: 'https://example.com/', tooltip: '' });
    await sheet.range('A3').setLink({ target: 'https://example.com/' });
    await sheet.range('A4').setLink({ target: 'https://example.com/', tooltip: 'tip🙂' });
    const file = await book.toJSON();
    const result = writeXlsx(file, XLSX);
    expect(result.report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          code: 'LINK_TOOLTIP_INTEROP',
          action: 'approximated',
          count: 2,
          address: 'A1',
        }),
        expect.objectContaining({
          code: 'EMPTY_LINK_TOOLTIP_DROPPED',
          action: 'dropped',
          count: 1,
          address: 'A2',
        }),
      ]),
    );
    const parsed = XLSX.read(result.bytes, { type: 'array' }).Sheets.Data;
    expect(parsed.A1.l.Tooltip).toBe('ordinary tip');
    expect(parsed.A4.l.Tooltip).toBe('tip🙂');
    expect(() => writeXlsx(file, XLSX, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    await sheet.range('A1').setLink({ target: 'https://example.com/' });
    await sheet.range('A2').setLink({ target: 'https://example.com/' });
    await sheet.range('A4').setLink({ target: 'https://example.com/' });
    const withoutTooltips = await book.toJSON();
    expect(() => writeXlsx(withoutTooltips, XLSX, { unsupported: 'strict' })).not.toThrow();
  } finally {
    await book.deleteStorage();
  }
});

it('reports unsupported number formats while retaining their original codes', async () => {
  const source = {
    SheetNames: ['Data'],
    Sheets: {
      Data: {
        A1: { t: 'n', v: 45293.5, z: 'd-mmm-yy h:mm' },
        A2: { t: 'n', v: 1234, z: '0.##E+00' },
        '!ref': 'A1:A2',
      },
    },
  };
  const imported = fromSheetJS(source);
  expect(imported.report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({
        code: 'NUMBER_FORMAT_APPROXIMATED',
        action: 'approximated',
        count: 2,
        address: 'A1',
      }),
    ]),
  );
  expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrowError(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
  const exported = toSheetJS(imported.file);
  expect(exported.workbook.Sheets.Data.A1.z).toBe('d-mmm-yy h:mm');
  expect(exported.workbook.Sheets.Data.A2.z).toBe('0.##E+00');
});

it('recognizes escaped date-time separators and displays the time', async () => {
  const source = {
    SheetNames: ['Data'],
    Sheets: { Data: { A1: { t: 'n', v: 45293.5, z: 'yyyy\\-mm\\-dd\\ hh:mm' }, '!ref': 'A1' } },
  };
  const imported = fromSheetJS(source, { unsupported: 'strict' });
  const book = await new Workbook(imported.file).ready();
  try {
    expect(await book.getSheets()[0].range('A1').getDisplayValues()).toEqual([
      ['2024-01-02 12:00'],
    ]);
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});

it('converts row pixels to XLSX points and reports font-dependent column widths', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Dimensions', rows: 120, columns: 26 }] });
  try {
    const sheet = book.getSheets()[0];
    await sheet.setRowHeight(100, 42);
    await sheet.setRowHidden(100, true);
    await sheet.setColumnWidth(20, 140);
    await sheet.setColumnHidden(20, true);
    const file = await book.toJSON();
    const result = toSheetJS(file);
    expect(result.workbook.Sheets.Dimensions['!rows'][100]).toEqual({ hpt: 31.5, hidden: true });
    expect(result.report.issues).toContainEqual(
      expect.objectContaining({
        code: 'EXPORT_WIDTH_APPROXIMATED',
        action: 'approximated',
        count: 1,
      }),
    );
    expect(() => toSheetJS(file, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const bytes = XLSX.write(result.workbook as XLSX.WorkBook, {
      bookType: 'xlsx',
      type: 'buffer',
      cellStyles: true,
    });
    const parsed = XLSX.read(bytes, { type: 'buffer', cellStyles: true });
    expect(parsed.Sheets.Dimensions['!rows']![100]).toMatchObject({ hpt: 31.5, hidden: true });
    const imported = fromSheetJS(parsed);
    expect(imported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'WIDTH_APPROXIMATED', action: 'approximated' }),
    );
    const snapshot = decodeWorkbookFile(imported.file);
    const restored = snapshot.sheets[0];
    expect(restored.rows[restored.rowOrder[100]]).toEqual({ size: 42, hidden: true });
    expect(restored.columns[restored.columnOrder[20]]?.hidden).toBe(true);
    const rowOnly = structuredClone(file);
    delete rowOnly.sheets[0].columns.meta;
    expect(() => toSheetJS(rowOnly, { unsupported: 'strict' })).not.toThrow();
    const zero = structuredClone(rowOnly);
    zero.sheets[0].rows.meta![0] = { size: 0 };
    const zeroExport = toSheetJS(zero);
    expect(zeroExport.workbook.Sheets.Dimensions['!rows'][0]).toEqual({ hidden: true });
    expect(zeroExport.report.issues).toContainEqual(
      expect.objectContaining({ code: 'ZERO_ROW_HEIGHT_NOT_EXPORTED', action: 'approximated' }),
    );
    expect(() => toSheetJS(zero, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
  } finally {
    await book.deleteStorage();
  }
});

it('imports explicit zero XLSX dimensions and exports them as hidden axes with a filter', () => {
  const bytes = readFileSync('benchmarks/xlsx-zero-axes-2026-12-20/source.xlsx');
  const parsed = XLSX.read(bytes, { bookFiles: true, cellStyles: true });
  const { file, report } = fromSheetJS(parsed);
  const [sheet] = file.sheets;
  expect(sheet.rows.meta?.[1]).toEqual({ size: 0 });
  expect(sheet.rows.meta?.[119]).toEqual({ size: 0 });
  expect(sheet.rows.meta?.[3]).toEqual({ size: 30, hidden: true });
  expect(sheet.columns.meta?.[1]).toEqual({ size: 0 });
  expect(sheet.columns.meta?.[11]).toEqual({ size: 0 });
  expect(sheet.filter).toMatchObject({
    criteria: [{ column: 3, operator: 'eq', value: 'keep' }],
  });
  expect(report.issues.map(({ code }) => code)).not.toContain('WIDTH_APPROXIMATED');

  const object = toSheetJS(file).workbook.Sheets.Dimensions;
  expect(object['!rows'][1]).toEqual({ hidden: true });
  expect(object['!rows'][119]).toEqual({ hidden: true });
  expect(object['!cols'][1]).toEqual({ hidden: true });
  expect(object['!cols'][11]).toEqual({ hidden: true });

  const exported = writeXlsx(file, XLSX);
  expect(exported.report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({
        code: 'ZERO_ROW_HEIGHT_NOT_EXPORTED',
        action: 'approximated',
        count: 2,
      }),
      expect.objectContaining({
        code: 'ZERO_COLUMN_WIDTH_NOT_EXPORTED',
        action: 'approximated',
        count: 2,
      }),
      expect.objectContaining({ code: 'XLSX_WORKSHEET_FILTER_EXPORTED' }),
    ]),
  );
  expect(exported.report.issues.map(({ code }) => code)).not.toContain('EXPORT_WIDTH_APPROXIMATED');
  const saved = XLSX.read(exported.bytes, { bookFiles: true, cellStyles: true });
  const hidden = (axes: Array<{ hidden?: boolean } | undefined> = []) =>
    axes.flatMap((axis, index) => (axis?.hidden ? [index] : []));
  expect(hidden(saved.Sheets.Dimensions['!rows'])).toEqual([1, 2, 3, 119]);
  expect(hidden(saved.Sheets.Dimensions['!cols'])).toEqual([1, 11]);
  expect(saved.Sheets.Dimensions.A2.v).toBe('Zero height');
  expect(saved.Sheets.Dimensions.B5.v).toBe('Hidden column');
  expect(saved.Sheets.Dimensions.D6.v).toBe('keep');
  expect(fromSheetJS(saved).file.sheets[0].filter).toEqual(sheet.filter);
  expect(() => writeXlsx(file, XLSX, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('imports independently authored row heights in points as pixels', () => {
  const source = XLSX.read(readFileSync('benchmarks/axis-dimension-openpyxl-2026-11-12.xlsx'), {
    type: 'buffer',
    cellStyles: true,
  });
  const imported = fromSheetJS(source);
  const sheet = decodeWorkbookFile(imported.file).sheets[0];
  expect(sheet.rows[sheet.rowOrder[100]]).toEqual({ size: 42, hidden: true });
  expect(sheet.columns[sheet.columnOrder[20]]?.hidden).toBe(true);
  expect(imported.report.issues).toContainEqual(
    expect.objectContaining({ code: 'WIDTH_APPROXIMATED' }),
  );
});

it('imports a standard frozen pane and reports independently authored split panes', () => {
  const source = XLSX.read(readFileSync('benchmarks/xlsx-pane-openpyxl-2026-11-12.xlsx'), {
    type: 'buffer',
    bookFiles: true,
  });
  const imported = fromSheetJS(source);
  expect(imported.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'WORKSHEET_PANE_UNSUPPORTED',
      action: 'dropped',
      count: 1,
    }),
  );
  expect(imported.file.sheets.map((sheet) => sheet.freeze)).toEqual([
    { rows: 3, columns: 2 },
    { rows: 0, columns: 0 },
  ]);
  expect(() => fromSheetJS(source, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('does not count pane-like text inside worksheet comments or CDATA', () => {
  const source = {
    SheetNames: ['Data'],
    Sheets: { Data: { A1: { t: 'n', v: 1 }, '!ref': 'A1' } },
    files: {
      'xl/worksheets/sheet1.xml': {
        content: new TextEncoder().encode(
          '<worksheet><!-- <pane/> --><![CDATA[<pane/>]]><sheetViews/></worksheet>',
        ),
      },
    },
  };
  const result = fromSheetJS(source);
  expect(result.report.issues.some((issue) => issue.code === 'WORKSHEET_PANE_UNSUPPORTED')).toBe(
    false,
  );
});

it('imports independent row-only, column-only and combined frozen panes', () => {
  const source = XLSX.read(readFileSync('benchmarks/xlsx-freeze-openpyxl-2026-11-12.xlsx'), {
    type: 'buffer',
    bookFiles: true,
  });
  const result = fromSheetJS(source);
  expect(result.report.issues.some((issue) => issue.feature === '!margins')).toBe(false);
  expect(result.file.sheets[0].printSettings?.margins).toMatchObject({ left: 0.75, top: 1 });
  expect(result.file.sheets.map((sheet) => sheet.freeze)).toEqual([
    { rows: 4, columns: 0 },
    { rows: 0, columns: 3 },
    { rows: 3, columns: 2 },
  ]);
  expect(result.report.issues.some((issue) => issue.code === 'WORKSHEET_PANE_UNSUPPORTED')).toBe(
    false,
  );
});

it('writes only non-overlapping decimal validation through the verified XLSX archive', async () => {
  const book = await createWorkbook({
    sheets: [{ name: 'Data' }, { name: 'Other' }],
  });
  try {
    const [sheet, other] = book.getSheets();
    await sheet.range('A1').setValues([[42]]);
    await sheet.setFreeze(1, 1);
    const entry = (id: string, target: string, rule: ValidationEntry['rule']): ValidationEntry => ({
      id,
      range: sheet.range(target).bounds,
      rule,
    });
    const warning = {
      kind: 'number',
      operator: 'notBetween',
      first: -1.25,
      second: 0.5,
      allowBlank: true,
      policy: 'warn',
    } as const;
    const reject = {
      kind: 'number',
      operator: 'gte',
      first: 0,
      allowBlank: true,
      policy: 'reject',
    } as const;
    const supported = [entry('warn', 'B2:C3', warning), entry('stop', 'D2', reject)];
    await sheet.setValidationRules(supported);
    const file = await book.toNativeJSON();
    expect(file.schemaVersion).toBe(4);
    if (file.schemaVersion !== 4) throw new Error('Expected native validation');
    expect(file.sheets[1].validation).toEqual([]);
    file.sheets[0].validation[0].id = 'export only';
    expect(await sheet.getValidationRules()).toEqual(supported);
    expect(await other.getValidationRules()).toEqual([]);
    await expect(book.toJSON()).rejects.toMatchObject({ code: 'UNSUPPORTED_FEATURE' });

    const exact = writeXlsx(file, XLSX, { unsupported: 'strict' });
    expect(exact.report.issues).toEqual([
      expect.objectContaining({ code: 'XLSX_DECIMAL_VALIDATION_EXPORTED', count: 2 }),
    ]);
    const parsed: SheetJSWorkbook = XLSX.read(exact.bytes, { type: 'array', bookFiles: true });
    const xml = (index: number) =>
      new TextDecoder().decode(parsed.files![`xl/worksheets/sheet${index}.xml`].content);
    expect(xml(1)).toContain('<dataValidations count="2">');
    expect(xml(1)).toContain(
      'operator="notBetween" allowBlank="1" showErrorMessage="1" errorStyle="warning" sqref="B2:C3"><formula1>-1.25</formula1><formula2>0.5</formula2>',
    );
    expect(xml(1)).toContain(
      'operator="greaterThanOrEqual" allowBlank="1" showErrorMessage="1" errorStyle="stop" sqref="D2"><formula1>0</formula1>',
    );
    expect(xml(2)).not.toContain('<dataValidations');
    expect(parsed.Sheets.Data.A1.v).toBe(42);
    expect(fromSheetJS(parsed).file.sheets[0].freeze).toEqual({ rows: 1, columns: 1 });
    const recovered = fromSheetJSWithValidation(parsed, { unsupported: 'strict' });
    expect(recovered.file.schemaVersion).toBe(4);
    if (recovered.file.schemaVersion !== 4) throw new Error('Expected restored validation');
    expect(recovered.file.sheets[0].validation.map(({ range, rule }) => ({ range, rule }))).toEqual(
      supported.map(({ range, rule }) => ({ range, rule })),
    );

    const compressed = {
      ...XLSX,
      write: (workbook: XLSX.WorkBook) =>
        XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
    };
    expect(writeXlsx(file, compressed).report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_VALIDATION_REPACK_SKIPPED',
        action: 'dropped',
        count: 2,
      }),
    );
    expect(() => writeXlsx(file, compressed, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );

    file.sheets[0].validation.push(
      entry('overlap', 'C3', { kind: 'list', values: ['Open'], allowBlank: true, policy: 'warn' }),
      entry('precision', 'E2', { ...reject, first: 0.1234567891234567 }),
    );
    const spy = vi.fn(XLSX.write);
    expect(() => writeXlsx(file, { ...XLSX, write: spy }, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    expect(spy).not.toHaveBeenCalled();
    const compatible = writeXlsx(file, XLSX);
    expect(compatible.report.issues).toEqual([
      expect.objectContaining({ code: 'XLSX_DECIMAL_VALIDATION_EXPORTED', count: 1 }),
      expect.objectContaining({ code: 'XLSX_VALIDATION_NOT_EXPORTED', count: 3 }),
    ]);
    file.sheets[0].validation.push(structuredClone(file.sheets[0].validation[1]));
    expect(() => writeXlsx(file, XLSX)).toThrow('Invalid XLSX validation source range or identity');
  } finally {
    book.dispose();
  }
});

it('writes scoped numeric conditional rules and styles alongside validation without baking styling into cells', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Data' }, { name: 'Other' }] });
  try {
    const [sheet, other] = book.getSheets();
    await sheet.range('B2:B3').setValues([[0], [5]]);
    await sheet.setFreeze(1, 1);
    await sheet.setValidationRules([
      {
        id: 'decimal',
        range: sheet.range('D1').bounds,
        rule: { kind: 'number', operator: 'gt', first: 0, allowBlank: true, policy: 'reject' },
      },
    ]);
    const band: ConditionalRule = {
      id: 'band',
      range: sheet.range('B2:C4').bounds,
      condition: { kind: 'number', operator: 'between', first: 0, second: 8.25 },
      style: { color: '#123abc', background: '#abcd12', bold: true },
      stopIfTrue: true,
    };
    await sheet.setConditionalFormats([
      band,
      {
        ...band,
        id: 'different',
        range: sheet.range('B3').bounds,
        condition: { kind: 'number', operator: 'neq', first: 2 },
        style: { italic: true, bold: false, underline: false },
        stopIfTrue: false,
      },
    ]);
    await other.setConditionalFormats([{ ...band, range: other.range('A1').bounds }]);
    const file = await book.toNativeJSON();
    if (file.schemaVersion !== 5) throw new Error('Expected conditional formatting');
    const output = writeXlsx(file, XLSX);
    const parsed: SheetJSWorkbook = XLSX.read(output.bytes, { type: 'array', bookFiles: true });
    const xml = (path: string) => new TextDecoder().decode(parsed.files![path].content);
    const worksheet = xml('xl/worksheets/sheet1.xml');
    expect(worksheet).toContain(
      '<conditionalFormatting sqref="B2:C4"><cfRule type="expression" dxfId="0" priority="1" stopIfTrue="1"><formula>IF(AND(ISNUMBER(B2),NOT(ISLOGICAL(B2))),AND(B2&gt;=0,B2&lt;=8.25),FALSE())</formula>',
    );
    expect(worksheet).toContain(
      '<conditionalFormatting sqref="B3"><cfRule type="expression" dxfId="1" priority="2"><formula>IF(AND(ISNUMBER(B3),NOT(ISLOGICAL(B3))),B3&lt;&gt;2,FALSE())</formula>',
    );
    expect(worksheet.indexOf('</conditionalFormatting>')).toBeLessThan(
      worksheet.indexOf('<dataValidations'),
    );
    expect(worksheet).toContain('state="frozen"');
    expect(worksheet).toMatch(/<c r="B2"><v>0<\/v><\/c>/);
    expect(xml('xl/worksheets/sheet2.xml')).toContain(
      'sqref="A1"><cfRule type="expression" dxfId="0" priority="1"',
    );
    expect(xml('xl/styles.xml')).toContain(
      '<dxfs count="2"><dxf><font><b/><color rgb="FF123ABC"/></font><fill><patternFill><bgColor rgb="FFABCD12"/></patternFill></fill></dxf><dxf><font><b val="0"/><i/><u val="none"/></font></dxf></dxfs>',
    );
    expect(output.report.summary).toMatchObject({ dropped: 0, approximated: 2 });
    expect(
      output.report.issues.filter(({ code }) => code === 'XLSX_NUMERIC_CONDITIONAL_EXPORTED'),
    ).toEqual([expect.objectContaining({ count: 1, action: 'preserved', sheetId: sheet.id })]);
    expect(
      output.report.issues.filter(({ code }) => code === 'XLSX_CONDITIONAL_STOP_ON_SAVE'),
    ).toEqual([
      expect.objectContaining({ count: 1, action: 'approximated', sheetId: sheet.id }),
      expect.objectContaining({ count: 1, action: 'approximated', sheetId: other.id }),
    ]);
    const withoutStop = structuredClone(file);
    for (const { conditionalFormats } of withoutStop.sheets)
      for (const rule of conditionalFormats) rule.stopIfTrue = false;
    expect(
      writeXlsx(withoutStop, XLSX, { unsupported: 'strict' }).report.summary.approximated,
    ).toBe(0);
    expect(() => writeXlsx(file, XLSX, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    expect(fromSheetJSWithValidation(parsed).report.issues).toContainEqual(
      expect.objectContaining({ feature: 'conditional-formatting', action: 'dropped' }),
    );
    expect(await sheet.getConditionalStyles('B2:B3')).toEqual([band.style, band.style]);

    file.sheets[0].conditionalFormats.unshift({
      ...band,
      id: 'text',
      condition: { kind: 'text', operator: 'equals', value: 'Ready', caseSensitive: false },
    });
    file.sheets[0].conditionalFormats.push({
      ...band,
      id: 'precision',
      condition: { kind: 'number', operator: 'lt', first: 0.1234567891234567 },
    });
    const spy = vi.fn(XLSX.write);
    expect(() => writeXlsx(file, { ...XLSX, write: spy }, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    expect(spy).not.toHaveBeenCalled();
    expect(writeXlsx(file, XLSX).report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_CONDITIONAL_NOT_EXPORTED',
        count: 1,
        action: 'dropped',
      }),
    );
    const compressed = {
      ...XLSX,
      write: (workbook: XLSX.WorkBook) =>
        XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
    };
    expect(writeXlsx(file, compressed).report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_CONDITIONAL_REPACK_SKIPPED',
        count: 3,
        action: 'dropped',
      }),
    );
    file.sheets[0].conditionalFormats.push(band);
    expect(() => writeXlsx(file, XLSX)).toThrow(
      'Invalid XLSX conditional formatting source range or identity',
    );
  } finally {
    book.dispose();
  }
});

it.each([
  ['openpyxl', '5d91c991c6117f7fbf0527ffa64e25ba523e383284736c9c31e95174cbe0a9a3', true],
  ['calc-saved', 'a311c173fb27ba26c598eed8cc62d9e3d97769a08b8f24f5fb83453dee644246', false],
])(
  'reports XLSX multi-area comparisons once per source rule and round-trips %s rectangles',
  (source, sha256, stopIfTrue) => {
    const bytes = readFileSync(`benchmarks/xlsx-multi-area-conditional-${source}-2026-12-05.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(sha256);
    const options = { bookFiles: true, sheetStubs: true, cellFormula: true };
    const parsed = XLSX.read(bytes, options);
    const { file, report } = fromSheetJSWithRules(parsed);
    expect(report.issues.filter(({ feature }) => feature === 'conditional-formatting')).toEqual([
      expect.objectContaining({ code: 'XLSX_CELL_IS_CONDITIONAL_IMPORTED', count: 2 }),
      expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 1 }),
    ]);
    expect(() => fromSheetJSWithRules(parsed, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    if (file.schemaVersion !== 5) throw new Error('Expected imported rules');
    expect(file.sheets[0].conditionalFormats.map(({ stopIfTrue }) => stopIfTrue)).toEqual([
      stopIfTrue,
      stopIfTrue,
      false,
    ]);
    const exportResult = writeXlsx(file, XLSX);
    const { file: restored } = fromSheetJSWithRules(XLSX.read(exportResult.bytes, options));
    const withoutIds = (rules: ConditionalRule[]) => rules.map(({ id: _id, ...rule }) => rule);
    expect(
      restored.schemaVersion === 5 && withoutIds(restored.sheets[0].conditionalFormats),
    ).toEqual(withoutIds(file.sheets[0].conditionalFormats));
  },
);

it.each(['source', 'calc-saved'])(
  'round-trips referenced cell comparisons from %s',
  async (fixture) => {
    const options = { bookFiles: true, cellFormula: true, sheetStubs: true };
    const input = XLSX.read(
      readFileSync(`benchmarks/xlsx-referenced-conditional-2026-12-05/${fixture}.xlsx`),
      options,
    );
    const { file, report } = fromSheetJSWithRules(input);
    if (file.schemaVersion !== 5) throw new Error('Expected referenced conditional rules');
    expect(report.issues.filter(({ feature }) => feature === 'conditional-formatting')).toEqual([
      expect.objectContaining({ code: 'XLSX_REFERENCED_CONDITIONAL_IMPORTED', count: 4 }),
      expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 3 }),
    ]);
    const expected = file.sheets[0].conditionalFormats;
    expect(expected).toHaveLength(7);
    expect(expected[0].stopIfTrue).toBe(fixture === 'source');
    expect(expected[1].stopIfTrue).toBe(expected[0].stopIfTrue);
    expect(expected[1].condition).toMatchObject({
      expression: expect.stringContaining('(C5>$H$1)'),
    });
    expect(expected[3].condition).toMatchObject({
      expression: expect.stringContaining('(G2>=MIN($H2,$I2))'),
    });
    expect(expected[5].condition).toMatchObject({
      expression: expect.stringContaining('(J5>MAX((-(2)),K$1))'),
    });
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      const color = async (cell: string) => (await sheet.getConditionalStyles(cell))[0].background;
      for (const cell of ['A2', 'C5']) expect(await color(cell)).toBe('#f09999');
      for (const cell of ['A3', 'A4', 'C6', 'C7', 'O2', 'L2', 'M2', 'N2'])
        expect(await color(cell)).toBeUndefined();
      for (const cell of ['E2', 'E3', 'G3']) expect(await color(cell)).toBe('#9ad4a1');
      expect(await color('G2')).toBeUndefined();
      for (const cell of ['J2', 'J5']) expect(await color(cell)).toBe('#a5bff3');
      await sheet.range('H1').setValues([[6]]);
      expect(await color('C5')).toBeUndefined();
      expect(await color('A2')).toBe('#f09999');
      await sheet.range('H3:I3').setValues([[4, 9]]);
      expect(await color('G3')).toBe('#9ad4a1');
      await sheet.range('K1').setValues([[8]]);
      expect(await color('J5')).toBeUndefined();
      expect(await color('J2')).toBe('#a5bff3');
      await sheet.range('H4').setValues([[2]]);
      expect(await color('O2')).toBe('#e5b3f6');
      await sheet.range('H4').setValues([[true]]);
      expect(await color('O2')).toBeUndefined();
      await sheet.range('H4').setValues([[null]]);
      expect(await color('O2')).toBeUndefined();
      const restored = fromSheetJSWithRules(
        XLSX.read(writeXlsx(await book.toNativeJSON(), XLSX).bytes, options),
      ).file;
      if (restored.schemaVersion !== 5) throw new Error('Expected restored comparisons');
      const withoutId = ({ id: _id, ...rule }: ConditionalRule) => rule;
      expect(restored.sheets[0].conditionalFormats.map(withoutId)).toEqual(expected.map(withoutId));
    } finally {
      await book.deleteStorage();
    }
  },
);

it('accounts for referenced thresholds on each shared relative axis', () => {
  const group = (range: string, formula: string) =>
    `<conditionalFormatting sqref="${range}"><cfRule type="cellIs" operator="greaterThan" priority="1" dxfId="0"><formula>${formula}</formula></cfRule></conditionalFormatting>`;
  const plan = (range: string, formula: string) =>
    planConditionalImport([group(range, formula)], [{ style: { bold: true }, fixedColors: false }]);
  expect(plan('A2:A3 C2:C4', '$B99998')).toMatchObject({
    referencedComparisons: 1,
    dependencyRows: 100000,
  });
  expect(plan('A2:A3 C2:C5', '$B99998')).toMatchObject({ mappedRules: 0, total: 1 });
  expect(plan('C2:D2 C5:E5', 'ALJ$1')).toMatchObject({
    referencedComparisons: 1,
    dependencyColumns: 1000,
  });
  expect(plan('C2:D2 C5:F5', 'ALJ$1')).toMatchObject({ mappedRules: 0, total: 1 });
});

it.each([
  ['source', true],
  ['calc-saved', false],
] as const)('round-trips multi-area literal text rules from %s', async (fixture, stopIfTrue) => {
  const options = { bookFiles: true, sheetStubs: true, cellFormula: true };
  const parsed: SheetJSWorkbook = XLSX.read(
    readFileSync(`benchmarks/xlsx-multi-area-text-2026-12-05/${fixture}.xlsx`),
    options,
  );
  const { file, report } = fromSheetJSWithRules(parsed);
  expect(report.issues.filter(({ feature }) => feature === 'conditional-formatting')).toEqual([
    expect.objectContaining({ code: 'XLSX_TEXT_CONDITIONAL_IMPORTED', count: 4 }),
    expect.objectContaining({ code: 'XLSX_FORMULA_CONDITIONAL_IMPORTED', count: 1 }),
    expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 1 }),
  ]);
  expect(() => fromSheetJSWithRules(parsed, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
  if (file.schemaVersion !== 5) throw new Error('Expected imported styles');
  const expected = file.sheets[0].conditionalFormats;
  expect(expected).toHaveLength(9);
  expect(
    expected.map(({ condition }) =>
      condition.kind === 'text' ? condition.operator : condition.kind,
    ),
  ).toEqual([
    'contains',
    'contains',
    'formula',
    'startsWith',
    'startsWith',
    'endsWith',
    'endsWith',
    'notContains',
    'notContains',
  ]);
  expect(expected.map((rule) => rule.stopIfTrue)).toEqual([
    stopIfTrue,
    stopIfTrue,
    false,
    false,
    false,
    false,
    false,
    false,
    false,
  ]);
  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    const style = async (cell: string) => (await sheet.getConditionalStyles(cell))[0];
    const ready = stopIfTrue ? { color: '#c01020' } : { color: '#c01020', bold: true };
    for (const cell of ['A2', 'C6']) expect(await style(cell)).toEqual(ready);
    for (const cell of ['A3', 'C2', 'C7']) expect(await style(cell)).toEqual({ bold: true });
    for (const cell of ['E2', 'E6']) expect(await style(cell)).toEqual({ color: '#008040' });
    for (const cell of ['G2', 'I5']) expect(await style(cell)).toEqual({ color: '#003399' });
    for (const cell of ['K2', 'M5']) expect(await style(cell)).toEqual({ color: '#993399' });
    for (const cell of ['E3', 'E7', 'G3', 'I6', 'K3', 'M6', 'O2', 'Q5'])
      expect(await style(cell)).toEqual({});
    await sheet.range('C6').setValues([['waiting']]);
    expect(await style('C6')).toEqual({ bold: true });
    await book.undo();
    expect(await style('C6')).toEqual(ready);
    const exported = writeXlsx(await book.toNativeJSON(), XLSX);
    const workbook: SheetJSWorkbook = XLSX.read(exported.bytes, options);
    const xml = new TextDecoder().decode(workbook.files!['xl/worksheets/sheet1.xml'].content);
    expect(xml).toContain(
      '<formula>IF(ISTEXT(C6),ISNUMBER(FIND(LOWER("ready"),LOWER(C6))),FALSE())</formula>',
    );
    const restored = fromSheetJSWithRules(workbook).file;
    if (restored.schemaVersion !== 5) throw new Error('Expected exported text rules');
    const withoutId = ({ id: _id, ...rule }: ConditionalRule) => rule;
    expect(restored.sheets[0].conditionalFormats.map(withoutId)).toEqual(expected.map(withoutId));
  } finally {
    await book.deleteStorage();
  }
});

it.each(['source', 'calc-saved'])(
  'round-trips blank and error conditional rules from %s',
  async (fixture) => {
    const parsed = XLSX.read(
      readFileSync(`benchmarks/xlsx-presence-conditional-2026-12-05/${fixture}.xlsx`),
      { bookFiles: true, cellFormula: true, sheetStubs: true },
    );
    const { file, report } = fromSheetJSWithRules(parsed);
    if (file.schemaVersion !== 5) throw new Error('Expected presence rules');
    const source = fixture === 'source';
    expect(report.issues.filter(({ feature }) => feature === 'conditional-formatting')).toEqual([
      expect.objectContaining({ code: 'XLSX_FORMULA_CONDITIONAL_IMPORTED', count: source ? 4 : 6 }),
      ...(source
        ? [expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 2 })]
        : []),
    ]);
    const expected = file.sheets[0].conditionalFormats;
    expect(
      expected.map(({ condition }) => condition.kind === 'formula' && condition.expression),
    ).toEqual([
      'LEN(TRIM(B2))=0',
      'LEN(TRIM(H4))=0',
      'LEN(TRIM(C2))>0',
      'ISERROR(D2)',
      'ISERROR(I4)',
      'NOT(ISERROR(E2))',
      ...(source ? [] : ['LEN(TRIM(F2))=0', 'ISERROR(G2)']),
    ]);
    expect(expected.map(({ stopIfTrue }) => stopIfTrue)).toEqual([
      source,
      source,
      ...Array(expected.length - 2).fill(false),
    ]);
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      const style = async (cell: string) => (await sheet.getConditionalStyles(cell))[0].background;
      for (const cell of ['B2', 'B3', 'B4', 'H4']) expect(await style(cell)).toBe('#abe6a2');
      for (const cell of ['B5', 'B6', 'B7', 'B8', 'B9', 'B10', 'B11', 'H5'])
        expect(await style(cell)).toBeUndefined();
      for (const cell of ['C5', 'C6', 'C8', 'C9', 'C11']) expect(await style(cell)).toBe('#f6d688');
      for (const cell of ['C2', 'C3', 'C4', 'C7', 'C10']) expect(await style(cell)).toBeUndefined();
      for (const cell of ['D7', 'D10', 'I4']) expect(await style(cell)).toBe('#f09a9a');
      for (const cell of ['D2', 'D3', 'I5']) expect(await style(cell)).toBeUndefined();
      for (const cell of ['E2', 'E3', 'E4', 'E5', 'E6', 'E8', 'E9', 'E11'])
        expect(await style(cell)).toBe('#b7c7ef');
      for (const cell of ['E7', 'E10']) expect(await style(cell)).toBeUndefined();
      await sheet.range('H4').setValues([['filled']]);
      expect(await style('H4')).toBeUndefined();
      await book.undo();
      expect(await style('H4')).toBe('#abe6a2');
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      const workbook: SheetJSWorkbook = XLSX.read(exported.bytes, {
        bookFiles: true,
        cellFormula: true,
      });
      const xml = new TextDecoder().decode(workbook.files!['xl/worksheets/sheet1.xml'].content);
      expect(xml).toContain('<cfRule type="containsBlanks"');
      expect(xml).toContain('<formula>LEN(TRIM(H4))=0</formula>');
      expect(xml).toContain('<cfRule type="notContainsErrors"');
      const restored = fromSheetJSWithRules(workbook).file;
      if (restored.schemaVersion !== 5) throw new Error('Expected reimported rules');
      const withoutId = ({ id: _id, ...rule }: ConditionalRule) => rule;
      expect(restored.sheets[0].conditionalFormats.map(withoutId)).toEqual(expected.map(withoutId));
    } finally {
      await book.deleteStorage();
    }
  },
);

it('keeps ambiguous or underflowing multi-area blank formulas as reported losses', () => {
  const plan = planConditionalImport(
    [
      '<conditionalFormatting sqref="H4:H5 B2:B11"><cfRule type="expression" priority="1" dxfId="0"><formula>LEN(TRIM(H4))=0</formula></cfRule></conditionalFormatting>',
      '<conditionalFormatting sqref="B2:B11 H4:H5"><cfRule type="expression" priority="2" dxfId="0"><formula>LEN(TRIM(B2))=0</formula></cfRule></conditionalFormatting>',
      '<conditionalFormatting sqref="B2:B11 H4:H5"><cfRule type="containsBlanks" priority="3" dxfId="0"><formula>LEN(TRIM(B2))=1e-999</formula></cfRule></conditionalFormatting>',
    ],
    [{ style: { bold: true }, fixedColors: false }],
  );
  expect(plan).toMatchObject({ total: 3, mappedRules: 1, formulaRules: 1 });
  expect(plan.rules.map(({ condition }) => condition)).toEqual([
    { kind: 'formula', expression: 'LEN(TRIM(B2))=0' },
    { kind: 'formula', expression: 'LEN(TRIM(H4))=0' },
  ]);
});

it('omits an entire multi-area text rule when its companion anchor or area capacity fails', () => {
  const replacements: Array<(xml: string) => string> = [
    (xml) => xml.replace('SEARCH("ready",A2)', 'SEARCH("ready",C6)'),
    (xml) => xml.replace('sqref="A2:A3 C6:C7"', 'sqref="A2:A3 XFD1"'),
  ];
  for (const replace of replacements) {
    const parsed: SheetJSWorkbook = XLSX.read(
      readFileSync('benchmarks/xlsx-multi-area-text-2026-12-05/source.xlsx'),
      { bookFiles: true },
    );
    const part = parsed.files!['xl/worksheets/sheet1.xml'];
    part.content = new TextEncoder().encode(replace(new TextDecoder().decode(part.content)));
    const { file, report } = fromSheetJSWithRules(parsed);
    expect(file.schemaVersion === 5 && file.sheets[0].conditionalFormats).toHaveLength(7);
    expect(report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_TEXT_CONDITIONAL_IMPORTED', count: 3 }),
    );
    expect(report.issues).toContainEqual(
      expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 2 }),
    );
  }
  const many = Array.from({ length: 1023 }, (_, index) => `A${index + 1}`).join(' ');
  const plan = planConditionalImport(
    [
      `<conditionalFormatting sqref="${many}"><cfRule type="cellIs" operator="greaterThan" priority="1" dxfId="0"><formula>0</formula></cfRule></conditionalFormatting>`,
      '<conditionalFormatting sqref="B2 C6"><cfRule type="containsText" operator="containsText" text="x" priority="2" dxfId="0"><formula>NOT(ISERROR(SEARCH("x",B2)))</formula></cfRule></conditionalFormatting>',
    ],
    [{ style: { bold: true }, fixedColors: false }],
  );
  expect(plan).toMatchObject({ mappedRules: 1, total: 2, textRules: 0 });
  expect(plan.rules).toHaveLength(1023);
});

it.each([
  ['openpyxl', '9785ab584645dea12633bc80ad6869ab88ae5701e76810d4bcc12d2bff8a4209'],
  ['calc-saved', 'f40a4d361399be724f066173945fbc2fe6cccbabceb8c3e1ee24db51cdd59c77'],
])('imports and re-exports fixed multi-area formula rules from %s', (source, sha256) => {
  const bytes = readFileSync(`benchmarks/xlsx-multi-area-fixed-formulas-${source}-2026-12-05.xlsx`);
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(sha256);
  const options = { bookFiles: true, sheetStubs: true, cellFormula: true };
  const { file, report } = fromSheetJSWithRules(XLSX.read(bytes, options));
  expect(report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'XLSX_FORMULA_CONDITIONAL_IMPORTED', count: 2 }),
      expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 1 }),
      expect.objectContaining({ code: 'XLSX_CUSTOM_VALIDATION_IMPORTED', count: 2 }),
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 1 }),
    ]),
  );
  if (file.schemaVersion !== 5) throw new Error('Expected validation and conditional rules');
  const [sheet] = file.sheets;
  expect(sheet.conditionalFormats.map(({ condition }) => condition)).toEqual([
    { kind: 'formula', expression: '($A$1>0)' },
    { kind: 'formula', expression: '($A$1>0)' },
    { kind: 'formula', expression: 'TRUE()' },
    { kind: 'formula', expression: 'TRUE()' },
  ]);
  expect(sheet.validation.map(({ rule }) => rule)).toEqual([
    ...['ISNUMBER($A$1)', 'ISNUMBER($A$1)', 'TRUE()', 'TRUE()'].map((expression) => ({
      kind: 'formula',
      policy: 'reject',
      allowBlank: true,
      expression,
    })),
  ]);
  const { bytes: exported } = writeXlsx(file, XLSX);
  const { file: restored } = fromSheetJSWithRules(XLSX.read(exported, options));
  if (restored.schemaVersion !== 5) throw new Error('Expected restored rules');
  const withoutId = <T extends { id: string }>({ id: _id, ...rule }: T) => rule;
  expect(restored.sheets[0].conditionalFormats.map(withoutId)).toEqual(
    sheet.conditionalFormats.map(withoutId),
  );
  expect(restored.sheets[0].validation.map(withoutId)).toEqual(sheet.validation.map(withoutId));
});

it.each([
  ['openpyxl', '068bf28946b80d5a2e4ad823f2dda26f0941bfefd122bf9efefbe4ce7fe51c30'],
  ['calc-saved', '8d8b6eb429de04860a3b7fbb1dc67d67dbd78b193b415ffd0533b97bd1d8efc5'],
])('round-trips XLSX formulas sharing their relative axis from %s', (source, sha256) => {
  const bytes = readFileSync(`benchmarks/xlsx-common-axis-formulas-${source}-2026-12-05.xlsx`);
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(sha256);
  const options = { bookFiles: true, sheetStubs: true, cellFormula: true };
  const { file, report } = fromSheetJSWithRules(XLSX.read(bytes, options));
  expect(report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'XLSX_FORMULA_CONDITIONAL_IMPORTED', count: 2 }),
      expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 1 }),
      expect.objectContaining({ code: 'XLSX_CUSTOM_VALIDATION_IMPORTED', count: 2 }),
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 1 }),
    ]),
  );
  if (file.schemaVersion !== 5) throw new Error('Expected validation and conditional rules');
  const [sheet] = file.sheets;
  const expected = ['$A2>=10', '$A2>=10', 'F$1>=10', 'F$1>=10'];
  expect(sheet.conditionalFormats.map(({ condition }) => condition)).toEqual(
    expected.map((expression) => ({ kind: 'formula', expression: `(${expression})` })),
  );
  expect(sheet.validation.map(({ rule }) => rule)).toEqual(
    ['$A2>0', '$A2>0', 'F$1>0', 'F$1>0'].map((expression) => ({
      kind: 'formula',
      policy: 'reject',
      allowBlank: true,
      expression,
    })),
  );
  const { bytes: exported } = writeXlsx(file, XLSX);
  const { file: restored } = fromSheetJSWithRules(XLSX.read(exported, options));
  if (restored.schemaVersion !== 5) throw new Error('Expected restored rules');
  const withoutId = <T extends { id: string }>({ id: _id, ...rule }: T) => rule;
  expect(restored.sheets[0].conditionalFormats.map(withoutId)).toEqual(
    sheet.conditionalFormats.map(withoutId),
  );
  expect(restored.sheets[0].validation.map(withoutId)).toEqual(sheet.validation.map(withoutId));
});

it('omits common-axis formulas when the longer area would read beyond sheet limits', () => {
  const conditional = (targets: string) =>
    `<conditionalFormatting sqref="${targets}"><cfRule type="expression" priority="1" dxfId="0"><formula>$A100000&gt;0</formula></cfRule></conditionalFormatting>`;
  const validation = (targets: string) =>
    planValidationImport(
      {
        rules: [
          {
            fields: new Map(
              Object.entries({
                type: 'custom',
                sqref: targets,
                allowBlank: '1',
                showErrorMessage: '1',
              }),
            ),
            body: '<formula1>$A100000&gt;0</formula1>',
          },
        ],
        formulaCells: [],
        formulaRanges: [],
      },
      '1900',
      () => undefined,
      [],
    ).finish();
  const styles = [{ style: { bold: true }, fixedColors: false }];
  expect(planConditionalImport([conditional('B2 D2')], styles).dependencyRows).toBe(100000);
  expect(validation('B2 D2').rows).toBe(100000);
  for (const targets of ['B2 D2:D3', 'D2:D3 B2']) {
    expect(planConditionalImport([conditional(targets)], styles).rules).toEqual([]);
    expect(validation(targets).entries).toEqual([]);
  }
});

it('drops the whole custom validation rule if a later area cannot be imported', () => {
  const source = {
    fields: new Map(
      Object.entries({
        type: 'custom',
        sqref: 'B2 D2',
        allowBlank: '1',
        showErrorMessage: '1',
      }),
    ),
    body: '<formula1>FALSE()</formula1>',
  };
  const plan = (merges: Parameters<typeof planValidationImport>[3] = []) =>
    planValidationImport(
      { rules: [source], formulaCells: [], formulaRanges: [] },
      '1900',
      () => undefined,
      merges,
    );
  expect(plan().finish().preserved).toBe(1);
  const invalidSecondArea = plan();
  invalidSecondArea.inspect(1, 3, { type: 'number', value: 42 });
  expect(invalidSecondArea.finish().entries).toEqual([]);
  expect(plan([{ startRow: 1, endRow: 2, startColumn: 3, endColumn: 5 }]).finish().entries).toEqual(
    [],
  );
});

it('charges each expanded conditional formula against the native text budget', () => {
  const formula = `AND(${Array(4)
    .fill(`LEN("${'x'.repeat(250)}")=250`)
    .join(',')})`;
  const source = (count: number) => {
    const targets = Array.from({ length: count }, (_, index) => `B${index + 1}`).join(' ');
    return `<conditionalFormatting sqref="${targets}"><cfRule type="expression" priority="1" dxfId="0"><formula>${formula}</formula></cfRule></conditionalFormatting>`;
  };
  const styles = [{ style: { bold: true }, fixedColors: false }];
  expect(planConditionalImport([source(500)], styles).rules).toHaveLength(500);
  expect(planConditionalImport([source(1024)], styles)).toMatchObject({
    total: 1,
    mappedRules: 0,
    rules: [],
  });
});

it('retains every area of a conditional rule or omits the entire rule at the native limit', () => {
  const source = (targets: string, priority: number) =>
    `<conditionalFormatting sqref="${targets}"><cfRule type="cellIs" dxfId="0" priority="${priority}" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>`;
  const styles = [{ style: { bold: true }, fixedColors: false }];
  const first = source('B1', 1);
  const areas = Array.from({ length: 1024 }, (_, index) => `A${index + 1}`);
  const exact = planConditionalImport([source(areas.slice(1).join(' '), 2), first], styles);
  expect(exact.rules).toHaveLength(1024);
  expect(exact.rules.at(-1)?.id).toBe('xlsx-2-1023');
  expect(exact.mappedRules).toBe(2);
  for (const targets of [areas.join(' '), 'A1 XFD1048576', 'A1 B3:A2']) {
    const overflow = planConditionalImport([source(targets, 2), first], styles);
    expect(overflow).toMatchObject({ total: 2, mappedRules: 1, rules: [{ id: 'xlsx-1' }] });
  }
  expect(planConditionalImport([source('C1 C3', 1), first], styles).rules).toEqual([]);
});

it('imports guarded numeric rules in priority order from the export and an independent Calc save', async () => {
  for (const [name, priority, stopIfTrue] of [
    ['source.xlsx', 'xlsx-1', true],
    ['calc-saved.xlsx', 'xlsx-2', false],
  ] as const) {
    const parsed = XLSX.read(
      readFileSync(`benchmarks/xlsx-conditional-reader-2026-12-03/${name}`),
      {
        bookFiles: true,
        sheetStubs: true,
        cellFormula: true,
      },
    );
    const { file, report } = fromSheetJSWithRules(parsed);
    if (file.schemaVersion !== 5)
      throw new Error(`No conditional formatting retained from ${name}`);
    expect(file.sheets[0].conditionalFormats).toMatchObject([
      {
        id: priority,
        stopIfTrue,
        range: { startRow: 1, endRow: 5, startColumn: 0, endColumn: 2 },
        condition: { kind: 'number', operator: 'between', first: -2, second: 9 },
        style: { background: '#abcd12', bold: true, color: '#123abc' },
      },
      { stopIfTrue: false, condition: { kind: 'number', operator: 'lt', first: 0 } },
    ]);
    expect(file.sheets[0].validation).toHaveLength(1);
    expect(file.sheets[1].conditionalFormats).toHaveLength(1);
    expect(report.issues.filter(({ feature }) => feature === 'conditional-formatting')).toEqual([
      expect.objectContaining({ code: 'XLSX_NUMERIC_CONDITIONAL_IMPORTED', count: 2 }),
      expect.objectContaining({ code: 'XLSX_NUMERIC_CONDITIONAL_IMPORTED', count: 1 }),
    ]);
    expect(fromSheetJSWithValidation(parsed).file.schemaVersion).toBe(4);
    const destination = await createWorkbook();
    try {
      await destination.importJSON(file);
      const [sheet] = destination.getSheets();
      expect(await sheet.getConditionalStyles('A2:B3')).toEqual([
        {},
        {
          background: '#abcd12',
          bold: true,
          color: '#123abc',
          ...(stopIfTrue ? {} : { italic: true }),
        },
        { background: '#abcd12', bold: true, color: '#123abc' },
        {},
      ]);
      await expect(sheet.range('B2').setValues([[31]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
    } finally {
      await destination.deleteStorage();
    }
  }
});

it('restores ordinary conditional rules and round-trips all six guarded text operators', async () => {
  for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
    const path = `benchmarks/xlsx-conditional-text-reader-2026-12-03/${fixture}`;
    const input = XLSX.read(readFileSync(path), { bookFiles: true, sheetStubs: true });
    const { file, report } = fromSheetJSWithRules(input);
    if (file.schemaVersion !== 5) throw new Error(`Missing conditional rules in ${fixture}`);
    const entries = file.sheets[0].conditionalFormats;
    expect(entries.map(({ condition }) => condition)).toEqual([
      { kind: 'number', operator: 'between', first: 1, second: 3 },
      { kind: 'text', operator: 'contains', value: 'R&"D"*?', caseSensitive: true },
      { kind: 'text', operator: 'startsWith', value: 'Équipe', caseSensitive: false },
      { kind: 'text', operator: 'endsWith', value: '😀', caseSensitive: true },
      { kind: 'text', operator: 'equals', value: 'Open', caseSensitive: true },
      { kind: 'text', operator: 'notEquals', value: 'hold', caseSensitive: false },
      { kind: 'text', operator: 'notContains', value: '*', caseSensitive: true },
      { kind: 'text', operator: 'contains', value: 'overdue', caseSensitive: false },
    ]);
    expect(report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ code: 'XLSX_CELL_IS_CONDITIONAL_IMPORTED', count: 1 }),
        expect.objectContaining({ code: 'XLSX_TEXT_CONDITIONAL_IMPORTED', count: 7 }),
        expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 1 }),
      ]),
    );
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      const style = { bold: true, color: '#123abc' };
      expect(await sheet.getConditionalStyles('A2:I3')).toEqual([
        style,
        style,
        style,
        style,
        style,
        style,
        style,
        {},
        style,
        {},
        {},
        style,
        {},
        {},
        {},
        {},
        {},
        style,
      ]);
      expect(await sheet.getConditionalStyles('A4:I4')).toEqual(Array(9).fill({}));
      const strictWrite = vi.fn(XLSX.write);
      expect(() =>
        writeXlsx(file, { ...XLSX, write: strictWrite }, { unsupported: 'strict' }),
      ).toThrow('Strict compatibility check failed');
      expect(strictWrite).not.toHaveBeenCalled();
      const output = writeXlsx(file, XLSX);
      expect(output.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_TEXT_CONDITIONAL_EXPORTED', count: 7 }),
      );
      const restored = fromSheetJSWithRules(XLSX.read(output.bytes, { bookFiles: true })).file;
      const withoutIds = (rules: typeof entries) => rules.map(({ id: _id, ...rule }) => rule);
      expect(
        restored.schemaVersion === 5 && withoutIds(restored.sheets[0].conditionalFormats),
      ).toEqual(withoutIds(entries));
    } finally {
      await book.deleteStorage();
    }
  }
});

it('omits conditional text patterns, unverified operands and empty styles', () => {
  const path = 'benchmarks/xlsx-conditional-text-reader-2026-12-03/source.xlsx';
  const edit = (part: string, mutate: (xml: string) => string) => {
    const input: SheetJSWorkbook = XLSX.read(readFileSync(path), { bookFiles: true });
    const entry = input.files![part];
    entry.content = new TextEncoder().encode(mutate(new TextDecoder().decode(entry.content)));
    return fromSheetJSWithRules(input);
  };
  const part = 'xl/worksheets/sheet1.xml';
  for (const [from, to] of [
    ['overdue', 'over*due'],
    ['SEARCH("overdue",I2)', 'SEARCH("overdue",I3)'],
    ['SEARCH("overdue",I2)', 'SEARCH("unexpected",I2)'],
    ['<formula>1</formula>', '<formula>$J$1:$J$2</formula>'],
    ['<formula>3</formula>', '<formula>0.123456789012345678</formula>'],
    ['IF(ISTEXT(B2)', 'IF(ISTEXT(B3)'],
  ]) {
    const { report } = edit(part, (xml) => xml.replaceAll(from, to));
    expect(report.issues, from).toContainEqual(
      expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 2 }),
    );
  }
  for (const [type, operator, expression, expected] of [
    ['notContainsText', 'notContains', 'ISERROR(SEARCH("overdue",I2))', 'notContains'],
    ['beginsWith', 'beginsWith', 'LEFT(I2,LEN("overdue"))="overdue"', 'startsWith'],
    ['endsWith', 'endsWith', 'RIGHT(I2,LEN("overdue"))="overdue"', 'endsWith'],
  ]) {
    const { file } = edit(part, (xml) =>
      xml
        .replace('type="containsText"', `type="${type}"`)
        .replace('operator="containsText"', `operator="${operator}"`)
        .replace('NOT(ISERROR(SEARCH("overdue",I2)))', expression),
    );
    expect(file.schemaVersion === 5 && file.sheets[0].conditionalFormats.at(-1)?.condition).toEqual(
      { kind: 'text', caseSensitive: false, operator: expected, value: 'overdue' },
    );
  }
  const ordinary = edit(part, (xml) => xml).file;
  if (ordinary.schemaVersion !== 5) throw new Error('Expected conditional formatting');
  const text = ordinary.sheets[0].conditionalFormats[2].condition;
  if (text.kind !== 'text') throw new Error('Expected text conditioning');
  text.value = '&'.repeat(255);
  const output = writeXlsx(ordinary, XLSX);
  const restored = fromSheetJSWithRules(XLSX.read(output.bytes, { bookFiles: true })).file;
  expect(
    restored.schemaVersion === 5 && restored.sheets[0].conditionalFormats[2].condition,
  ).toEqual(text);
  for (const value of ['&'.repeat(256), '_x0041_', '\ud800', '\u0001']) {
    text.value = value;
    expect(writeXlsx(ordinary, XLSX).report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_CONDITIONAL_NOT_EXPORTED', count: 1 }),
    );
  }
  const empty = edit('xl/styles.xml', (xml) => xml.replace(/<dxf>.*?<\/dxf>/, '<dxf/>'));
  expect(empty.file.schemaVersion).toBe(3);
  expect(empty.report.issues).toContainEqual(
    expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 9 }),
  );
});

it('round-trips formula conditional formatting with Excel precedence, truth tests and priorities', async () => {
  for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
    const path = `benchmarks/xlsx-conditional-formula-reader-2026-12-03/${fixture}`;
    const input = XLSX.read(readFileSync(path), { bookFiles: true, cellFormula: true });
    const { file, report } = fromSheetJSWithRules(input);
    if (file.schemaVersion !== 5) throw new Error('Expected formula conditional formats');
    const { conditionalFormats: entries } = file.sheets[0];
    expect(entries).toHaveLength(5);
    expect(report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ code: 'XLSX_FORMULA_CONDITIONAL_IMPORTED', count: 5 }),
        expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 3 }),
      ]),
    );
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      const bold = { bold: true };
      const italic = { italic: true };
      const top = {
        bold: true,
        color: '#123abc',
        ...(fixture === 'calc-saved.xlsx' ? italic : {}),
      };
      expect(await sheet.getConditionalStyles('B2:E4')).toEqual([
        top,
        bold,
        {},
        bold,
        italic,
        {},
        italic,
        {},
        italic,
        bold,
        italic,
        bold,
      ]);
      await sheet.range('A3').setValues([[4]]);
      expect(await sheet.getConditionalStyles('B3')).toEqual([top]);
      const spy = vi.fn(XLSX.write);
      expect(() => writeXlsx(file, { ...XLSX, write: spy }, { unsupported: 'strict' })).toThrow(
        'Strict compatibility check failed',
      );
      expect(spy).not.toHaveBeenCalled();
      const output = writeXlsx(file, XLSX);
      expect(output.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_FORMULA_CONDITIONAL_EXPORTED', count: 5 }),
      );
      const restored = fromSheetJSWithRules(XLSX.read(output.bytes, { bookFiles: true })).file;
      const withoutIds = (rules: typeof entries) => rules.map(({ id: _id, ...data }) => data);
      expect(
        restored.schemaVersion === 5 && withoutIds(restored.sheets[0].conditionalFormats),
      ).toEqual(withoutIds(entries));
    } finally {
      await book.deleteStorage();
    }
  }
});

it('omits unbounded formula conditions and includes the last shifted dependency in worksheet bounds', () => {
  const path = 'benchmarks/xlsx-conditional-formula-reader-2026-12-03/source.xlsx';
  const read = (expression: string) => {
    const input: SheetJSWorkbook = XLSX.read(readFileSync(path), { bookFiles: true });
    const part = input.files!['xl/worksheets/sheet1.xml'];
    part.content = new TextEncoder().encode(
      new TextDecoder()
        .decode(part.content)
        .replace('B2&gt;0</formula>', `${expression}</formula>`),
    );
    return fromSheetJSWithRules(input);
  };
  for (const expression of [
    'SUM(A1:A257)&gt;0',
    'B2&gt;1E-999',
    'B2&gt;1.123456789012345',
    'IF(B2&gt;0,1,TRUE())',
    'SUM(A1:$A$4)&gt;0',
    'A99999&gt;0',
    'B2&gt;<n>0</n>',
    'INDIRECT("B2")&gt;0',
    'ISNUMBER(A99999)',
    'ISNUMBER(Other!A1)',
    'ISNUMBER(A1:A2)',
  ]) {
    const { report } = read(expression);
    expect(report.issues, expression).toContainEqual(
      expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 4 }),
    );
  }
  const { file } = read('$F300&gt;0');
  if (file.schemaVersion !== 5) throw new Error('Expected formula conditional formats');
  expect(file.sheets[0].rows.nextId).toBe(302);
  const rule = file.sheets[0].conditionalFormats[0].condition;
  if (rule.kind !== 'formula') throw new Error('Expected formula condition');
  for (const expression of ['A2-1', 'Other!A1>0', 'SUM(A1:A257)>0', '$F600>0']) {
    rule.expression = expression;
    expect(writeXlsx(file, XLSX).report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_CONDITIONAL_NOT_EXPORTED', count: 1 }),
    );
  }
});

it('bounds aggregate conditional formula text before building a native snapshot', () => {
  const path = 'benchmarks/xlsx-conditional-formula-reader-2026-12-03/source.xlsx';
  const input: SheetJSWorkbook = XLSX.read(readFileSync(path), { bookFiles: true });
  const part = input.files!['xl/worksheets/sheet1.xml'];
  const expression = `AND(${Array(15)
    .fill(`B2="${'x'.repeat(240)}"`)
    .join(',')})`;
  const definitions = Array.from(
    { length: 300 },
    (_, index) =>
      `<cfRule type="expression" dxfId="0" priority="${300 - index}"><formula>${expression}</formula></cfRule>`,
  ).join('');
  const xml = new TextDecoder().decode(part.content);
  part.content = new TextEncoder().encode(
    xml
      .replace(/<conditionalFormatting.*?<\/conditionalFormatting>/g, '')
      .replace(
        '</sheetData>',
        `</sheetData><conditionalFormatting sqref="B2">${definitions}</conditionalFormatting>`,
      ),
  );
  const { file, report } = fromSheetJSWithRules(input);
  if (file.schemaVersion !== 5) throw new Error('Expected retained formula conditions');
  const rules = file.sheets[0].conditionalFormats;
  const first = rules[0].condition;
  if (first.kind !== 'formula') throw new Error('Expected formula condition');
  const max = Math.floor(1_000_000 / first.expression.length);
  expect(rules).toHaveLength(max);
  expect(rules.at(-1)?.id).toBe(`xlsx-${max}`);
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 300 - max }),
  );
});

it('discloses ambiguous, unsupported and unverified XLSX conditional rules', () => {
  const load = (): SheetJSWorkbook =>
    XLSX.read(readFileSync('benchmarks/xlsx-conditional-reader-2026-12-03/source.xlsx'), {
      bookFiles: true,
      sheetStubs: true,
      cellFormula: true,
    });
  const worksheet = 'xl/worksheets/sheet1.xml';
  const edit = (part: string, mutate: (xml: string) => string) => {
    const input = load();
    const entry = input.files?.[part];
    if (!entry?.content) throw new Error(`Missing test part ${part}`);
    entry.content = new TextEncoder().encode(mutate(new TextDecoder().decode(entry.content)));
    return input;
  };
  const check = (input: SheetJSWorkbook, retained: number, dropped: number) => {
    const { file, report } = fromSheetJSWithRules(input);
    const rules = file.schemaVersion === 5 ? file.sheets[0].conditionalFormats : [];
    expect(rules).toHaveLength(retained);
    expect(
      report.issues
        .filter(({ code }) => code === 'CONDITIONAL_FORMATTING_UNSUPPORTED')
        .reduce((count, issue) => count + issue.count!, 0),
    ).toBe(dropped);
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({
        code: 'UNSUPPORTED_FEATURE',
        details: expect.objectContaining({
          issues: expect.arrayContaining([
            expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED' }),
          ]),
        }),
      }),
    );
  };
  check(
    edit(worksheet, (xml) => xml.replace('priority="2"', 'priority="1"')),
    0,
    2,
  );
  const separateGuard = fromSheetJSWithRules(
    edit(worksheet, (xml) => xml.replace('IF(ISNUMBER(A2),AND(A2', 'IF(ISNUMBER(B2),AND(A2')),
  );
  expect(
    separateGuard.file.schemaVersion === 5 &&
      separateGuard.file.sheets[0].conditionalFormats[0].condition,
  ).toMatchObject({ kind: 'formula', expression: expect.stringContaining('IF(ISNUMBER(B2),') });
  const separateLogicalGuard = fromSheetJSWithRules(
    edit(worksheet, (xml) =>
      xml.replace('IF(ISNUMBER(A2),AND(A2', 'IF(AND(ISNUMBER(A2),NOT(ISLOGICAL(B2))),AND(A2'),
    ),
  );
  expect(
    separateLogicalGuard.file.schemaVersion === 5 &&
      separateLogicalGuard.file.sheets[0].conditionalFormats[0].condition,
  ).toMatchObject({ kind: 'formula', expression: expect.stringContaining('NOT(ISLOGICAL(B2))') });
  check(
    edit(worksheet, (xml) => xml.replace('IF(ISNUMBER(A2),AND(A2', 'IF(ISNUMBER(B2+1),AND(A2')),
    1,
    1,
  );
  check(
    edit(worksheet, (xml) => xml.replace('dxfId="0"', 'dxfId="99"')),
    1,
    1,
  );
  check(
    edit(worksheet, (xml) => xml.replace('sqref="A2:B5"', 'sqref="A2:XFD1048576"')),
    1,
    1,
  );
  check(
    edit('xl/styles.xml', (xml) => xml.replace('<b/>', '<b xmlns="urn:unverified"/>')),
    1,
    2,
  );
  check(
    edit('xl/_rels/workbook.xml.rels', (xml) =>
      xml.replace('Target="styles.xml"', 'Target="styles.xml" TargetMode="External"'),
    ),
    0,
    3,
  );
  check(
    edit('[Content_Types].xml', (xml) =>
      xml.replace('spreadsheetml.styles+xml', 'spreadsheetml.unsupported+xml'),
    ),
    0,
    3,
  );
  const reordered = edit(worksheet, (xml) => xml.replace('priority="1"', 'priority="4"'));
  const { file, report } = fromSheetJSWithRules(reordered);
  expect(file.schemaVersion === 5 && file.sheets[0].conditionalFormats.map(({ id }) => id)).toEqual(
    ['xlsx-2', 'xlsx-4'],
  );
  expect(report.issues.some(({ code }) => code === 'CONDITIONAL_FORMATTING_UNSUPPORTED')).toBe(
    false,
  );
  check(
    edit(worksheet, (xml) => xml.replace('A2&lt;0,FALSE()', 'A2&lt;1E-999,FALSE()')),
    1,
    1,
  );
  const extended = edit(worksheet, (xml) => xml.replaceAll('sqref="A2:B5"', 'sqref="A2:B105"'));
  expect(fromSheetJSWithRules(extended).file.sheets[0].rows.nextId).toBe(105);
  const unexpectedOperand = edit(worksheet, (xml) =>
    xml.replace('</dataValidation>', '<formula2>1</formula2></dataValidation>'),
  );
  const withOmittedValidation = fromSheetJSWithRules(unexpectedOperand);
  expect(
    withOmittedValidation.file.schemaVersion === 5 &&
      withOmittedValidation.file.sheets[0].validation,
  ).toEqual([]);
  expect(withOmittedValidation.report.issues).toContainEqual(
    expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', action: 'dropped', count: 1 }),
  );
});

it.each([
  ['1900', 45351, 2958466],
  ['1904', 43889, 2957004],
] as const)(
  'round-trips verified XLSX date bounds in the %s date system',
  async (system, first, limit) => {
    const read = (writer: 'source' | 'calc'): SheetJSWorkbook =>
      XLSX.read(
        readFileSync(`benchmarks/xlsx-date-validation-reader-2026-12-03/${writer}-${system}.xlsx`),
        {
          bookFiles: true,
          sheetStubs: true,
          cellFormula: true,
        },
      );
    for (const writer of ['source', 'calc'] as const) {
      const { file, report } = fromSheetJSWithRules(read(writer));
      if (file.schemaVersion !== 4) throw new Error('Expected date validation');
      expect(file.dateSystem).toBe(system);
      expect(file.sheets[0].rows.nextId).toBe(101);
      expect(file.sheets[0].validation.map(({ rule }) => rule)).toEqual([
        {
          kind: 'date',
          operator: 'between',
          first,
          second: first + 1.75,
          policy: 'reject',
          allowBlank: false,
        },
        { kind: 'date', operator: 'gte', first, policy: 'warn', allowBlank: true },
        { kind: 'date', operator: 'gt', first, policy: 'reject', allowBlank: false },
      ]);
      expect(report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_DATE_VALIDATION_IMPORTED', count: 3 }),
      );
      expect(report.issues.some(({ code }) => code === 'DATA_VALIDATION_UNSUPPORTED')).toBe(false);

      const book = await createWorkbook();
      try {
        await book.importJSON(file);
        const [sheet] = book.getSheets();
        expect(await sheet.range('A2').getValues()).toEqual([[first + 0.5]]);
        await expect(sheet.range('A2').setValues([[first + 1.8]])).rejects.toMatchObject({
          code: 'VALIDATION_REJECTED',
        });
        await expect(sheet.range('B101').setValues([[first - 1]])).rejects.toMatchObject({
          code: 'VALIDATION_WARNING',
        });
        await sheet.range('A2').setValues([[first + 1.75]]);
        const moved = await book.toNativeJSON();
        expect(moved.dateSystem).toBe(system);
        const exported = writeXlsx(moved, XLSX);
        expect(exported.report.issues).toContainEqual(
          expect.objectContaining({ code: 'XLSX_DATE_VALIDATION_EXPORTED', count: 3 }),
        );
        const exportedWorkbook = XLSX.read(exported.bytes, { bookFiles: true });
        const reimported = fromSheetJSWithRules(exportedWorkbook).file;
        expect(reimported.dateSystem).toBe(system);
        expect(reimported.schemaVersion === 4 && reimported.sheets[0].validation).toEqual(
          file.sheets[0].validation,
        );
        if (moved.schemaVersion !== 4) throw new Error('Expected native date rules');
        const unsupported = structuredClone(moved);
        const rule = unsupported.sheets[0].validation[0].rule;
        if (rule.kind !== 'date') throw new Error('Expected a date range');
        rule.second = limit;
        expect(writeXlsx(unsupported, XLSX).report.issues).toContainEqual(
          expect.objectContaining({ code: 'XLSX_VALIDATION_NOT_EXPORTED', count: 1 }),
        );
      } finally {
        await book.deleteStorage();
      }
    }

    const mismatched = read('source');
    mismatched.Workbook.WBProps.date1904 = system !== '1904';
    const rejected = fromSheetJSWithRules(mismatched);
    expect(rejected.file.schemaVersion).toBe(3);
    expect(rejected.report.issues).toContainEqual(
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 3 }),
    );
    const bad = read('source');
    const xml = bad.files!['xl/worksheets/sheet1.xml'];
    xml.content = new TextEncoder().encode(
      new TextDecoder()
        .decode(xml.content)
        .replace('DATE(2024,2,29)', 'DATE(2024,2,30)')
        .replace(`<formula2>${first + 1.75}</formula2>`, `<formula2>${limit}</formula2>`),
    );
    const remaining = fromSheetJSWithRules(bad);
    expect(remaining.file.schemaVersion === 4 && remaining.file.sheets[0].validation).toHaveLength(
      1,
    );
    expect(remaining.report.issues).toContainEqual(
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 2 }),
    );
  },
);

it.each([true, false])(
  'snapshots verified typed lists with cellFormula %s',
  async (cellFormula) => {
    for (const fileName of ['source.xlsx', 'calc-saved.xlsx']) {
      const parsed = XLSX.read(
        readFileSync(`benchmarks/xlsx-list-validation-reader-2026-12-03/${fileName}`),
        {
          bookFiles: true,
          cellFormula,
        },
      );
      const { file, report } = fromSheetJSWithRules(parsed);
      if (file.schemaVersion !== 4) throw new Error('Expected list metadata');
      expect(file.sheets[0].rows.nextId).toBe(101);
      expect(file.sheets[0].validation.map(({ rule }) => rule)).toEqual([
        {
          kind: 'list',
          values: ['Open', 'R&D', 'He said "Go"', 'Grün'],
          allowBlank: false,
          policy: 'reject',
        },
        {
          kind: 'list',
          values: ['007', 7, true, 'Closed'],
          allowBlank: false,
          policy: 'reject',
        },
        { kind: 'list', values: ['Approve', 'Review'], allowBlank: true, policy: 'warn' },
      ]);
      expect(report.issues.filter(({ feature }) => feature === 'data-validation')).toEqual([
        expect.objectContaining({
          code: 'XLSX_INLINE_LIST_VALIDATION_IMPORTED',
          action: 'approximated',
          count: 2,
        }),
        expect.objectContaining({
          code: 'XLSX_RANGE_LIST_VALIDATION_IMPORTED',
          action: 'approximated',
          count: 1,
        }),
        expect.objectContaining({
          code: 'DATA_VALIDATION_UNSUPPORTED',
          action: 'dropped',
          count: 1,
        }),
      ]);
      expect(() => fromSheetJSWithRules(parsed, { unsupported: 'strict' })).toThrow(
        expect.objectContaining({
          code: 'UNSUPPORTED_FEATURE',
          details: expect.objectContaining({
            issues: expect.arrayContaining([
              expect.objectContaining({ code: 'XLSX_INLINE_LIST_VALIDATION_IMPORTED' }),
            ]),
          }),
        }),
      );
      const book = await createWorkbook();
      try {
        await book.importJSON(file);
        const [sheet] = book.getSheets();
        await expect(sheet.range('A2').setValues([['open']])).rejects.toMatchObject({
          code: 'VALIDATION_REJECTED',
        });
        await expect(sheet.range('C101').setValues([['Unknown']])).rejects.toMatchObject({
          code: 'VALIDATION_WARNING',
        });
        expect(await sheet.range('B4').getFormulas()).toEqual([
          [cellFormula && fileName === 'calc-saved.xlsx' ? 'TRUE()' : null],
        ]);
        if (cellFormula && fileName === 'calc-saved.xlsx') {
          const exported = writeXlsx(file, XLSX);
          const readback = XLSX.read(exported.bytes, { bookFiles: true, cellFormula: true });
          expect(readback.Sheets.Choices.B4).toMatchObject({ f: 'TRUE()', v: undefined });
          const restored = fromSheetJSWithRules(readback).file;
          expect(
            restored.schemaVersion === 4 && restored.sheets[0].validation[1].rule,
          ).toMatchObject({
            kind: 'list',
            values: ['007', 7, true, 'Closed'],
          });
        }
        await expect(sheet.range('B2').setValues([['7']])).rejects.toMatchObject({
          code: 'VALIDATION_REJECTED',
        });
        await sheet.range('B2').setValues([[7]]);
        await sheet.range('F2').setValues([['Changed']]);
        expect((await sheet.getValidationRules())[1].rule).toMatchObject({
          values: ['007', 7, true, 'Closed'],
        });
      } finally {
        await book.deleteStorage();
      }
    }
  },
);

it.each(['source', 'calc-saved'])(
  'imports scoped named validation lists from %s',
  async (fixture) => {
    const parsed: SheetJSWorkbook = XLSX.read(
      readFileSync(`benchmarks/xlsx-named-list-validation-2026-12-05/${fixture}.xlsx`),
      { bookFiles: true, cellFormula: true },
    );
    const expected = [
      [
        { kind: 'list', values: ['007', 7, true], allowBlank: false, policy: 'reject' },
        { kind: 'list', values: ['Only'], allowBlank: true, policy: 'warn' },
        { kind: 'list', values: ['007', 7, true], allowBlank: false, policy: 'reject' },
      ],
      [{ kind: 'list', values: ['Return', 'Exchange'], allowBlank: false, policy: 'reject' }],
      [],
    ];
    for (const convert of [fromSheetJSWithRules, fromSheetJSWithValidation]) {
      const { file, report } = convert(parsed);
      if (file.schemaVersion === 3) throw new Error('Expected list validation');
      expect(file.sheets.map(({ validation }) => validation.map(({ rule }) => rule))).toEqual(
        expected,
      );
      expect(report.issues.filter(({ code }) => code === 'DATA_VALIDATION_UNSUPPORTED')).toEqual([
        expect.objectContaining({ count: 3 }),
        expect.objectContaining({ count: 1 }),
      ]);
      expect(() => convert(parsed, { unsupported: 'strict' })).toThrow(
        expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
      );
    }
    const { file } = fromSheetJSWithRules(parsed);
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [orders, returns, source] = book.getSheets();
      await expect(returns.range('A2').setValues([[7]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await orders.range('A2').setValues([[7]]);
      await source.range('A2').setValues([[8]]);
      expect((await orders.getValidationRules())[0].rule).toEqual(expected[0][0]);
      const readback = fromSheetJSWithRules(
        XLSX.read(writeXlsx(await book.toNativeJSON(), XLSX).bytes, {
          bookFiles: true,
          cellFormula: true,
        }),
      ).file;
      if (readback.schemaVersion === 3) throw new Error('Expected reimported list validation');
      expect(
        readback.sheets.slice(0, 2).map(({ validation }) => validation.map(({ rule }) => rule)),
      ).toEqual(expected.slice(0, 2));
    } finally {
      await book.deleteStorage();
    }
  },
);

it('requires corroborated name scope and keeps ambiguous local list names from falling back', () => {
  const bytes = readFileSync('benchmarks/xlsx-named-list-validation-2026-12-05/source.xlsx');
  const read = () => {
    const workbook = XLSX.read(bytes, { bookFiles: true });
    return { workbook: workbook as SheetJSWorkbook, properties: workbook.Workbook! };
  };
  const altered = read();
  altered.properties.Names!.find(({ Name }) => Name === 'SingleChoice')!.Ref =
    "'Lookup''s Data'!$B$1";
  const missingLocal = read();
  missingLocal.properties.Names = missingLocal.properties.Names!.filter(
    ({ Sheet }) => Sheet == null,
  );
  for (const { workbook: parsed } of [altered, missingLocal]) {
    const { report } = fromSheetJSWithRules(parsed);
    expect(report.issues.some(({ code }) => code === 'XLSX_RANGE_LIST_VALIDATION_IMPORTED')).toBe(
      false,
    );
  }
  const duplicate = read();
  const part = duplicate.workbook.files!['xl/workbook.xml'];
  const raw = new TextDecoder().decode(part.content);
  const local = raw.match(
    /<definedName name="OrderChoices" localSheetId="1">[^<]+<\/definedName>/,
  )![0];
  part.content = new TextEncoder().encode(raw.replace(local, local + local));
  const names = duplicate.properties.Names!;
  const index = names.findIndex(({ Name, Sheet }) => Name === 'OrderChoices' && Sheet === 1);
  names.splice(index, 0, { ...names[index] });
  const { file } = fromSheetJSWithRules(duplicate.workbook);
  if (file.schemaVersion === 3) throw new Error('Expected unaffected global lists');
  expect(file.sheets[0].validation).toHaveLength(3);
  expect(file.sheets[1].validation).toEqual([]);
});

it('omits list rules when raw Boolean formulas and parsed values disagree', () => {
  const fixture = readFileSync('benchmarks/xlsx-list-validation-reader-2026-12-03/calc-saved.xlsx');
  for (const address of ['F4', 'B4']) {
    const read = (): SheetJSWorkbook => XLSX.read(fixture, { bookFiles: true, cellFormula: true });
    const disagree = read();
    disagree.Sheets.Choices[address].v = false;
    const rewritten = read();
    rewritten.Sheets.Choices[address].f = '1=1';
    const shared = read();
    const worksheet = shared.files!['xl/worksheets/sheet1.xml'];
    const raw = new TextDecoder().decode(worksheet.content);
    const cell = new RegExp(`(<c r="${address}"[^>]*>)<f aca="false">TRUE\\(\\)</f>`);
    expect(raw).toMatch(cell);
    worksheet.content = new TextEncoder().encode(
      raw.replace(cell, '$1<f t="shared" si="0">TRUE()</f>'),
    );
    for (const candidate of [disagree, rewritten, shared]) {
      const { file, report } = fromSheetJSWithRules(candidate);
      expect(file.schemaVersion === 4 && file.sheets[0].validation).toHaveLength(2);
      expect(report.issues).toContainEqual(
        expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 2 }),
      );
    }
  }
});

it('distinguishes a verified FALSE() from an unverified list value', () => {
  const source: SheetJSWorkbook = XLSX.read(
    readFileSync('benchmarks/xlsx-list-validation-reader-2026-12-03/calc-saved.xlsx'),
    { bookFiles: true, cellFormula: true },
  );
  const worksheet = source.files!['xl/worksheets/sheet1.xml'];
  const raw = new TextDecoder().decode(worksheet.content);
  const boolean = /(<c r="[BF]4"[^>]*>)<f aca="false">TRUE\(\)<\/f><v>1<\/v>/g;
  expect([...raw.matchAll(boolean)]).toHaveLength(2);
  worksheet.content = new TextEncoder().encode(
    raw.replace(boolean, '$1<f aca="false">FALSE()</f><v>0</v>'),
  );
  for (const ref of ['F4', 'B4']) {
    const cell = source.Sheets.Choices[ref];
    cell.f = 'FALSE()';
    cell.v = false;
  }
  const { file } = fromSheetJSWithRules(source);
  expect(file.schemaVersion === 4 && file.sheets[0].validation[1].rule).toMatchObject({
    kind: 'list',
    values: ['007', 7, false, 'Closed'],
  });
});

it('writes inline and typed range lists and reports membership differences', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Data' }, { name: 'OpenSheet Lists' }] });
  try {
    const [sheet, original] = book.getSheets();
    await original.range('A1').setValues([['User data']]);
    await sheet.range('B2').setFormulas([["'OpenSheet Lists 2'!A1"]]);
    const lists = [
      ['R&D', 'He said "Go"', 'Grün', '✅'],
      ['&'.repeat(255)],
      ['a,b'],
      ['&'.repeat(256)],
      ['_x0041_'],
      [' '],
      [true, 7],
    ];
    await sheet.setValidationRules(
      lists.map((values, index) => ({
        id: `list-${index}`,
        range: sheet.range(`A${index + 1}`).bounds,
        rule: { kind: 'list', values, allowBlank: true, policy: 'warn' },
      })),
    );
    const file = await book.toNativeJSON();
    const output = writeXlsx(file, XLSX);
    expect(output.report.issues.filter(({ feature }) => feature === 'data-validation')).toEqual([
      expect.objectContaining({
        code: 'XLSX_LIST_VALIDATION_EXPORTED',
        count: 2,
        action: 'approximated',
      }),
      expect.objectContaining({
        code: 'XLSX_RANGE_LIST_VALIDATION_EXPORTED',
        count: 4,
        action: 'approximated',
      }),
      expect.objectContaining({
        code: 'XLSX_VALIDATION_NOT_EXPORTED',
        count: 1,
        action: 'dropped',
      }),
    ]);
    const xlsx: SheetJSWorkbook = XLSX.read(output.bytes, { bookFiles: true });
    expect(xlsx.SheetNames).toEqual(['Data', 'OpenSheet Lists', 'OpenSheet Lists 3']);
    expect(xlsx.Sheets['OpenSheet Lists'].A1.v).toBe('User data');
    expect(xlsx.Workbook.Sheets.at(-1)?.Hidden).toBe(1);
    const xml = new TextDecoder().decode(xlsx.files!['xl/worksheets/sheet1.xml'].content);
    expect(xml).toContain('<dataValidations count="6">');
    expect(xml).toContain('<formula1>"R&amp;D,He said ""Go"",Grün,✅"</formula1>');
    expect(xml).toContain("<formula1>'OpenSheet Lists 3'!$D$1:$D$2</formula1>");
    const { file: restored } = fromSheetJSWithRules(xlsx);
    expect(
      restored.schemaVersion === 4 && restored.sheets[0].validation.map(({ rule }) => rule),
    ).toEqual(
      lists
        .filter((_, index) => index !== 4)
        .map((values) => ({ kind: 'list', values, allowBlank: true, policy: 'warn' })),
    );
    const second = XLSX.read(writeXlsx(restored, XLSX).bytes, { bookFiles: true });
    expect(second.SheetNames).toEqual(xlsx.SheetNames);
    const compressedWriter = {
      ...XLSX,
      write: (workbook: XLSX.WorkBook, options: XLSX.WritingOptions) =>
        XLSX.write(workbook, { ...options, compression: true }),
    };
    const fallback = writeXlsx(file, compressedWriter);
    expect(XLSX.read(fallback.bytes).SheetNames).toEqual(['Data', 'OpenSheet Lists']);
    expect(fallback.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_VALIDATION_REPACK_SKIPPED', count: 6 }),
    );
    const spy = vi.fn(XLSX.write);
    expect(() => writeXlsx(file, { ...XLSX, write: spy }, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({
        code: 'UNSUPPORTED_FEATURE',
        details: expect.objectContaining({
          issues: expect.arrayContaining([
            expect.objectContaining({ code: 'XLSX_LIST_VALIDATION_EXPORTED' }),
          ]),
        }),
      }),
    );
    expect(spy).not.toHaveBeenCalled();
  } finally {
    await book.deleteStorage();
  }
});

it('recovers corroborated supplementary characters in plain shared strings', () => {
  const book = XLSX.utils.book_new(XLSX.utils.aoa_to_sheet([['😀'], ['&#128512;']]), 'Text');
  const array = new Uint8Array(
    XLSX.write(book, { type: 'array', bookType: 'xlsx', bookSST: true }),
  );
  const archive = XLSX.CFB.read(array, { type: 'array' });
  const index = archive.FullPaths.indexOf('Root Entry/xl/sharedStrings.xml');
  const shared = new TextDecoder().decode(archive.FileIndex[index].content as Uint8Array);
  const xml = shared.replace('😀', '&#x1F600;');
  XLSX.CFB.utils.cfb_add(archive, '/xl/sharedStrings.xml', new TextEncoder().encode(xml));
  const encoded = XLSX.CFB.write(archive, { type: 'array', fileType: 'zip' });
  const source = XLSX.read(encoded, { bookFiles: true });
  expect(source.Sheets.Text.A1.v).toBe('\uf600');
  const converted = fromSheetJS(source);
  const cell = (file: typeof converted.file, col: string) =>
    decodeWorkbookFile(file).sheets[0].cells[col].input;
  expect(cell(converted.file, '0:0')).toEqual({ type: 'string', value: '😀' });
  expect(cell(converted.file, '1:0')).toEqual({ type: 'string', value: '&#128512;' });
  expect(converted.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_ASTRAL_TEXT_RECOVERED', address: 'A1', count: 1 }),
  );
  source.Sheets.Text.A1.v = 'Caller changed the parsed cell';
  const changed = fromSheetJS(source);
  expect(cell(changed.file, '0:0')).toEqual({
    type: 'string',
    value: 'Caller changed the parsed cell',
  });
  expect(changed.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_ASTRAL_TEXT_INSPECTION_INCOMPLETE',
      action: 'approximated',
    }),
  );
});

it('round-trips text-length rules with explicit character and type compatibility reports', async () => {
  for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
    const input = XLSX.read(
      readFileSync(`benchmarks/xlsx-text-length-validation-reader-2026-12-03/${fixture}`),
      {
        bookFiles: true,
        sheetStubs: true,
        cellFormula: true,
      },
    );
    const converted = fromSheetJSWithRules(input);
    if (converted.file.schemaVersion !== 4) throw new Error('Expected text-length rules');
    const [first, second] = converted.file.sheets[0].validation;
    expect(converted.file.sheets[0].validation).toHaveLength(2);
    expect(converted.file.sheets[0].rows.nextId).toBe(103);
    expect(first.rule).toEqual({
      kind: 'textLength',
      operator: 'between',
      first: 1,
      second: 2,
      allowBlank: true,
      policy: 'reject',
    });
    expect(second.rule).toEqual({
      kind: 'textLength',
      operator: 'gte',
      first: 2,
      allowBlank: false,
      policy: 'warn',
    });
    expect(converted.report.issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_TEXT_LENGTH_VALIDATION_IMPORTED',
        count: 2,
        action: 'approximated',
      }),
    );
    expect(converted.report.issues).toContainEqual(
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 3, action: 'dropped' }),
    );
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({
        code: 'UNSUPPORTED_FEATURE',
        details: expect.objectContaining({
          issues: expect.arrayContaining([
            expect.objectContaining({ code: 'XLSX_TEXT_LENGTH_VALIDATION_IMPORTED' }),
          ]),
        }),
      }),
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(converted.file);
      const [sheet] = book.getSheets();
      expect(await sheet.range('A2:A3').getValues()).toEqual([['😀😀'], ['e\u0301']]);
      expect(await sheet.range('C2').getValues()).toEqual([[12]]);
      await sheet.range('A103').setValues([['字😀']]);
      await expect(sheet.range('A103').setValues([['😀😀😀']])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await expect(sheet.range('A103').setValues([[12]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await sheet.range('A103').setValues([[null]]);
      await expect(sheet.range('B4').setValues([[null]])).rejects.toMatchObject({
        code: 'VALIDATION_WARNING',
      });
      const output = writeXlsx(await book.toNativeJSON(), XLSX);
      expect(output.report.issues).toContainEqual(
        expect.objectContaining({
          code: 'XLSX_TEXT_LENGTH_VALIDATION_EXPORTED',
          count: 2,
          action: 'approximated',
        }),
      );
      const xlsx: SheetJSWorkbook = XLSX.read(output.bytes, { bookFiles: true });
      const xml = new TextDecoder().decode(xlsx.files!['xl/worksheets/sheet1.xml'].content);
      expect(xml).toContain(
        'type="textLength" operator="between" allowBlank="1" showErrorMessage="1" errorStyle="stop" sqref="A2:A103"><formula1>1</formula1><formula2>2</formula2>',
      );
      expect(xml).toContain(
        'type="textLength" operator="greaterThanOrEqual" allowBlank="0" showErrorMessage="1" errorStyle="warning" sqref="B2:B5"><formula1>2</formula1>',
      );
      const restored = fromSheetJSWithRules(xlsx).file;
      expect(restored.schemaVersion === 4 && restored.sheets[0].validation).toEqual(
        converted.file.sheets[0].validation,
      );
    } finally {
      await book.deleteStorage();
    }
  }
});

it.each([
  ['openpyxl', '550606db08edfbdb7eec8d501a53d4cfd80ad22f1b920dbfb611863f823fbb5b'],
  ['calc', 'd139e8c88e91aa9fda2ce8efd30540b074b4f26c7354f355cde5d2833e764cf1'],
])(
  'round-trips same-sheet scalar predicates in %s validation and conditional formatting',
  async (reader, sha) => {
    const bytes = readFileSync(`benchmarks/xlsx-predicate-rules.${reader}.xlsx`);
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(sha);
    const source = XLSX.read(bytes, { bookFiles: true, cellFormula: true });
    const imported = fromSheetJSWithRules(source);
    expect(imported.report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ code: 'XLSX_CUSTOM_VALIDATION_IMPORTED', count: 2 }),
        expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 3 }),
        expect.objectContaining({ code: 'XLSX_FORMULA_CONDITIONAL_IMPORTED', count: 1 }),
        expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 1 }),
      ]),
    );
    expect(() => fromSheetJSWithRules(source, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(imported.file);
      const [sheet] = book.getSheets();
      const validation = await sheet.getValidationRules();
      const conditions = await sheet.getConditionalFormats();
      expect(validation.map(({ rule }) => rule.kind === 'formula' && rule.expression)).toEqual([
        'ISNUMBER(A1)',
        'ISTEXT($D$1)',
      ]);
      expect(conditions.map(({ condition }) => condition)).toEqual([
        { kind: 'formula', expression: 'AND(ISNUMBER($A1),ISTEXT(B1))' },
      ]);
      expect(await sheet.getConditionalStyles('B1:B2')).toEqual([{ bold: true }, { bold: true }]);
      await expect(sheet.range('A2').setValues([['7']])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await sheet.range('B2').setValues([[7]]);
      expect(await sheet.getConditionalStyles('B1:B2')).toEqual([{ bold: true }, {}]);
      const exported = writeXlsx(await book.toNativeJSON(), XLSX);
      const workbook: SheetJSWorkbook = XLSX.read(exported.bytes, { bookFiles: true });
      const xml = new TextDecoder().decode(workbook.files!['xl/worksheets/sheet1.xml'].content);
      expect(xml).toContain('<formula1>ISNUMBER(A1)</formula1>');
      expect(xml).toContain('<formula1>ISTEXT($D$1)</formula1>');
      expect(xml).toContain('<formula>AND(ISNUMBER($A1),ISTEXT(B1))</formula>');
      const { file } = fromSheetJSWithRules(workbook);
      if (file.schemaVersion !== 5) throw new Error('Expected validation and conditional rules');
      expect(file.sheets[0].validation).toEqual(validation);
      const withoutIds = (entries: typeof conditions) =>
        entries.map(({ id: _id, ...rule }) => rule);
      expect(withoutIds(file.sheets[0].conditionalFormats)).toEqual(withoutIds(conditions));
    } finally {
      await book.deleteStorage();
    }
  },
);

it.each([
  ['openpyxl', 'a43946831928c52d645f215562d5c63ce1567b5e1f8e17f39b3d74b1a3596d3d'],
  ['calc', '639724faa33b06b18b6541fe0215cc2d31780be9ab63cfabd0cabc69417201f7'],
])('round-trips COUNTBLANK conditional rules from %s', async (reader, hash) => {
  const bytes = readFileSync(`benchmarks/xlsx-countblank-rules.${reader}.xlsx`);
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(hash);
  const source: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true, sheetStubs: true });
  const { file, report } = fromSheetJSWithRules(source);
  expect(report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'XLSX_FORMULA_CONDITIONAL_IMPORTED', count: 2 }),
      expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 2 }),
    ]),
  );
  expect(() => fromSheetJSWithRules(source, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
  if (file.schemaVersion !== 5) throw new Error('Expected conditional formats');
  const conditions = file.sheets[0].conditionalFormats;
  expect(conditions.map(({ condition }) => condition)).toEqual([
    { kind: 'formula', expression: '(COUNTBLANK($A2:$C2)>0)' },
    { kind: 'formula', expression: '(COUNTBLANK($A$8:$B$8)=1)' },
  ]);
  const output = writeXlsx(file, XLSX);
  const exported = XLSX.read(output.bytes, { bookFiles: true, sheetStubs: true });
  expect(exported.Sheets['Completion rules'].B2.f).toBe('""');
  const restored = fromSheetJSWithRules(exported).file;
  if (restored.schemaVersion !== 5) throw new Error('Expected conditional formats');
  const semanticRules = (rules: typeof conditions) => rules.map(({ id: _id, ...rule }) => rule);
  expect(semanticRules(restored.sheets[0].conditionalFormats)).toEqual(semanticRules(conditions));
});

it('keeps the same dependency boundaries for COUNTBLANK conditional formulas', () => {
  const target = { startRow: 0, endRow: 1, startColumn: 3, endColumn: 4 };
  expect(conditionalFormula('COUNTBLANK($A$1:$A$256)>0', 'spreadsheet', target)).toMatchObject({
    rows: 256,
  });
  for (const expression of [
    'COUNTBLANK($A$1:$A$257)>0',
    'COUNTBLANK(A$1:A3)>0',
    'COUNTBLANK(Other!A1)>0',
    'COUNTBLANK(A1+1)>0',
  ]) {
    expect(conditionalFormula(expression, 'spreadsheet', target)).toBeUndefined();
  }
});

it.each([
  ['openpyxl', '2ef9c250d267e4137863da9b56299e0f2587b1ef475558d4b631757092afc833'],
  ['calc', '6370f659767d3acb244dbf89cca0fdec3f4c33136515eb02ac74de8f08563774'],
])('round-trips XOR and IFNA conditional rules from %s', async (reader, hash) => {
  const bytes = readFileSync(`benchmarks/xlsx-logical-rules.${reader}.xlsx`);
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(hash);
  const source: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  const { file, report } = fromSheetJSWithRules(source);
  expect(report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'XLSX_FORMULA_CONDITIONAL_IMPORTED', count: 2 }),
      expect.objectContaining({ code: 'CONDITIONAL_FORMATTING_UNSUPPORTED', count: 1 }),
    ]),
  );
  expect(() => fromSheetJSWithRules(source, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    const conditions = await sheet.getConditionalFormats();
    expect(conditions.map(({ condition }) => condition)).toEqual([
      { kind: 'formula', expression: 'XOR(ISNUMBER($A1),ISNUMBER($B1))' },
      { kind: 'formula', expression: 'IFNA(($D1>0),TRUE())' },
    ]);
    expect(await sheet.getConditionalStyles('C1:C2')).toEqual([{ bold: true }, {}]);
    expect(await sheet.getConditionalStyles('E1:E2')).toEqual([{ bold: true }, {}]);
    await sheet.range('B1:B2').setValues([[9], ['text']]);
    await sheet.range('D1:D2').setValues([[-3], [3]]);
    expect(await sheet.getConditionalStyles('C1:C2')).toEqual([{}, { bold: true }]);
    expect(await sheet.getConditionalStyles('E1:E2')).toEqual([{}, { bold: true }]);
    const exported = writeXlsx(await book.toNativeJSON(), XLSX);
    const workbook: SheetJSWorkbook = XLSX.read(exported.bytes, { bookFiles: true });
    const xml = new TextDecoder().decode(workbook.files!['xl/worksheets/sheet1.xml'].content);
    expect(xml).toContain('<formula>_xlfn.XOR(ISNUMBER($A1),ISNUMBER($B1))</formula>');
    expect(xml).toContain('<formula>_xlfn.IFNA(($D1&gt;0),TRUE())</formula>');
    const restored = fromSheetJSWithRules(workbook).file;
    if (restored.schemaVersion !== 5) throw new Error('Expected conditional formatting');
    expect(restored.sheets[0].conditionalFormats.map(({ condition }) => condition)).toEqual(
      conditions.map(({ condition }) => condition),
    );
  } finally {
    await book.deleteStorage();
  }
});

it.each(['source', 'calc-saved'])(
  'round-trips logical validation predicates from %s',
  async (fixture) => {
    const parsed = XLSX.read(
      readFileSync(`benchmarks/xlsx-logical-validation-2026-12-05/${fixture}.xlsx`),
      { bookFiles: true, cellFormula: true },
    );
    const { file, report } = fromSheetJSWithRules(parsed);
    if (file.schemaVersion !== 4) throw new Error('Expected logical validation');
    const expressions = [
      'AND(ISNUMBER(A2),NOT(ISLOGICAL(A2)),A2>=-2,A2<=9)',
      'OR(ISBLANK(B2),ISTEXT(B2))',
      'NOT(ISNUMBER($H$2))',
      'AND(ISNUMBER($A2),$A2>=0)',
      'AND(ISNUMBER($A2),$A2>=0)',
      ...(fixture === 'calc-saved' ? ['AND(ISNUMBER(A2),A2>0.123456789012346)'] : []),
    ];
    expect(
      file.sheets[0].validation.map(({ rule }) => rule.kind === 'formula' && rule.expression),
    ).toEqual(expressions);
    expect(report.issues).toContainEqual(
      expect.objectContaining({
        code: 'DATA_VALIDATION_UNSUPPORTED',
        count: fixture === 'calc-saved' ? 3 : 4,
      }),
    );
    expect(() => fromSheetJSWithRules(parsed, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      for (const value of [true, '5', 10, -3]) {
        await expect(sheet.range('A2').setValues([[value]])).rejects.toMatchObject({
          code: 'VALIDATION_REJECTED',
        });
      }
      await expect(sheet.range('A2').setValues([[-2]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      expect(await sheet.range('A2').getValues()).toEqual([[2]]);
      await sheet.range('A5').setValues([[-2]]);
      await sheet.range('A2').setValues([[9]]);
      await sheet.range('F2').setValues([['passes at 9']]);
      await expect(sheet.range('B2').setValues([[7]])).rejects.toMatchObject({
        code: 'VALIDATION_WARNING',
      });
      await sheet.range('B2').setValues([['memo']]);
      const readback = fromSheetJSWithRules(
        XLSX.read(writeXlsx(await book.toNativeJSON(), XLSX).bytes, {
          bookFiles: true,
          cellFormula: true,
        }),
      ).file;
      if (readback.schemaVersion !== 4) throw new Error('Expected exported logical validation');
      expect(
        readback.sheets[0].validation.map(({ rule }) => rule.kind === 'formula' && rule.expression),
      ).toEqual(expressions);
    } finally {
      await book.deleteStorage();
    }
  },
);

it.each(['source', 'calc-saved'])(
  'round-trips whole-number validation from %s',
  async (fixture) => {
    const parsed = XLSX.read(
      readFileSync(`benchmarks/xlsx-whole-validation-2026-12-05/${fixture}.xlsx`),
      { bookFiles: true, cellFormula: true },
    );
    const { file, report } = fromSheetJSWithRules(parsed);
    if (file.schemaVersion !== 4) throw new Error('Expected integer validation');
    expect(file.sheets[0].validation).toHaveLength(9);
    expect(report.issues.filter(({ feature }) => feature === 'data-validation')).toEqual([
      expect.objectContaining({ code: 'XLSX_WHOLE_VALIDATION_IMPORTED', count: 8 }),
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 5 }),
    ]);
    expect(() => fromSheetJSWithRules(parsed, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      for (const value of [true, '2', -2.5, 4.5, 10, null]) {
        await expect(sheet.range('A2').setValues([[value]])).rejects.toMatchObject({
          code: 'VALIDATION_REJECTED',
        });
      }
      expect(await sheet.range('A2').getValues()).toEqual([[-2]]);
      await sheet.range('A2').setValues([[9]]);
      await expect(sheet.range('J13').setValues([[1.25]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await sheet.range('J13').setValues([[-2]]);
      await expect(sheet.range('C3').setValues([[3.5]])).rejects.toMatchObject({
        code: 'VALIDATION_WARNING',
      });
      expect(await sheet.range('C3').getValues()).toEqual([[2.5]]);
      await sheet.range('C3').setValues([[null]]);
      const current = await book.toNativeJSON();
      expect(() => writeXlsx(current, XLSX, { unsupported: 'strict' })).toThrow(
        'Strict compatibility check failed',
      );
      if (current.schemaVersion !== 4) throw new Error('Expected current integer validation');
      const unrelated = structuredClone(current);
      const offTarget = unrelated.sheets[0].validation[0].rule;
      if (offTarget.kind !== 'formula') throw new Error('Expected integer predicate');
      offTarget.expression = offTarget.expression.replace('INT(A2)', 'INT(A3)');
      expect(writeXlsx(unrelated, XLSX).report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_VALIDATION_NOT_EXPORTED', count: 1 }),
      );
      const exportWorkbook = async () => {
        const output = writeXlsx(await book.toNativeJSON(), XLSX);
        expect(output.report.issues).toContainEqual(
          expect.objectContaining({ code: 'XLSX_WHOLE_VALIDATION_EXPORTED', count: 9 }),
        );
        const parsed: SheetJSWorkbook = XLSX.read(output.bytes, {
          bookFiles: true,
          cellFormula: true,
        });
        const xml = new TextDecoder().decode(parsed.files!['xl/worksheets/sheet1.xml'].content);
        expect(xml.match(/<dataValidation type="whole"/g)).toHaveLength(9);
        const restored = fromSheetJSWithRules(parsed).file;
        if (restored.schemaVersion !== 4) throw new Error('Expected exported integer validation');
        return restored.sheets[0].validation;
      };
      expect((await exportWorkbook()).map(({ rule, range }) => ({ rule, range }))).toEqual(
        file.sheets[0].validation.map(({ rule, range }) => ({ rule, range })),
      );
      await sheet.insertRows(0);
      const shifted = await exportWorkbook();
      expect(shifted[0].rule).toMatchObject({
        kind: 'formula',
        expression: 'AND(ISNUMBER(A3),NOT(ISLOGICAL(A3)),A3=INT(A3),AND(A3>=-2,A3<=9))',
      });
      expect(shifted[1].range).toMatchObject({ startRow: 12, startColumn: 9 });
    } finally {
      await book.deleteStorage();
    }
  },
);

it.each(['source', 'calc-saved'])('round-trips time validation from %s', async (fixture) => {
  const parsed = XLSX.read(
    readFileSync(`benchmarks/xlsx-time-validation-2026-12-05/${fixture}.xlsx`),
    { bookFiles: true, cellFormula: true },
  );
  const { file, report } = fromSheetJSWithRules(parsed);
  if (file.schemaVersion !== 4) throw new Error('Expected time validation');
  expect(file.dateSystem).toBe('1904');
  expect(file.sheets[0].validation).toHaveLength(9);
  expect(file.sheets[0].validation[0].rule).toEqual({
    kind: 'formula',
    expression:
      'AND(ISNUMBER(A2),NOT(ISLOGICAL(A2)),A2>=0,A2<1,AND(A2>=TIME(8,0,0),A2<=TIME(17,0,0)))',
    allowBlank: false,
    policy: 'reject',
  });
  expect(report.issues.filter(({ feature }) => feature === 'data-validation')).toEqual([
    expect.objectContaining({ code: 'XLSX_TIME_VALIDATION_IMPORTED', count: 8 }),
    expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 6 }),
  ]);
  expect(() => fromSheetJSWithRules(parsed, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    for (const value of ['12:00', true, 8 / 24 - 1e-15, 17 / 24 + 1e-15]) {
      await expect(sheet.range('A2').setValues([[value]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
    }
    await sheet.range('A2').setValues([[8 / 24]]);
    await sheet.range('J13').setValues([[17 / 24]]);
    for (const [cell, value] of [
      ['F2', -0.125],
      ['H2', 1],
      ['H2', 1.25],
    ] as const)
      await expect(sheet.range(cell).setValues([[value]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
    expect(await sheet.range('C3').getValues()).toEqual([[1.25]]);
    await expect(sheet.range('C3').setValues([[0.75]])).rejects.toMatchObject({
      code: 'VALIDATION_WARNING',
    });
    await sheet.range('C4').setValues([[0.5]]);
    const snapshot = await book.toNativeJSON();
    expect(() => writeXlsx(snapshot, XLSX, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const exported = writeXlsx(snapshot, XLSX);
    expect(exported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_TIME_VALIDATION_EXPORTED', count: 9 }),
    );
    const readback: SheetJSWorkbook = XLSX.read(exported.bytes, {
      bookFiles: true,
      cellFormula: true,
    });
    const xml = new TextDecoder().decode(readback.files!['xl/worksheets/sheet1.xml'].content);
    expect(xml.match(/<dataValidation type="time"/g)).toHaveLength(9);
    expect(xml).toContain('<formula1>TIME(8,0,0)</formula1><formula2>TIME(17,0,0)</formula2>');
    const restored = fromSheetJSWithRules(readback).file;
    if (restored.schemaVersion !== 4) throw new Error('Expected exported time validation');
    expect(restored.sheets[0].validation.map(({ rule, range }) => ({ rule, range }))).toEqual(
      file.sheets[0].validation.map(({ rule, range }) => ({ rule, range })),
    );
  } finally {
    await book.deleteStorage();
  }
});

it.each(['source', 'calc-saved'])(
  'round-trips referenced decimal validation from %s',
  async (fixture) => {
    const options = { bookFiles: true, cellFormula: true, sheetStubs: true };
    const bytes = readFileSync(`benchmarks/xlsx-referenced-decimal-2026-12-05/${fixture}.xlsx`);
    const parsed = XLSX.read(bytes, options);
    const { file, report } = fromSheetJSWithRules(parsed);
    if (file.schemaVersion !== 4) throw new Error('Expected referenced decimal rules');
    expect(file.sheets[0].validation).toHaveLength(6);
    expect(report.issues.filter(({ feature }) => feature === 'data-validation')).toEqual([
      expect.objectContaining({ code: 'XLSX_REFERENCED_DECIMAL_IMPORTED', count: 3 }),
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 7 }),
    ]);
    const withoutFormulaParsing = fromSheetJSWithRules(
      XLSX.read(bytes, { ...options, cellFormula: false }),
    ).report;
    expect(withoutFormulaParsing.issues).toContainEqual(
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 7 }),
    );
    expect(() => fromSheetJSWithRules(parsed, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      const revision = book.revision;
      await expect(sheet.range('H1').setValues([[6]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      expect(book.revision).toBe(revision);
      expect(await sheet.range('H1').getValues()).toEqual([[8]]);
      await book.transaction({}, async (transaction) => {
        const [target] = transaction.getSheets();
        await target.range('H1').setValues([[6]]);
        await target.range('A2').setValues([[6]]);
      });
      expect(await sheet.range('H1').getValues()).toEqual([[6]]);
      await expect(sheet.range('C6').setValues([[6.25]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await expect(sheet.range('A2').setValues([['5']])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await expect(sheet.range('H1').setValues([[true]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await expect(sheet.range('H3').setValues([[6]])).rejects.toMatchObject({
        code: 'VALIDATION_WARNING',
      });
      await expect(sheet.range('K1').setValues([[9]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      const snapshot = await book.toNativeJSON();
      if (snapshot.schemaVersion !== 4) throw new Error('Expected snapshot rules');
      const mismatched = structuredClone(snapshot);
      const rule = mismatched.sheets[0].validation[0].rule;
      if (rule.kind !== 'formula') throw new Error('Expected referenced predicate');
      rule.expression = rule.expression.replace('ISNUMBER($H$1)', 'ISNUMBER($H$2)');
      expect(writeXlsx(mismatched, XLSX).report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_VALIDATION_NOT_EXPORTED', count: 1 }),
      );
      expect(() => writeXlsx(snapshot, XLSX, { unsupported: 'strict' })).toThrow(
        'Strict compatibility check failed',
      );
      const exported = writeXlsx(snapshot, XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_REFERENCED_DECIMAL_EXPORTED', count: 6 }),
      );
      const workbook: SheetJSWorkbook = XLSX.read(exported.bytes, options);
      const xml = new TextDecoder().decode(workbook.files!['xl/worksheets/sheet1.xml'].content);
      expect(xml).toContain(
        'operator="lessThanOrEqual" allowBlank="0" showErrorMessage="1" errorStyle="stop" sqref="C5:C6"><formula1>$H$1</formula1>',
      );
      expect(xml).toContain('sqref="G2:G3"><formula1>$H2</formula1><formula2>$I2</formula2>');
      expect(xml).toContain('sqref="J5:J6"><formula1>-2</formula1><formula2>K$1</formula2>');
      const restored = fromSheetJSWithRules(workbook).file;
      if (restored.schemaVersion !== 4) throw new Error('Expected restored referenced validation');
      expect(restored.sheets[0].validation.map(({ range, rule }) => ({ range, rule }))).toEqual(
        file.sheets[0].validation.map(({ range, rule }) => ({ range, rule })),
      );
      await sheet.insertRows(0);
      const shifted = writeXlsx(await book.toNativeJSON(), XLSX);
      const shiftedWorkbook: SheetJSWorkbook = XLSX.read(shifted.bytes, options);
      const shiftedXml = new TextDecoder().decode(
        shiftedWorkbook.files!['xl/worksheets/sheet1.xml'].content,
      );
      expect(shiftedXml).toContain('sqref="C6:C7"><formula1>$H$2</formula1>');
      expect(shiftedXml).toContain(
        'sqref="G3:G4"><formula1>$H3</formula1><formula2>$I3</formula2>',
      );
    } finally {
      await book.deleteStorage();
    }
  },
);

it('restores and rewrites verified whole-number bounds while omitting ambiguous rules', async () => {
  const bytes = readFileSync('benchmarks/xlsx-referenced-whole-2026-12-05/source.xlsx');
  const options = { bookFiles: true, cellFormula: true, sheetStubs: true };
  const workbook = XLSX.read(bytes, options);
  const { file, report } = fromSheetJSWithRules(workbook);
  if (file.schemaVersion !== 4) throw new Error('Expected referenced whole-number rules');
  expect(file.sheets[0].validation).toHaveLength(4);
  expect(report.issues.filter(({ feature }) => feature === 'data-validation')).toEqual([
    expect.objectContaining({ code: 'XLSX_REFERENCED_WHOLE_IMPORTED', count: 3 }),
    expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 4 }),
  ]);
  expect(() => fromSheetJSWithRules(workbook, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );

  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    await sheet.insertRows(0);
    const snapshot = await book.toNativeJSON();
    const exported = writeXlsx(snapshot, XLSX);
    expect(exported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_REFERENCED_WHOLE_EXPORTED', count: 4 }),
    );
    expect(() => writeXlsx(snapshot, XLSX, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const shifted: SheetJSWorkbook = XLSX.read(exported.bytes, options);
    const xml = new TextDecoder().decode(shifted.files!['xl/worksheets/sheet1.xml'].content);
    expect(xml.match(/<dataValidation type="whole"/g)).toHaveLength(4);
    expect(xml).toContain('sqref="A3:A4"><formula1>$H$2</formula1>');
    expect(xml).toContain('sqref="D3:D4"><formula1>$H3</formula1><formula2>$I3</formula2>');
    expect(xml).toContain('sqref="E3:E4"><formula1>-2</formula1><formula2>J$2</formula2>');
    const restored = fromSheetJSWithRules(shifted).file;
    if (snapshot.schemaVersion !== 4 || restored.schemaVersion !== 4)
      throw new Error('Expected formula rules after XLSX reimport');
    const semantics = ({ range, rule }: ValidationEntry) => {
      if (rule.kind !== 'formula') throw new Error('Expected referenced whole-number rule');
      return { range, rule: { ...rule, expression: parseFormula(rule.expression) } };
    };
    expect(restored.sheets[0].validation.map(semantics)).toEqual(
      snapshot.sheets[0].validation.map(semantics),
    );
    const changed = structuredClone(snapshot);
    const rule = changed.sheets[0].validation[0].rule;
    if (rule.kind !== 'formula') throw new Error('Expected referenced whole-number rule');
    rule.expression = rule.expression.replace('INT(', 'ABS(');
    expect(writeXlsx(changed, XLSX).report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_VALIDATION_NOT_EXPORTED', count: 1 }),
    );
  } finally {
    await book.deleteStorage();
  }
});

it('round-trips referenced time bounds after inserting a row', async () => {
  const bytes = readFileSync('benchmarks/xlsx-referenced-time-2026-12-05/source.xlsx');
  const options = { bookFiles: true, cellFormula: true, sheetStubs: true };
  const workbook = XLSX.read(bytes, options);
  const { file, report } = fromSheetJSWithRules(workbook);
  if (file.schemaVersion !== 4) throw new Error('Expected referenced time rules');
  expect(file.sheets[0].validation).toHaveLength(4);
  expect(report.issues.filter(({ feature }) => feature === 'data-validation')).toEqual([
    expect.objectContaining({ code: 'XLSX_REFERENCED_TIME_IMPORTED', count: 3 }),
    expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 5 }),
  ]);
  expect(() => fromSheetJSWithRules(workbook, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );

  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    await sheet.insertRows(0);
    const snapshot = await book.toNativeJSON();
    const exported = writeXlsx(snapshot, XLSX);
    expect(exported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_REFERENCED_TIME_EXPORTED', count: 4 }),
    );
    expect(() => writeXlsx(snapshot, XLSX, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const shifted: SheetJSWorkbook = XLSX.read(exported.bytes, options);
    const xml = new TextDecoder().decode(shifted.files!['xl/worksheets/sheet1.xml'].content);
    expect(xml.match(/<dataValidation type="time"/g)).toHaveLength(4);
    expect(xml).toContain('sqref="A3:A4"><formula1>$I$2</formula1>');
    expect(xml).toContain('sqref="D3:D4"><formula1>$H3</formula1><formula2>$I3</formula2>');
    expect(xml).toContain('sqref="E3:E4"><formula1>TIME(8,0,0)</formula1><formula2>J$2</formula2>');
    const restored = fromSheetJSWithRules(shifted).file;
    if (snapshot.schemaVersion !== 4 || restored.schemaVersion !== 4)
      throw new Error('Expected formula rules after XLSX reimport');
    const semantics = ({ range, rule }: ValidationEntry) => {
      if (rule.kind !== 'formula') throw new Error('Expected referenced time rule');
      return { range, rule: { ...rule, expression: parseFormula(rule.expression) } };
    };
    expect(restored.sheets[0].validation.map(semantics)).toEqual(
      snapshot.sheets[0].validation.map(semantics),
    );
    const changed = structuredClone(snapshot);
    const rule = changed.sheets[0].validation[0].rule;
    if (rule.kind !== 'formula') throw new Error('Expected referenced time rule');
    rule.expression = rule.expression.replace('A3<1', 'A3<=1');
    expect(writeXlsx(changed, XLSX).report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_VALIDATION_NOT_EXPORTED', count: 1 }),
    );
  } finally {
    await book.deleteStorage();
  }
});

it.each([
  { dateSystem: '1900', leapDay: 45351, end: 2958466 },
  { dateSystem: '1904', leapDay: 43889, end: 2957004 },
] as const)(
  'round-trips referenced date bounds in the $dateSystem date system',
  async ({ dateSystem, leapDay, end }) => {
    const bytes = readFileSync(
      `benchmarks/xlsx-referenced-date-2026-12-05/source-${dateSystem}.xlsx`,
    );
    const options = { bookFiles: true, cellFormula: true, sheetStubs: true };
    const workbook = XLSX.read(bytes, options);
    const { file, report } = fromSheetJSWithRules(workbook);
    if (file.schemaVersion !== 4) throw new Error('Expected referenced date rules');
    expect(file.dateSystem).toBe(dateSystem);
    expect(file.sheets[0].validation).toHaveLength(4);
    expect(report.issues.filter(({ feature }) => feature === 'data-validation')).toEqual([
      expect.objectContaining({ code: 'XLSX_REFERENCED_DATE_IMPORTED', count: 3 }),
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 5 }),
    ]);
    expect(() => fromSheetJSWithRules(workbook, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );

    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      const ceiling = sheet.range('I1');
      await ceiling.setValues([[end - 0.5]]);
      await sheet.range('A2').setValues([[end - 0.5]]);
      await expect(ceiling.setValues([[end]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await expect(sheet.range('C3').setValues([[-1]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      expect(await ceiling.getValues()).toEqual([[end - 0.5]]);
      expect(await book.undo()).toBe(true);
      expect(await book.undo()).toBe(true);
      await sheet.insertRows(0);
      const snapshot = await book.toNativeJSON();
      const exported = writeXlsx(snapshot, XLSX);
      expect(exported.report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_REFERENCED_DATE_EXPORTED', count: 4 }),
      );
      expect(() => writeXlsx(snapshot, XLSX, { unsupported: 'strict' })).toThrow(
        'Strict compatibility check failed',
      );
      const shifted: SheetJSWorkbook = XLSX.read(exported.bytes, options);
      const xml = new TextDecoder().decode(shifted.files!['xl/worksheets/sheet1.xml'].content);
      expect(xml.match(/<dataValidation type="date"/g)).toHaveLength(4);
      expect(xml).toContain('sqref="A3:A4"><formula1>$I$2</formula1>');
      expect(xml).toContain('sqref="D3:D4"><formula1>$H3</formula1><formula2>$I3</formula2>');
      expect(xml).toContain(
        `sqref="E3:E4"><formula1>${leapDay}</formula1><formula2>J$2</formula2>`,
      );
      const restored = fromSheetJSWithRules(shifted).file;
      expect(restored.dateSystem).toBe(dateSystem);
      if (snapshot.schemaVersion !== 4 || restored.schemaVersion !== 4)
        throw new Error('Expected formula rules after XLSX reimport');
      const semantics = ({ range, rule }: ValidationEntry) => {
        if (rule.kind !== 'formula') throw new Error('Expected referenced date rule');
        return { range, rule: { ...rule, expression: parseFormula(rule.expression) } };
      };
      expect(restored.sheets[0].validation.map(semantics)).toEqual(
        snapshot.sheets[0].validation.map(semantics),
      );
    } finally {
      await book.deleteStorage();
    }
  },
);

it('round-trips referenced text length bounds after inserting a row', async () => {
  const bytes = readFileSync('benchmarks/xlsx-referenced-text-length-2026-12-05/source.xlsx');
  const options = { bookFiles: true, cellFormula: true, sheetStubs: true };
  const workbook = XLSX.read(bytes, options);
  const { file, report } = fromSheetJSWithRules(workbook);
  if (file.schemaVersion !== 4) throw new Error('Expected referenced text length rules');
  expect(file.sheets[0].validation).toHaveLength(4);
  expect(report.issues.filter(({ feature }) => feature === 'data-validation')).toEqual([
    expect.objectContaining({ code: 'XLSX_REFERENCED_TEXT_LENGTH_IMPORTED', count: 3 }),
    expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 5 }),
  ]);
  expect(() => fromSheetJSWithRules(workbook, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );

  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    await sheet.insertRows(0);
    const snapshot = await book.toNativeJSON();
    const exported = writeXlsx(snapshot, XLSX);
    expect(exported.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_REFERENCED_TEXT_LENGTH_EXPORTED', count: 4 }),
    );
    expect(() => writeXlsx(snapshot, XLSX, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const shifted: SheetJSWorkbook = XLSX.read(exported.bytes, options);
    const xml = new TextDecoder().decode(shifted.files!['xl/worksheets/sheet1.xml'].content);
    expect(xml.match(/<dataValidation type="textLength"/g)).toHaveLength(4);
    expect(xml).toContain('sqref="A3:A4"><formula1>$H$2</formula1>');
    expect(xml).toContain('sqref="D3:D4"><formula1>$H3</formula1><formula2>$I3</formula2>');
    expect(xml).toContain('sqref="E3:E4"><formula1>2</formula1><formula2>J$2</formula2>');
    const restored = fromSheetJSWithRules(shifted).file;
    if (snapshot.schemaVersion !== 4 || restored.schemaVersion !== 4)
      throw new Error('Expected formula rules after XLSX reimport');
    const semantics = ({ range, rule }: ValidationEntry) => {
      if (rule.kind !== 'formula') throw new Error('Expected referenced text length rule');
      return { range, rule: { ...rule, expression: parseFormula(rule.expression) } };
    };
    expect(restored.sheets[0].validation.map(semantics)).toEqual(
      snapshot.sheets[0].validation.map(semantics),
    );
  } finally {
    await book.deleteStorage();
  }
});

it('charges imported text lengths against the referenced validation budget', () => {
  const value = 'x'.repeat(32767);
  const inspect = (rows: number, interval: boolean) => {
    const plan = planValidationImport(
      {
        rules: [
          {
            fields: new Map(
              Object.entries({
                type: 'textLength',
                operator: interval ? 'between' : 'lessThanOrEqual',
                sqref: `A1:A${rows}`,
                allowBlank: '0',
                showErrorMessage: '1',
              }),
            ),
            body: interval
              ? '<formula1>0</formula1><formula2>$B$1</formula2>'
              : '<formula1>$B$1</formula1>',
          },
        ],
        formulaCells: [],
        formulaRanges: [],
      },
      '1900',
      () => undefined,
      [],
    );
    plan.inspect(0, 1, { type: 'number', value: value.length });
    for (let row = 0; row < rows; row++) plan.inspect(row, 0, { type: 'string', value });
    return plan.finish();
  };
  expect(inspect(30, false).referencedRules.textLength).toBe(1);
  expect(inspect(31, false).entries).toEqual([]);
  expect(inspect(15, true).referencedRules.textLength).toBe(1);
  expect(inspect(16, true).entries).toEqual([]);
});

it('reserves formula work for all areas of an imported whole-number rule', () => {
  const plan = planValidationImport(
    {
      rules: [
        {
          fields: new Map(
            Object.entries({
              type: 'whole',
              operator: 'greaterThan',
              sqref: 'A2:A20000 J12:J13',
              allowBlank: '1',
              showErrorMessage: '1',
            }),
          ),
          body: '<formula1>0</formula1>',
        },
      ],
      formulaCells: [],
      formulaRanges: [],
    },
    '1900',
    () => undefined,
    [],
  );
  expect(plan.finish().entries).toEqual([]);
});

it('round-trips custom validation with relative, mixed and absolute references', async () => {
  for (const fixture of ['source.xlsx', 'calc-saved.xlsx']) {
    const path = `benchmarks/xlsx-custom-validation-reader-2026-12-03/${fixture}`;
    const input = XLSX.read(readFileSync(path), { bookFiles: true, cellFormula: true });
    const converted = fromSheetJSWithRules(input);
    if (converted.file.schemaVersion !== 4) throw new Error('Expected custom validation');
    const entries = converted.file.sheets[0].validation;
    expect(entries.map(({ rule }) => rule.kind === 'formula' && rule.expression)).toEqual([
      'A2>0',
      '$F2<10',
      '$F$2>=0',
      'TRUE()',
    ]);
    expect(converted.report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ code: 'XLSX_CUSTOM_VALIDATION_IMPORTED', count: 4 }),
        expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 4 }),
      ]),
    );
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(converted.file);
      const [sheet] = book.getSheets();
      expect(await sheet.range('D2').getValues()).toEqual([[-1]]);
      await expect(sheet.range('A3').setValues([[-1]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await sheet.range('A3').setValues([[null]]);
      await sheet.range('B4').setValues([['ok']]);
      await expect(sheet.range('B3').setValues([['warn']])).rejects.toMatchObject({
        code: 'VALIDATION_WARNING',
      });
      await expect(sheet.range('B2').setValues([[null]])).rejects.toMatchObject({
        code: 'VALIDATION_WARNING',
      });
      await sheet.range('C3').setValues([['absolute']]);
      const native = await book.toNativeJSON();
      const spy = vi.fn(XLSX.write);
      expect(() => writeXlsx(native, { ...XLSX, write: spy }, { unsupported: 'strict' })).toThrow(
        'Strict compatibility check failed',
      );
      expect(spy).not.toHaveBeenCalled();
      const output = writeXlsx(native, XLSX);
      expect(output.report.issues).toContainEqual(
        expect.objectContaining({
          code: 'XLSX_CUSTOM_VALIDATION_EXPORTED',
          count: 4,
          action: 'approximated',
        }),
      );
      const xlsx: SheetJSWorkbook = XLSX.read(output.bytes, { bookFiles: true });
      const xml = new TextDecoder().decode(xlsx.files!['xl/worksheets/sheet1.xml'].content);
      expect(xml).toContain('<formula1>$F2&lt;10</formula1>');
      const restored = fromSheetJSWithRules(xlsx).file;
      expect(restored.schemaVersion === 4 && restored.sheets[0].validation).toEqual(entries);
      if (native.schemaVersion !== 4) throw new Error('Expected native custom validation');
      const rule = native.sheets[0].validation[0].rule;
      if (rule.kind !== 'formula') throw new Error('Expected custom formula');
      for (const expression of ['SUM(A2:A4)>0', 'A99800>0', 'Other!A2>0']) {
        rule.expression = expression;
        expect(writeXlsx(native, XLSX).report.issues).toContainEqual(
          expect.objectContaining({ code: 'XLSX_VALIDATION_NOT_EXPORTED', count: 1 }),
        );
      }
    } finally {
      await book.deleteStorage();
    }
  }
});

it('drops custom validation whose dependency cannot be verified before native restore', async () => {
  const path = 'benchmarks/xlsx-custom-validation-reader-2026-12-03/source.xlsx';
  const read = (edit: (xml: string) => string) => {
    const input: SheetJSWorkbook = XLSX.read(readFileSync(path), {
      bookFiles: true,
      cellFormula: false,
    });
    const part = input.files!['xl/worksheets/sheet1.xml'];
    part.content = new TextEncoder().encode(edit(new TextDecoder().decode(part.content)));
    return input;
  };
  const cases = [
    ['$F2&lt;10', '$F99999&lt;10'], // relative offset would exceed the native row limit
    ['$F2&lt;10', '[Other.xlsx]Sheet1!F2&lt;10'],
    ['$F2&lt;10', '$F2&lt;1E-999'],
    ['$F2&lt;10', '$F2&lt;10<unexpected/>'],
    ['$F2&lt;10', '$F2&lt;0.123456789012345', 'B2:B4', 'B2:B64000'], // evaluation budget
    ['$F2&lt;10', '$G2&lt;10'], // raw formula omitted by the caller
    ['$F2&lt;10', 'ISNUMBER($F99999)'],
    ['$F2&lt;10', 'ISNUMBER($G2)'],
    ['$F2&lt;10', 'ISNUMBER($F$2:$F$4)'],
    ['$F2&lt;10', '$F2&lt;10', 'B2:B4', 'B2:B4 D8'], // ambiguous anchor
  ];
  for (const [before, after, oldTarget = '', newTarget = ''] of cases) {
    const input = read((xml) =>
      xml.replace(before, after).replace(`sqref="${oldTarget}"`, `sqref="${newTarget}"`),
    );
    const { file, report } = fromSheetJSWithRules(input);
    if (file.schemaVersion !== 4) throw new Error('Expected remaining custom rules');
    expect(
      file.sheets[0].validation.map(({ rule }) => rule.kind === 'formula' && rule.expression),
    ).toEqual(['A2>0', '$F$2>=0', 'TRUE()']);
    expect(report.issues).toContainEqual(
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 5 }),
    );
  }
  const repeatedText = read((xml) =>
    xml.replace('$F2&lt;10', '$F$2&lt;10').replace('sqref="B2:B4"', 'sqref="B2:B100"'),
  );
  repeatedText.Sheets.Predicates.F2 = { t: 's', v: 'a'.repeat(32500) };
  const { file, report } = fromSheetJSWithRules(repeatedText);
  if (file.schemaVersion !== 4) throw new Error('Expected remaining custom rules');
  expect(
    file.sheets[0].validation.map(({ rule }) => rule.kind === 'formula' && rule.expression),
  ).toEqual(['A2>0', '$F$2>=0', 'TRUE()']);
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 5 }),
  );
});

it('rejects unrepresentable text-length bounds and omits costly rules without discarding cells', async () => {
  const path = 'benchmarks/xlsx-text-length-validation-reader-2026-12-03/source.xlsx';
  const edit = (bound: string): SheetJSWorkbook => {
    const book: SheetJSWorkbook = XLSX.read(readFileSync(path), { bookFiles: true });
    const part = book.files!['xl/worksheets/sheet1.xml'];
    const xml = new TextDecoder().decode(part.content);
    part.content = new TextEncoder().encode(
      xml.replace('<formula2>2</formula2>', `<formula2>${bound}</formula2>`),
    );
    return book;
  };
  for (const bound of ['2.5', '1E-999', '9007199254740992']) {
    const converted = fromSheetJSWithRules(edit(bound));
    expect(converted.report.issues).toContainEqual(
      expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 4, action: 'dropped' }),
    );
  }
  const heavy = edit('32767');
  const value = 'a'.repeat(31000);
  for (let row = 2; row < 36; row++) heavy.Sheets.Lengths[`A${row}`] = { t: 's', v: value };
  const { file, report } = fromSheetJSWithRules(heavy);
  if (file.schemaVersion !== 4) throw new Error('Expected warning rule');
  expect(file.sheets[0].validation).toHaveLength(1);
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 4, action: 'dropped' }),
  );
  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    expect((await sheet.range('A35').getValues())[0][0]).toBe(value);
    const native = await book.toNativeJSON();
    if (native.schemaVersion !== 4) throw new Error('Expected warning rule');
    const strictWrite = vi.fn(XLSX.write);
    expect(() =>
      writeXlsx(native, { ...XLSX, write: strictWrite }, { unsupported: 'strict' }),
    ).toThrow(
      expect.objectContaining({
        code: 'UNSUPPORTED_FEATURE',
        details: expect.objectContaining({
          issues: expect.arrayContaining([
            expect.objectContaining({ code: 'XLSX_TEXT_LENGTH_VALIDATION_EXPORTED' }),
          ]),
        }),
      }),
    );
    expect(strictWrite).not.toHaveBeenCalled();
    const rule = native.sheets[0].validation[0].rule;
    if (rule.kind !== 'textLength') throw new Error('Expected text-length rule');
    rule.first = 1e16;
    expect(writeXlsx(native, XLSX).report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_VALIDATION_NOT_EXPORTED', count: 1 }),
    );
  } finally {
    await book.deleteStorage();
  }
});

it.each(['source', 'calc-saved'])(
  'preserves validation behavior with presentation losses from %s',
  async (fixture) => {
    const parsed: SheetJSWorkbook = XLSX.read(
      readFileSync(`benchmarks/xlsx-validation-presentation-2026-12-05/${fixture}.xlsx`),
      { bookFiles: true, cellFormula: true },
    );
    const { file, report } = fromSheetJSWithRules(parsed);
    if (file.schemaVersion !== 4) throw new Error('Expected validation');
    const expectedEntries = fixture === 'source' ? 6 : 7;
    expect(file.sheets[0].validation).toHaveLength(expectedEntries);
    expect(report.issues.filter(({ feature }) => feature === 'data-validation')).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ code: 'XLSX_VALIDATION_MESSAGES_DROPPED', count: 3 }),
        expect.objectContaining({ code: 'XLSX_VALIDATION_DROPDOWN_SHOWN', count: 1 }),
        expect.objectContaining({ code: 'XLSX_VALIDATION_INFORMATION_AS_WARNING', count: 1 }),
        expect.objectContaining({
          code: 'DATA_VALIDATION_UNSUPPORTED',
          count: fixture === 'source' ? 3 : 2,
        }),
      ]),
    );
    expect(JSON.stringify(report)).not.toContain('Positive numbers only.');
    expect(() => fromSheetJSWithRules(parsed, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({
        details: expect.objectContaining({
          issues: expect.arrayContaining([
            expect.objectContaining({ code: 'XLSX_VALIDATION_MESSAGES_DROPPED' }),
          ]),
        }),
      }),
    );
    const book = await createWorkbook();
    try {
      await book.importJSON(file);
      const [sheet] = book.getSheets();
      expect(await sheet.range('D2:F2').getValues()).toEqual([[-2, -2, -2]]);
      await expect(sheet.range('A2').setValues([[0]])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      await expect(sheet.range('B2').setValues([[2.25]])).rejects.toMatchObject({
        code: 'VALIDATION_WARNING',
      });
      await expect(sheet.range('C2').setValues([['Unknown']])).rejects.toMatchObject({
        code: 'VALIDATION_REJECTED',
      });
      for (const cell of ['D3', 'D6']) {
        await expect(sheet.range(cell).setValues([[-4]])).rejects.toMatchObject({
          code: 'VALIDATION_WARNING',
        });
      }
      await sheet.range('E2:F2').setValues([[-5, -5]]);
      const output = writeXlsx(await book.toNativeJSON(), XLSX);
      const workbook: SheetJSWorkbook = XLSX.read(output.bytes, {
        bookFiles: true,
        cellFormula: true,
      });
      const xml = new TextDecoder().decode(workbook.files!['xl/worksheets/sheet1.xml'].content);
      expect(xml).toContain('errorStyle="warning" sqref="D5:D6"');
      expect(xml).not.toMatch(/errorTitle|promptTitle|showDropDown|sqref="E2"|sqref="F2"/);
      const restored = fromSheetJSWithRules(workbook).file;
      if (restored.schemaVersion !== 4) throw new Error('Expected reimported validation');
      expect(restored.sheets[0].validation.map(({ rule, range }) => ({ rule, range }))).toEqual(
        file.sheets[0].validation.map(({ rule, range }) => ({ rule, range })),
      );
    } finally {
      await book.deleteStorage();
    }
  },
);

it('validates presentation flags before retaining an XLSX rule', () => {
  const raw = readFileSync('benchmarks/xlsx-validation-presentation-2026-12-05/source.xlsx');
  const parsed: SheetJSWorkbook = XLSX.read(raw, { bookFiles: true });
  const part = parsed.files!['xl/worksheets/sheet1.xml'];
  part.content = new TextEncoder().encode(
    new TextDecoder()
      .decode(part.content)
      .replace('showInputMessage="1"', 'showInputMessage="yes"'),
  );
  const { file, report } = fromSheetJSWithRules(parsed);
  expect(file.schemaVersion === 4 && file.sheets[0].validation).toHaveLength(5);
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'DATA_VALIDATION_UNSUPPORTED', count: 4 }),
  );
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_VALIDATION_MESSAGES_DROPPED', count: 2 }),
  );
});

it.each(['source', 'calc-saved'])(
  'round-trips supported worksheet print settings from %s',
  (fixture) => {
    const source = fixture === 'source';
    const bytes = readFileSync(`benchmarks/xlsx-print-layout-2026-12-05/${fixture}.xlsx`);
    const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
    const { file, report } = fromSheetJSWithRules(input);
    const [layout, fit, defaults] = file.sheets;
    expect(layout.printSettings).toEqual({
      range: { startRow: 0, startColumn: 0, endRow: 20, endColumn: 4 },
      repeatRows: [0, 1],
      repeatColumns: [0, 1],
      paper: 'A5',
      orientation: 'landscape',
      pageOrder: 'downThenOver',
      scale: 75,
      ...(!source && { blackAndWhite: false }),
      headerFooter: { header: { center: 'ORDER REGISTER' }, footer: { center: 'Page &P' } },
      appearance: {
        gridLines: true,
        headings: true,
        horizontalCentered: true,
        verticalCentered: false,
      },
      margins: {
        left: 0.25,
        right: 0.25,
        top: source ? 0.52 : 0.520138888888889,
        bottom: source ? 0.52 : 0.520138888888889,
        header: source ? 0.18 : 0.179861111111111,
        footer: source ? 0.18 : 0.179861111111111,
      },
      rowBreaks: [11],
      columnBreaks: [2],
    });
    expect(fit.printSettings?.scale).toBe('fit-page');
    const codes = (sheetId: string) =>
      report.issues
        .filter((issue) => issue.feature === 'worksheet-print' && issue.sheetId === sheetId)
        .map(({ code }) => code)
        .sort();
    expect(codes(layout.id)).toEqual([
      ...(source ? [] : ['XLSX_PRINT_HEADER_FOOTER_FONT_APPROXIMATED']),
      ...(source ? [] : ['XLSX_PRINT_PAGE_SETUP_DROPPED']),
      'XLSX_PRINT_SETTINGS_IMPORTED',
    ]);
    expect(codes(fit.id)).toContain('XLSX_PRINT_FIT_PAGE_APPROXIMATED');
    expect(codes(fit.id).includes('XLSX_PRINT_PAGE_SETUP_DROPPED')).toBe(!source);
    if (source) expect(codes(defaults.id)).toEqual(['XLSX_PRINT_SETTINGS_IMPORTED']);
    expect(JSON.stringify(report)).not.toContain('ORDER REGISTER');
    expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
    );
    const parsedOnly = fromSheetJSWithRules(XLSX.read(bytes)).report.issues.filter(
      ({ feature }) => feature === 'worksheet-print',
    );
    expect(parsedOnly.map(({ code }) => code).sort()).toEqual([
      'XLSX_PRINT_AREA_DROPPED',
      'XLSX_PRINT_TITLES_DROPPED',
    ]);
    const output = XLSX.read(writeXlsx(file, XLSX).bytes, { bookFiles: true });
    expect(output.SheetNames).toEqual(['Print layout', 'Fit report', 'Default sheet']);
    expect(output.Sheets['Print layout'].E22.v).toBe('excluded 22');
    expect(output.Sheets['Fit report'].H25.v).toBe('Fit boundary');
    expect(fromSheetJSWithRules(output).file.sheets[0].printSettings).toEqual(layout.printSettings);
    expect(fromSheetJSWithRules(output).file.sheets[1].printSettings?.scale).toBe('fit-page');
  },
);

it('uses XLSX fit defaults only when fit scaling is enabled', () => {
  const bytes = readFileSync('benchmarks/xlsx-print-fit-page-2026-12-20/source.xlsx');
  for (const [enabled, bounds, expected] of [
    ['1', '', 'fit-page'],
    ['1', 'fitToHeight="0"', 'fit-width'],
    ['1', 'fitToWidth="0" fitToHeight="1"', 'fit-height'],
    ['1', 'fitToWidth="0"', 'fit-height'],
    ['1', 'fitToWidth="0" fitToHeight="0"', undefined],
    ['1', 'fitToWidth="1" fitToHeight="2"', { pagesWide: 1, pagesTall: 2 }],
    ['1', 'fitToWidth="2" fitToHeight="0"', { pagesWide: 2, pagesTall: 0 }],
    ['1', 'fitToWidth="2" fitToHeight="201"', undefined],
    ['1', 'fitToWidth="1" fitToHeight="bad"', undefined],
    ['0', 'fitToWidth="1" fitToHeight="1"', 100],
  ] as const) {
    const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
    const part = input.files!['xl/worksheets/sheet1.xml'];
    part.content = new TextEncoder().encode(
      new TextDecoder()
        .decode(part.content)
        .replace('fitToPage="0"', `fitToPage="${enabled}"`)
        .replace('scale="100"', `scale="100" ${bounds}`),
    );
    const { file, report } = fromSheetJSWithRules(input);
    expect(file.sheets[0].printSettings?.scale).toEqual(expected);
    expect(report.issues.some(({ code }) => code === 'XLSX_PRINT_PAGE_SETUP_DROPPED')).toBe(
      expected === undefined,
    );
    if (expected === 'fit-page' || expected === 'fit-height') {
      expect(report.issues).toContainEqual(
        expect.objectContaining({
          code:
            expected === 'fit-page'
              ? 'XLSX_PRINT_FIT_PAGE_APPROXIMATED'
              : 'XLSX_PRINT_FIT_HEIGHT_APPROXIMATED',
        }),
      );
      expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
        expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
      );
      expect(() => writeXlsx(file, XLSX, { unsupported: 'strict' })).toThrow(
        expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
      );
    }
    if (typeof expected === 'object') {
      expect(report.issues).toContainEqual(
        expect.objectContaining({ code: 'XLSX_PRINT_PAGE_LIMITS_APPROXIMATED' }),
      );
      expect(() => writeXlsx(file, XLSX, { unsupported: 'strict' })).toThrow(
        expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
      );
      expect(() => fromSheetJSWithRules(input, { unsupported: 'strict' })).toThrow(
        expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
      );
      const output = XLSX.read(writeXlsx(file, XLSX).bytes, { bookFiles: true });
      expect(fromSheetJSWithRules(output).file.sheets[0].printSettings?.scale).toEqual(expected);
    }
  }
});

it('reimports one-page scaling and inactive manual breaks after a Calc save', () => {
  const bytes = readFileSync('benchmarks/xlsx-print-fit-page-2026-12-20/fit-calc-saved.xlsx');
  const { file } = fromSheetJSWithRules(XLSX.read(bytes, { bookFiles: true }));
  expect(file.sheets[0].printSettings).toMatchObject({
    scale: 'fit-page',
    rowBreaks: [29],
    columnBreaks: [4],
    range: { startRow: 0, startColumn: 0, endRow: 55, endColumn: 8 },
  });
});

it('reimports height-only scaling, repeated columns and stored breaks after a Calc save', () => {
  const bytes = readFileSync('benchmarks/xlsx-print-fit-height-2026-12-20/fit-calc-saved.xlsx');
  const { file, report } = fromSheetJSWithRules(XLSX.read(bytes, { bookFiles: true }));
  expect(file.sheets[0].printSettings).toMatchObject({
    scale: 'fit-height',
    repeatColumns: [0, 1],
    rowBreaks: [31],
    columnBreaks: [4],
    range: { startRow: 0, startColumn: 0, endRow: 64, endColumn: 18 },
  });
  expect(report.issues.some(({ code }) => code === 'XLSX_PRINT_FIT_HEIGHT_APPROXIMATED')).toBe(
    true,
  );
});

it('reimports custom page limits after a Calc save', () => {
  const bytes = readFileSync('benchmarks/xlsx-print-page-limits-2026-12-20/edited-calc-saved.xlsx');
  const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  const { file, report } = fromSheetJSWithRules(input);
  expect(file.sheets[0].printSettings).toMatchObject({
    scale: { pagesWide: 1, pagesTall: 2 },
    repeatRows: [0, 1],
    repeatColumns: [0, 1],
    rowBreaks: [25],
    columnBreaks: [5],
    range: { startRow: 0, startColumn: 0, endRow: 125, endColumn: 18 },
  });
  expect(report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_PAGE_LIMITS_APPROXIMATED' }),
  );
  expect(report.issues.some(({ code }) => code === 'XLSX_PRINT_TITLES_DROPPED')).toBe(false);

  const ref = 'Depot!$1:$1,Depot!$A:$A';
  const changed = 'Depot!$1:$2,Depot!$A:$A';
  input.Workbook!.Names!.find(({ Ref }: { Ref?: string }) => Ref === ref)!.Ref = changed;
  const part = input.files!['xl/workbook.xml'];
  part.content = new TextEncoder().encode(
    new TextDecoder().decode(part.content).replace(ref, changed),
  );
  const conflicting = fromSheetJSWithRules(input);
  expect(conflicting.file.sheets[0].printSettings?.repeatRows).toBeUndefined();
  expect(conflicting.file.sheets[0].printSettings?.repeatColumns).toBeUndefined();
  expect(conflicting.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_TITLES_DROPPED' }),
  );
});

it('round-trips printed error options and rejects unrecognized XLSX declarations', () => {
  const bytes = readFileSync('benchmarks/xlsx-print-cell-errors-2026-12-20/source.xlsx');
  for (const mode of ['displayed', 'blank', 'dash', 'NA', 'unknown', undefined] as const) {
    const input: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
    const part = input.files!['xl/worksheets/sheet1.xml'];
    part.content = new TextEncoder().encode(
      new TextDecoder()
        .decode(part.content)
        .replace(' errors="dash"', mode ? ` errors="${mode}"` : ''),
    );
    const { file, report } = fromSheetJSWithRules(input);
    expect(file.sheets[0].printSettings?.cellErrors).toBe(mode === 'unknown' ? undefined : mode);
    expect(report.issues.some(({ code }) => code === 'XLSX_PRINT_PAGE_SETUP_DROPPED')).toBe(
      mode === 'unknown',
    );
  }
  for (const cellErrors of ['displayed', 'blank', 'dash', 'NA'] as const) {
    const file = createWorkbookFile();
    file.sheets[0].printSettings = { cellErrors };
    const { bytes } = writeXlsx(file, XLSX, { unsupported: 'strict' });
    const imported = fromSheetJSWithRules(XLSX.read(bytes, { bookFiles: true }), {
      unsupported: 'strict',
    });
    expect(imported.file.sheets[0].printSettings?.cellErrors).toBe(cellErrors);
  }
  const calcBytes = readFileSync(
    'benchmarks/xlsx-print-cell-errors-2026-12-20/blank-calc-saved.xlsx',
  );
  const calc = fromSheetJSWithRules(XLSX.read(calcBytes, { bookFiles: true }));
  expect(calc.file.sheets[0].printSettings).toMatchObject({ repeatRows: [0, 1], rowBreaks: [3] });
  expect(calc.file.sheets[0].printSettings?.cellErrors).toBeUndefined();
});

it('preserves conditional decimal codes and raw values from independently recalculated displays', () => {
  const prefix = 'benchmarks/numeric-format-thresholds-2026-12-20';
  const report = JSON.parse(readFileSync(`${prefix}.json`, 'utf8'));
  for (const system of ['1900', '1904'] as const) {
    const cases: { value: number | string; format: string; opensheet: string; reader: string }[] =
      report.results.find((result: { system: string }) => result.system === system).comparisons;
    const source = readFileSync(`${prefix}.${system}.xlsx`);
    const csv = readFileSync(`${prefix}.${system}.csv`);
    expect(createHash('sha256').update(source).digest('hex')).toBe(
      report.artifacts[`${system}xlsx`].sha256,
    );
    expect(createHash('sha256').update(csv).digest('hex')).toBe(
      report.artifacts[`${system}csv`].sha256,
    );
    expect(parseDelimited(csv.toString('utf8'))).toEqual(cases.map(({ reader }) => [reader]));
    const options = { bookFiles: true, cellNF: true, sheetStubs: true };
    const input = XLSX.read(source, options);
    const { file } = fromSheetJSWithRules(input, { unsupported: 'strict' });
    const { bytes } = writeXlsx(file, XLSX, { unsupported: 'strict' });
    const reopened = XLSX.read(bytes, options);
    for (const workbook of [input, reopened]) {
      const { file } = fromSheetJSWithRules(workbook, { unsupported: 'strict' });
      expect(file.dateSystem ?? '1900').toBe(system);
      expect(cases.map((_, i) => workbook.Sheets.Numbers[`A${i + 1}`].z)).toEqual(
        cases.map(({ format }) => format),
      );
      const reader = new FileReader(file);
      try {
        const range = reader.getSheetById(file.sheets[0].id)!.range(`A1:A${cases.length}`);
        expect(range.getValues()).toEqual(cases.map(({ value }) => [value]));
        expect(range.getDisplayValues()).toEqual(cases.map(({ opensheet }) => [opensheet]));
      } finally {
        reader.dispose();
      }
    }
  }
});

it('round-trips black-and-white print settings and exposes an independent reader difference', () => {
  const directory = 'benchmarks/xlsx-print-black-white-2026-12-20';
  const evidence = JSON.parse(readFileSync(`${directory}/comparison.json`, 'utf8'));
  const source = readFileSync(`${directory}/source.xlsx`);
  const calc = readFileSync(`${directory}/calc-saved.xlsx`);
  for (const [name, bytes] of [
    ['source.xlsx', source],
    ['calc-saved.xlsx', calc],
  ] as const) {
    expect(createHash('sha256').update(bytes).digest('hex')).toBe(evidence.files[name].sha256);
    const parsed: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true, sheetStubs: true });
    const part = new TextDecoder().decode(parsed.files!['xl/worksheets/sheet1.xml'].content);
    const rawCache = part.match(/<c r="B1"[^>]*><f[^>]*>SUM\(A2:A3\)<\/f><v>(\d*)<\/v>/)?.[1];
    expect(rawCache).toBe(evidence.files[name].totalCache?.toString() ?? '');
    const mapped = fromSheetJSWithRules(parsed);
    expect(mapped.file.sheets.map(({ printSettings }) => printSettings?.blackAndWhite)).toEqual([
      name === 'source.xlsx',
      false,
    ]);
    expect(mapped.file.sheets[0].printSettings).toMatchObject({
      paper: 'A5',
      orientation: 'landscape',
      repeatRows: [0, 1],
    });
  }
  for (const value of ['1', 'true', '0', 'false', 'invalid', undefined] as const) {
    const input: SheetJSWorkbook = XLSX.read(source, { bookFiles: true });
    const part = input.files!['xl/worksheets/sheet1.xml'];
    part.content = new TextEncoder().encode(
      new TextDecoder()
        .decode(part.content)
        .replace(' blackAndWhite="1"', value === undefined ? '' : ` blackAndWhite="${value}"`),
    );
    const mapped = fromSheetJSWithRules(input);
    expect(mapped.file.sheets[0].printSettings?.blackAndWhite).toBe(
      value === undefined || value === 'invalid' ? undefined : value === '1' || value === 'true',
    );
    expect(mapped.report.issues.some(({ code }) => code === 'XLSX_PRINT_PAGE_SETUP_DROPPED')).toBe(
      value === 'invalid',
    );
  }
  const native = createWorkbookFile({
    sheets: [{ name: 'Mono' }, { name: 'Color' }, { name: 'Default' }],
  });
  native.sheets[0].printSettings = { blackAndWhite: true };
  native.sheets[1].printSettings = { blackAndWhite: false };
  const { bytes } = writeXlsx(native, XLSX, { unsupported: 'strict' });
  const result = fromSheetJSWithRules(XLSX.read(bytes, { bookFiles: true }), {
    unsupported: 'strict',
  });
  expect(result.file.sheets.map(({ printSettings }) => printSettings?.blackAndWhite)).toEqual([
    true,
    false,
    undefined,
  ]);
});

it('keeps qualified print names with punctuation and reports fit-width differences', () => {
  const input = createWorkbookFile({ sheets: [{ name: "A, O'Brien", rows: 20, columns: 10 }] });
  const [sheet] = input.sheets;
  sheet.printSettings = {
    range: { startRow: 2, startColumn: 2, endRow: 20, endColumn: 10 },
    paper: 'A4',
    scale: 'fit-width',
    repeatRows: [0, 1],
    repeatColumns: [0, 1],
  };
  const built = writeXlsx(input, XLSX);
  expect(built.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_SCALE_APPROXIMATED', action: 'approximated' }),
  );
  const parsed: SheetJSWorkbook = XLSX.read(built.bytes, { bookFiles: true });
  const mapped = fromSheetJSWithRules(parsed);
  expect(mapped.file.sheets[0].printSettings).toEqual({
    ...sheet.printSettings,
    pageOrder: 'overThenDown',
  });
  expect(mapped.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_FIT_WIDTH_APPROXIMATED' }),
  );
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
  };
  const fallback = writeXlsx(input, compressed);
  expect(fallback.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_SETTINGS_NOT_EXPORTED', action: 'dropped' }),
  );
  const fallbackSettings = fromSheetJSWithRules(XLSX.read(fallback.bytes, { bookFiles: true })).file
    .sheets[0].printSettings;
  expect(fallbackSettings).toEqual({
    range: sheet.printSettings.range,
    repeatRows: [0, 1],
    repeatColumns: [0, 1],
  });
  const name = parsed.Workbook!.Names!.find(
    ({ Name }: { Name: string }) => Name === '_xlnm.Print_Area',
  );
  name.Ref = "'Another sheet'!$A$1:$B$2";
  const changed = fromSheetJSWithRules(parsed);
  expect(changed.file.sheets[0].printSettings?.range).toBeUndefined();
  expect(changed.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_AREA_DROPPED' }),
  );
});

it('preserves verified asymmetric print margins through the object writer and archive fallback', () => {
  const bytes = readFileSync('benchmarks/xlsx-print-margins-2026-12-20/source.xlsx');
  const parsed: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  const { file } = fromSheetJSWithRules(parsed, { unsupported: 'strict' });
  if (file.schemaVersion !== 3) throw new Error('Expected a worksheet-only workbook');
  const margins = { top: 0.125, right: 0, bottom: 0.25, left: 0.25, header: 0.1 };
  expect(file.sheets[0].printSettings?.margins).toEqual(margins);
  expect(fromSheetJS(XLSX.read(bytes)).report.issues).toContainEqual(
    expect.objectContaining({ feature: '!margins', action: 'dropped' }),
  );
  const { workbook } = toSheetJS(file, { unsupported: 'strict' });
  expect(workbook.Sheets.Margins['!margins']).toEqual({ ...margins, footer: 0 });
  file.sheets[0].printSettings!.scale = 125;
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
  };
  const fallback = writeXlsx(file, compressed);
  expect(fallback.report.issues).toEqual(
    expect.arrayContaining([
      expect.objectContaining({ code: 'XLSX_PRINT_MARGINS_EXPORTED', action: 'preserved' }),
      expect.objectContaining({ code: 'XLSX_PRINT_SETTINGS_NOT_EXPORTED', action: 'dropped' }),
    ]),
  );
  expect(
    fromSheetJSWithRules(XLSX.read(fallback.bytes, { bookFiles: true })).file.sheets[0]
      .printSettings,
  ).toEqual({ margins });

  const worksheet = parsed.files!['xl/worksheets/sheet1.xml'];
  const xml = new TextDecoder().decode(worksheet.content);
  for (const mutation of [
    xml.replace('right="0"', 'right="-1"'),
    xml.replace('right="0"', 'right="1bogus"'),
    xml.replace('right="0"', 'right="1e309"'),
    xml.replace(' right="0"', ''),
    xml.replace(/(<pageMargins[^>]*\/>)/, '$1$1'),
  ]) {
    expect(mutation).not.toBe(xml);
    worksheet.content = new TextEncoder().encode(mutation);
    const mapped = fromSheetJSWithRules(parsed);
    expect(mapped.file.sheets[0].printSettings?.margins).toBeUndefined();
    expect(mapped.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_PRINT_MARGINS_DROPPED', action: 'dropped' }),
    );
    expect(() => fromSheetJSWithRules(parsed, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
    );
  }
});

it('round-trips both XLSX print orders and the default from verified page setup', () => {
  const source = readFileSync('benchmarks/xlsx-print-page-order-2026-12-20/source.xlsx');
  const parsed: SheetJSWorkbook = XLSX.read(source, { bookFiles: true });
  const importOptions = { unsupported: 'strict' } as const;
  const { file } = fromSheetJSWithRules(parsed, importOptions);
  const orders = ['downThenOver', 'overThenDown', 'downThenOver'];
  expect(file.sheets.map(({ printSettings }) => printSettings?.pageOrder)).toEqual(orders);
  const saved = writeXlsx(file, XLSX, importOptions);
  const reopened = fromSheetJSWithRules(XLSX.read(saved.bytes, { bookFiles: true }), importOptions);
  expect(reopened.file.sheets.map(({ printSettings }) => printSettings)).toEqual(
    file.sheets.map(({ printSettings }) => printSettings),
  );

  const worksheet = parsed.files!['xl/worksheets/sheet1.xml'];
  const xml = new TextDecoder().decode(worksheet.content);
  const edit = (replacement: string) => {
    worksheet.content = new TextEncoder().encode(xml.replace(/<pageSetup [^>]*\/>/, replacement));
    return fromSheetJSWithRules(parsed);
  };
  expect(edit('<pageSetup/>').file.sheets[0].printSettings?.pageOrder).toBe('downThenOver');
  for (const replacement of [
    '<pageSetup pageOrder="unrecognized"/>',
    '<pageSetup pageOrder="downThenOver"/><pageSetup pageOrder="overThenDown"/>',
  ]) {
    const converted = edit(replacement);
    expect(converted.file.sheets[0].printSettings?.pageOrder).toBeUndefined();
    expect(converted.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_PRINT_PAGE_SETUP_DROPPED', action: 'dropped' }),
    );
    expect(() => fromSheetJSWithRules(parsed, importOptions)).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
    );
  }

  const pageOrderOnly = createWorkbookFile({ sheets: [{ name: 'Page order' }] });
  pageOrderOnly.sheets[0].printSettings = { pageOrder: 'overThenDown' };
  expect(toSheetJS(pageOrderOnly).report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_SETTINGS_NOT_EXPORTED', action: 'dropped' }),
  );
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
  };
  expect(writeXlsx(pageOrderOnly, compressed).report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_SETTINGS_NOT_EXPORTED', action: 'dropped' }),
  );
  expect(() => writeXlsx(pageOrderOnly, compressed, importOptions)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});

it('maps worksheet print appearance and validates gridline flags before writing', () => {
  const source = readFileSync('benchmarks/xlsx-print-appearance-2026-12-20/source.xlsx');
  const parsed: SheetJSWorkbook = XLSX.read(source, { bookFiles: true, cellStyles: true });
  const { file, report } = fromSheetJSWithRules(parsed);
  const centered = {
    gridLines: false,
    headings: true,
    horizontalCentered: true,
    verticalCentered: true,
  };
  const grid = {
    gridLines: true,
    headings: false,
    horizontalCentered: false,
    verticalCentered: false,
  };
  expect(file.sheets.map(({ printSettings }) => printSettings?.appearance)).toEqual([
    centered,
    grid,
  ]);
  expect(report.issues.map(({ code }) => code)).not.toContain('XLSX_PRINT_OPTIONS_DROPPED');
  const saved: SheetJSWorkbook = XLSX.read(writeXlsx(file, XLSX).bytes, { bookFiles: true });
  for (const sheet of ['sheet1', 'sheet2']) {
    const xml = new TextDecoder().decode(saved.files![`xl/worksheets/${sheet}.xml`].content);
    expect(xml).toMatch(/<printOptions [^>]+\/>\s*<pageMargins [^>]+\/>\s*<pageSetup /);
  }
  expect(
    fromSheetJSWithRules(saved).file.sheets.map(({ printSettings }) => printSettings?.appearance),
  ).toEqual([centered, grid]);

  const worksheet = parsed.files!['xl/worksheets/sheet2.xml'];
  const xml = new TextDecoder().decode(worksheet.content);
  const edit = (replacement: string) => {
    worksheet.content = new TextEncoder().encode(
      xml.replace(/<printOptions [^>]*\/>/, replacement),
    );
    return fromSheetJSWithRules(parsed);
  };
  for (const element of ['<printOptions/>', '<printOptions gridLines="true" gridLinesSet="0"/>'])
    expect(edit(element).file.sheets[1].printSettings?.appearance).toEqual({
      ...grid,
      gridLines: false,
    });
  for (const element of [
    '<printOptions gridLines="yes"/>',
    '<printOptions unsupported="1"/>',
    '<printOptions headings="1"/><printOptions headings="0"/>',
  ]) {
    const converted = edit(element);
    expect(converted.file.sheets[1].printSettings?.appearance).toBeUndefined();
    expect(converted.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_PRINT_OPTIONS_DROPPED', action: 'dropped' }),
    );
  }

  const optionsOnly = createWorkbookFile({ sheets: [{ name: 'Appearance' }] });
  optionsOnly.sheets[0].printSettings = { appearance: centered };
  const output = writeXlsx(optionsOnly, XLSX, { unsupported: 'strict' });
  const reopened = fromSheetJSWithRules(XLSX.read(output.bytes, { bookFiles: true }), {
    unsupported: 'strict',
  });
  expect(reopened.file.sheets[0].printSettings).toEqual({ appearance: centered });
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, {
        bookType: 'xlsx',
        type: 'array',
        compression: true,
      }),
  };
  expect(() => writeXlsx(optionsOnly, compressed, { unsupported: 'strict' })).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});

it('maps worksheet print captions and checks the raw header and footer before XLSX round trips', () => {
  const source = readFileSync('benchmarks/xlsx-print-header-footer-2026-12-20/source.xlsx');
  const parsed: SheetJSWorkbook = XLSX.read(source, { bookFiles: true });
  const { file } = fromSheetJSWithRules(parsed, { unsupported: 'strict' });
  const header = { left: 'Sales && Support', center: '&A', right: 'Internal <Copy>' };
  const footer = { left: 'Verified', right: 'Page &P of &N' };
  expect(file.sheets[0].printSettings?.headerFooter).toEqual({
    header,
    footer,
    scaleWithDoc: false,
  });
  const saved: SheetJSWorkbook = XLSX.read(writeXlsx(file, XLSX).bytes, { bookFiles: true });
  const raw = new TextDecoder().decode(saved.files!['xl/worksheets/sheet1.xml'].content);
  expect(raw).toMatch(/<pageSetup [^>]+\/><headerFooter [^>]+>.*<\/headerFooter><rowBreaks /);
  expect(raw).toContain('Sales &amp;&amp; Support&amp;C&amp;A&amp;RInternal &lt;Copy&gt;');
  expect(
    fromSheetJSWithRules(saved, { unsupported: 'strict' }).file.sheets[0].printSettings
      ?.headerFooter,
  ).toEqual({ header, footer, scaleWithDoc: false });
  const calc = readFileSync('benchmarks/xlsx-print-header-footer-2026-12-20/edited-calc.xlsx');
  const calcRoundTrip = fromSheetJSWithRules(XLSX.read(calc, { bookFiles: true }));
  expect(calcRoundTrip.file.sheets[0].printSettings?.headerFooter).toEqual({
    header: { ...header, right: 'Approved <Q4>' },
    footer,
  });
  expect(calcRoundTrip.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_PRINT_HEADER_FOOTER_FONT_APPROXIMATED',
      action: 'approximated',
    }),
  );

  const part = parsed.files!['xl/worksheets/sheet1.xml'];
  const xml = new TextDecoder().decode(part.content);
  const edit = (changed: string) => {
    expect(changed).not.toEqual(xml);
    part.content = new TextEncoder().encode(changed);
    return fromSheetJSWithRules(parsed);
  };
  const styled = edit(xml.replace('Sales ', '&amp;&quot;Calibri&quot;Sales '));
  expect(styled.file.sheets[0].printSettings?.headerFooter).toEqual({
    header,
    footer,
    scaleWithDoc: false,
  });
  expect(styled.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_PRINT_HEADER_FOOTER_FONT_APPROXIMATED',
      action: 'approximated',
    }),
  );
  for (const changed of [
    xml.replace('Internal', '&amp;FInternal'),
    xml.replace('Page &amp;P', 'Page &amp;P+2'),
    xml.replace('<headerFooter ', '<headerFooter differentFirst="yes" '),
    xml.replace('</oddFooter>', '</oddFooter><oddFooter/>'),
    xml.replace('</oddFooter>', '&#10;</oddFooter>'),
    xml.replace('</headerFooter>', '</headerFooter><legacyDrawingHF/>'),
    xml.replace('Internal', '&#38;#xG;Internal'),
  ]) {
    const mapped = edit(changed);
    expect(mapped.file.sheets[0].printSettings?.headerFooter).toBeUndefined();
    expect(mapped.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_PRINT_HEADER_FOOTER_DROPPED', action: 'dropped' }),
    );
  }

  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
  };
  expect(() => writeXlsx(file, compressed, { unsupported: 'strict' })).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});

it('round-trips first-page and even-page print text including an intentional blank band', () => {
  const bytes = readFileSync('benchmarks/xlsx-print-page-variants-2026-12-20/source.xlsx');
  const parsed: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  const strict = { unsupported: 'strict' } as const;
  const { file } = fromSheetJSWithRules(parsed, strict);
  const bands = {
    header: { center: 'Dispatch report' },
    footer: { right: 'Page &P of &N' },
    first: {
      enabled: true,
      header: { left: 'Start && confirm' },
      footer: { right: 'Opening &P of &N' },
    },
    even: { enabled: true, header: { right: 'Handoff &A' } },
  };
  expect(file.sheets[0].printSettings?.headerFooter).toEqual(bands);
  const saved: SheetJSWorkbook = XLSX.read(writeXlsx(file, XLSX, strict).bytes, {
    bookFiles: true,
  });
  expect(new TextDecoder().decode(saved.files!['xl/worksheets/sheet1.xml'].content)).toMatch(
    /<evenHeader>[^<]+<\/evenHeader><evenFooter\/><firstHeader>/,
  );
  expect(fromSheetJSWithRules(saved, strict).file.sheets[0].printSettings?.headerFooter).toEqual(
    bands,
  );

  const part = parsed.files!['xl/worksheets/sheet1.xml'];
  const source = new TextDecoder().decode(part.content);
  const edit = (xml: string) => {
    expect(xml).not.toEqual(source);
    part.content = new TextEncoder().encode(xml);
    return fromSheetJSWithRules(parsed);
  };
  const inactive = edit(source.replace('differentOddEven="1"', 'differentOddEven="0"'));
  expect(inactive.file.sheets[0].printSettings?.headerFooter).toEqual({
    ...bands,
    even: { ...bands.even, enabled: false },
  });
  const inactiveSaved = XLSX.read(writeXlsx(inactive.file, XLSX, strict).bytes, {
    bookFiles: true,
  });
  expect(
    fromSheetJSWithRules(inactiveSaved, strict).file.sheets[0].printSettings?.headerFooter,
  ).toEqual(inactive.file.sheets[0].printSettings?.headerFooter);

  const unspecified = edit(source.replace(/<evenFooter(?:\s*\/>|><\/evenFooter>)/, ''));
  expect(unspecified.file.sheets[0].printSettings?.headerFooter?.even).toEqual(bands.even);
  expect(unspecified.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_EVEN_BAND_APPROXIMATED', action: 'approximated' }),
  );
  expect(() => fromSheetJSWithRules(parsed, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
  const calc = readFileSync('benchmarks/xlsx-print-page-variants-2026-12-20/edited-calc.xlsx');
  const converted = fromSheetJSWithRules(XLSX.read(calc, { bookFiles: true }));
  expect(converted.file.sheets[0].printSettings?.headerFooter).toEqual({
    ...bands,
    first: { ...bands.first, header: { left: 'Release &A' } },
  });
  expect(converted.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_PRINT_HEADER_FOOTER_FONT_APPROXIMATED',
      action: 'approximated',
    }),
  );
});

it('round-trips the explicit first page number and respects automatic numbering', () => {
  const bytes = readFileSync('benchmarks/xlsx-print-start-number-2026-12-20/source.xlsx');
  const parsed: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  const strict = { unsupported: 'strict' } as const;
  const { file } = fromSheetJSWithRules(parsed, strict);
  expect(file.sheets[0].printSettings?.firstPageNumber).toBe(6);
  const calc = readFileSync('benchmarks/xlsx-print-start-number-2026-12-20/edited-calc.xlsx');
  expect(
    fromSheetJSWithRules(XLSX.read(calc, { bookFiles: true })).file.sheets[0].printSettings,
  ).toMatchObject({ firstPageNumber: 11 });

  const part = parsed.files!['xl/worksheets/sheet1.xml'];
  const source = new TextDecoder().decode(part.content);
  const edit = (xml: string) => {
    expect(xml).not.toEqual(source);
    part.content = new TextEncoder().encode(xml);
    return fromSheetJSWithRules(parsed);
  };
  for (const value of [0, 4294967295]) {
    const native = edit(source.replace('firstPageNumber="6"', `firstPageNumber="${value}"`)).file;
    expect(native.sheets[0].printSettings?.firstPageNumber).toBe(value);
    const saved: SheetJSWorkbook = XLSX.read(writeXlsx(native, XLSX, strict).bytes, {
      bookFiles: true,
    });
    const xml = new TextDecoder().decode(saved.files!['xl/worksheets/sheet1.xml'].content);
    expect(xml).toContain(`firstPageNumber="${value}" useFirstPageNumber="1"`);
    expect(fromSheetJSWithRules(saved, strict).file.sheets[0].printSettings?.firstPageNumber).toBe(
      value,
    );
  }
  for (const flag of ['useFirstPageNumber="0"', '']) {
    const automatic = edit(source.replace('useFirstPageNumber="1"', flag));
    expect(automatic.file.sheets[0].printSettings?.firstPageNumber).toBeUndefined();
    expect(
      automatic.report.issues.some(({ code }) => code === 'XLSX_PRINT_PAGE_SETUP_DROPPED'),
    ).toBe(false);
  }
  expect(
    edit(source.replace('firstPageNumber="6"', '')).file.sheets[0].printSettings?.firstPageNumber,
  ).toBe(1);
  for (const change of [
    source.replace('firstPageNumber="6"', 'firstPageNumber="-1"'),
    source.replace('firstPageNumber="6"', 'firstPageNumber="1.5"'),
    source.replace('firstPageNumber="6"', 'firstPageNumber="4294967296"'),
    source.replace('useFirstPageNumber="1"', 'useFirstPageNumber="maybe"'),
  ]) {
    const converted = edit(change);
    expect(converted.file.sheets[0].printSettings?.firstPageNumber).toBeUndefined();
    expect(converted.report.issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_PRINT_PAGE_SETUP_DROPPED', action: 'dropped' }),
    );
  }

  const numberOnly = createWorkbookFile({ sheets: [{ name: 'Start' }] });
  numberOnly.sheets[0].printSettings = { firstPageNumber: 0 };
  expect(toSheetJS(numberOnly).report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_SETTINGS_NOT_EXPORTED', action: 'dropped' }),
  );
  const saved = writeXlsx(numberOnly, XLSX, strict);
  expect(
    fromSheetJSWithRules(XLSX.read(saved.bytes, { bookFiles: true }), strict).file.sheets[0]
      .printSettings,
  ).toMatchObject({ firstPageNumber: 0 });
  const compressed = {
    ...XLSX,
    write: (workbook: XLSX.WorkBook) =>
      XLSX.write(workbook, {
        type: 'array',
        bookType: 'xlsx',
        compression: true,
      }),
  };
  expect(() => writeXlsx(numberOnly, compressed, strict)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});

it('ignores nested print lookalikes and groups layout losses when worksheet binding is unavailable', () => {
  const bytes = readFileSync('benchmarks/xlsx-print-layout-2026-12-05/source.xlsx');
  const edit = (book: SheetJSWorkbook, part: string, mutate: (xml: string) => string) => {
    const entry = book.files![part];
    entry.content = new TextEncoder().encode(mutate(new TextDecoder().decode(entry.content)));
  };
  const nested: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  edit(nested, 'xl/worksheets/sheet3.xml', (xml) =>
    xml
      .replace(/<pageMargins[^>]*\/>/, '')
      .replace(/<printOptions[^>]*\/>/, '')
      .replace(
        '</worksheet>',
        '<customProperties><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/><printOptions headings="1"/><pageSetup paperSize="9"/><headerFooter><oddHeader>Fake</oddHeader></headerFooter></customProperties></worksheet>',
      ),
  );
  const { file, report } = fromSheetJSWithRules(nested);
  expect(
    report.issues.some(
      (issue) => issue.feature === 'worksheet-print' && issue.sheetId === file.sheets[2].id,
    ),
  ).toBe(false);
  expect(file.sheets[2].printSettings).toBeUndefined();

  const unbound: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  edit(unbound, 'xl/_rels/workbook.xml.rels', (xml) =>
    xml.replace('worksheets/sheet2.xml', 'worksheets/sheet1.xml'),
  );
  expect(fromSheetJSWithRules(unbound).report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_PRINT_PAGE_SETUP_DROPPED',
      sheetId: undefined,
      count: 2,
    }),
  );
  const partial: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  edit(partial, 'xl/worksheets/sheet1.xml', (xml) =>
    xml.replace(
      '<brk id="11" min="0" max="16383" man="1"/>',
      '<brk id="11" min="0" max="1" man="1"/>',
    ),
  );
  const scoped = fromSheetJSWithRules(partial);
  expect(scoped.file.sheets[0].printSettings?.rowBreaks).toBeUndefined();
  expect(scoped.file.sheets[0].printSettings?.columnBreaks).toEqual([2]);
  expect(scoped.report.issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_PRINT_PAGE_BREAKS_DROPPED' }),
  );
  const oversized: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
  edit(oversized, 'xl/worksheets/sheet3.xml', (xml) =>
    xml.replace(
      '</worksheet>',
      `<headerFooter><oddHeader>${'x'.repeat(256 * 1024)}</oddHeader></headerFooter></worksheet>`,
    ),
  );
  const bounded = fromSheetJSWithRules(oversized);
  expect(bounded.report.issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_PRINT_INSPECTION_INCOMPLETE',
      sheetId: bounded.file.sheets[2].id,
      count: 1,
    }),
  );
});

it('imports independently authored decimal rules and discloses every incompatible rule', async () => {
  const bytes = readFileSync('benchmarks/xlsx-decimal-validation.openpyxl.xlsx');
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(
    '16302e5ebeafd74ca88eeae0a0a719bc0ba0a40fe231d525b8d479abd63cb8fe',
  );
  const parsed = XLSX.read(bytes, { bookFiles: true, sheetStubs: true });
  const conversion = fromSheetJSWithValidation(parsed);
  const validationIssues = conversion.report.issues.filter(
    ({ feature }) => feature === 'data-validation',
  );
  expect(validationIssues.map(({ code, count }) => [code, count])).toEqual([
    ['XLSX_DECIMAL_VALIDATION_IMPORTED', 3],
    ['XLSX_VALIDATION_MESSAGES_DROPPED', 1],
    ['DATA_VALIDATION_UNSUPPORTED', 4],
    ['DATA_VALIDATION_UNSUPPORTED', 2],
  ]);
  expect(() => fromSheetJSWithValidation(parsed, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
  expect(fromSheetJS(parsed).file.schemaVersion).toBe(3);
  expect(fromSheetJSWithValidation(XLSX.read(bytes)).file.schemaVersion).toBe(3);
  const withoutFormulaInputs = fromSheetJSWithValidation(
    XLSX.read(bytes, { bookFiles: true, cellFormula: false }),
  );
  expect(
    withoutFormulaInputs.report.issues
      .filter(({ feature }) => feature === 'data-validation')
      .map(({ code, count }) => [code, count]),
  ).toEqual(validationIssues.map(({ code, count }) => [code, count]));
  const file = conversion.file;
  expect(file.schemaVersion).toBe(4);
  if (file.schemaVersion !== 4) throw new Error('Expected native validation');
  expect(file.sheets[0].rows.nextId).toBe(102);
  expect(file.sheets[1].rows.nextId).toBe(100);
  const book = await createWorkbook();
  try {
    await book.importJSON(file);
    const [data, other] = book.getSheets();
    expect(await data.range('A1:F1').getValues()).toEqual([[5, -2, 42, 6, 9, 20]]);
    expect(await other.getValidationRules()).toEqual([]);
    expect(await data.getValidationRules()).toEqual(file.sheets[0].validation);
    await expect(data.range('A102').setValues([[-1]])).rejects.toMatchObject({
      code: 'VALIDATION_REJECTED',
    });
    await expect(data.range('B1').setValues([[-3]])).rejects.toMatchObject({
      code: 'VALIDATION_WARNING',
    });
    await expect(data.range('E1').setValues([[-3]])).rejects.toMatchObject({
      code: 'VALIDATION_REJECTED',
    });
    await data.range('C1').setValues([[1]]);
    expect(await data.range('B1:C1').getValues()).toEqual([[-2, 1]]);
  } finally {
    book.dispose();
  }
});

it('keeps validation as a reported loss when XML ownership or structure is ambiguous', () => {
  const bytes = readFileSync('benchmarks/xlsx-decimal-validation.openpyxl.xlsx');
  const mutations: [string, (xml: string) => string][] = [
    [
      'xl/worksheets/sheet1.xml',
      (xml) => xml.replace('<dataValidations count="7">', '<dataValidations count="6">'),
    ],
    [
      'xl/worksheets/sheet1.xml',
      (xml) =>
        xml.replace(
          '<dataValidations count="7">',
          '<dataValidations xmlns="urn:foreign" count="7">',
        ),
    ],
    ['xl/worksheets/sheet1.xml', (xml) => xml.replace('</dataValidations>', '</dataValidaTions>')],
    ['xl/worksheets/sheet1.xml', (xml) => xml.replace('sqref="F1"', 'sqref="NamedRange"')],
    [
      'xl/_rels/workbook.xml.rels',
      (xml) => xml.replace('worksheets/sheet2.xml', 'worksheets/sheet1.xml'),
    ],
  ];
  for (const [path, change] of mutations) {
    const source: SheetJSWorkbook = XLSX.read(bytes, { bookFiles: true });
    const part = source.files![path];
    const xml = new TextDecoder().decode(part.content);
    const changed = change(xml);
    expect(changed).not.toBe(xml);
    part.content = new TextEncoder().encode(changed);
    const converted = fromSheetJSWithValidation(source);
    expect(converted.file.schemaVersion).toBe(3);
    expect(
      converted.report.issues
        .filter(({ feature }) => feature === 'data-validation')
        .reduce((sum, issue) => sum + issue.count!, 0),
    ).toBe(9);
  }
});

it('writes verifiable frozen panes while keeping direct SheetJS export conservative', async () => {
  const book = await createWorkbook({
    sheets: [
      { name: 'Rows', rows: 100, columns: 26 },
      { name: 'Columns', rows: 100, columns: 26 },
      { name: 'Both', rows: 100, columns: 26 },
    ],
  });
  try {
    const sheets = book.getSheets();
    await sheets[0].setFreeze(4, 0);
    await sheets[1].setFreeze(0, 3);
    await sheets[2].setFreeze(3, 2);
    await sheets[0].range('A1').setValues([[42]]);
    const file = await book.toJSON();
    expect(() => toSheetJS(file, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const result = writeXlsx(file, XLSX, { unsupported: 'strict' });
    expect(result.report.issues.some((issue) => issue.code === 'VIEW_NOT_EXPORTED')).toBe(false);
    const parsed = XLSX.read(result.bytes, { type: 'array', bookFiles: true });
    const imported = fromSheetJS(parsed);
    expect(imported.file.sheets.map((sheet) => sheet.freeze)).toEqual([
      { rows: 4, columns: 0 },
      { rows: 0, columns: 3 },
      { rows: 3, columns: 2 },
    ]);
    expect(
      imported.report.issues.some((issue) => issue.code === 'WORKSHEET_PANE_UNSUPPORTED'),
    ).toBe(false);
    const oversized = { ...XLSX, write: () => new Uint8Array(20 * 1024 * 1024 + 1) };
    expect(
      writeXlsx(file, oversized).report.issues.some((issue) => issue.code === 'VIEW_NOT_EXPORTED'),
    ).toBe(true);
    expect(() => writeXlsx(file, oversized, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const largeThenCompressed = {
      ...XLSX,
      write: (workbook: XLSX.WorkBook, options: { compression?: boolean }) =>
        options.compression
          ? XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true })
          : new Uint8Array(20 * 1024 * 1024 + 1),
    };
    const fallback = writeXlsx(file, largeThenCompressed);
    expect(fallback.bytes.byteLength).toBeLessThan(20 * 1024 * 1024);
    expect(fallback.report).toEqual(toSheetJS(file).report);
    expect(fallback.report.issues.some((issue) => issue.code === 'VIEW_NOT_EXPORTED')).toBe(true);
    const fallbackWorkbook = XLSX.read(fallback.bytes, { type: 'array' });
    expect(fallbackWorkbook.SheetNames).toEqual(['Rows', 'Columns', 'Both']);
    expect(fallbackWorkbook.Sheets.Rows.A1.v).toBe(42);
    const withoutFreeze = structuredClone(file);
    for (const sheet of withoutFreeze.sheets) sheet.freeze = { rows: 0, columns: 0 };
    const strictCompressed = writeXlsx(withoutFreeze, largeThenCompressed, {
      unsupported: 'strict',
    });
    expect(strictCompressed.report.issues).toEqual([]);
    expect(XLSX.read(strictCompressed.bytes, { type: 'array' }).Sheets.Rows.A1.v).toBe(42);
    await sheets[0].setFilter({ column: 0, query: '42' });
    const withReport = structuredClone(await book.toJSON());
    withReport.extensions['opensheet.importReport'] = {
      adapterVersion: 'test',
      sourceFormat: 'SheetJS',
      summary: { exact: 0, approximated: 0, dropped: 200, blocked: 0 },
      issues: Array.from({ length: 200 }, (_, i) => ({
        code: `PRIOR_${i}`,
        feature: 'test',
        message: 'Prior loss',
        action: 'dropped',
        severity: 'warning',
      })),
      omittedIssueOccurrences: 0,
    };
    expect(writeXlsx(withReport, largeThenCompressed).report).toEqual(toSheetJS(withReport).report);
    const compressed = {
      ...XLSX,
      write: (workbook: XLSX.WorkBook) =>
        XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true }),
    };
    expect(
      writeXlsx(file, compressed).report.issues.some((issue) => issue.code === 'VIEW_NOT_EXPORTED'),
    ).toBe(true);
    await sheets[0].setFreeze(100, 0);
    const boundary = await book.toJSON();
    expect(
      writeXlsx(boundary, XLSX).report.issues.some((issue) => issue.code === 'VIEW_NOT_EXPORTED'),
    ).toBe(true);
    expect(() => writeXlsx(boundary, XLSX, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
  } finally {
    await book.deleteStorage();
  }
});

it('restores exported freeze boundaries after an independent LibreOffice save', () => {
  const input = XLSX.read(
    readFileSync('benchmarks/xlsx-freeze-export-reader-2026-11-12.saved.xlsx'),
    {
      type: 'buffer',
      bookFiles: true,
      sheetStubs: true,
    },
  );
  const result = fromSheetJS(input);
  expect(result.file.sheets.map((sheet) => [sheet.name, sheet.freeze])).toEqual([
    ['Rows', { rows: 4, columns: 0 }],
    ['Columns', { rows: 0, columns: 3 }],
    ["Both '中' &", { rows: 3, columns: 2 }],
    ['Unfrozen', { rows: 0, columns: 0 }],
  ]);
  expect(result.report.issues).not.toContainEqual(
    expect.objectContaining({ code: 'WORKSHEET_PANE_UNSUPPORTED' }),
  );
  expect(result.report.issues).toContainEqual(
    expect.objectContaining({ code: 'WORKSHEET_ACTIVE_TAB_DROPPED' }),
  );
  expect(result.report.issues).toContainEqual(
    expect.objectContaining({ code: 'WORKSHEET_SELECTION_DROPPED' }),
  );
  expect(() => fromSheetJS(input, { unsupported: 'strict' })).toThrow(
    'Strict compatibility check failed',
  );
});

it('reports unpaired surrogates in XLSX text and names while preserving valid pairs', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Bad\uD800', rows: 8, columns: 1 }] });
  try {
    const sheet = book.getSheets()[0];
    await sheet.range('A1:A3').setValues([['\uD800'], ['\uDC00'], ['🙂']]);
    await sheet.range('A4').setNote('note\uD800');
    await sheet.range('A5').setLink({ target: 'https://example.com/', tooltip: 'tip\uDC00' });
    await sheet.range('A6').setFormulas([['"\uD800"']]);
    await sheet.range('A7').setStyle({ numberFormat: '0"\uD800"' });
    await sheet.range('A8').setValues([['\uFFFE']]);
    const file = await book.toJSON();
    const { bytes, report } = writeXlsx(file, XLSX);
    expect(report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ code: 'XLSX_UNPAIRED_SURROGATE_SHEET_NAME', count: 1 }),
        expect.objectContaining({ code: 'XLSX_UNPAIRED_SURROGATE_TEXT', count: 6, address: 'A1' }),
        expect.objectContaining({
          code: 'XLSX_CONTROL_TEXT_INTEROP',
          count: 1,
          address: 'A8',
          message: expect.stringContaining('replace Unicode noncharacters'),
        }),
      ]),
    );
    expect(() => writeXlsx(file, XLSX, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const parsed = XLSX.read(bytes, { type: 'array' });
    const output = parsed.Sheets[parsed.SheetNames[0]];
    expect(parsed.SheetNames[0]).not.toBe('Bad\uD800');
    expect(output.A1.v).toBe('�');
    expect(output.A2.v).toBe('�');
    expect(output.A3.v).toBe('🙂');
    expect(output.A4.c[0].t).toBe('note�');
    expect(output.A5.l.Tooltip).toBe('tip�');
    expect(output.A6.f).toBe('"�"');
    expect(output.A8.v).toBe('�');
    const validBook = await createWorkbook({ sheets: [{ name: 'Valid🙂', rows: 1, columns: 1 }] });
    try {
      await validBook
        .getSheets()[0]
        .range('A1')
        .setValues([['🙂']]);
      const validFile = await validBook.toJSON();
      expect(() => writeXlsx(validFile, XLSX, { unsupported: 'strict' })).not.toThrow();
      await validBook
        .getSheets()[0]
        .range('A1')
        .setValues([['\uD800']]);
      const unsupportedFile = await validBook.toJSON();
      try {
        writeXlsx(unsupportedFile, XLSX, { unsupported: 'strict' });
        throw new Error('Expected strict export to fail');
      } catch (error) {
        expect(error).toMatchObject({
          code: 'UNSUPPORTED_FEATURE',
          details: {
            issues: expect.arrayContaining([
              expect.objectContaining({ code: 'XLSX_UNPAIRED_SURROGATE_TEXT' }),
            ]),
          },
        });
      }
      expect(writeXlsx(validFile, XLSX).report.issues).not.toEqual(
        expect.arrayContaining([
          expect.objectContaining({ code: expect.stringContaining('UNPAIRED_SURROGATE') }),
        ]),
      );
    } finally {
      await validBook.deleteStorage();
    }
  } finally {
    await book.deleteStorage();
  }
});

it('reports literal XLSX escape-shaped text that the SheetJS reader changes', async () => {
  const book = await createWorkbook({ sheets: [{ name: '_x0041_', rows: 20, columns: 5 }] });
  try {
    const sheet = book.getSheets()[0];
    await sheet.range('A1:A3').setValues([['_x0041_'], ['note'], ['link']]);
    await sheet.range('A2').setNote('note _x0041_');
    await sheet.range('A3').setLink({ target: 'https://example.com/_x0041_' });
    await sheet.range('A4').setFormulas([['"_x0041_"']]);
    await sheet.range('A5').setValues([['_xZZZZ_']]);
    await sheet.range('A6:A8').setValues([['before\0after'], ['before\rafter'], ['line\nfeed']]);
    await sheet.range('A9').setValues([['tooltip']]);
    await sheet.range('A9').setLink({ target: 'https://example.com/', tooltip: 'before\rafter' });
    await sheet.range('A10').setLink({ target: 'https://example.com/', tooltip: 'tip _x0041_' });
    const file = await book.toJSON();
    const result = writeXlsx(file, XLSX);
    expect(result.report.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ code: 'XLSX_ESCAPE_SHEET_NAME_INTEROP', count: 1 }),
        expect.objectContaining({ code: 'XLSX_ESCAPE_TEXT_INTEROP', count: 4, address: 'A1' }),
        expect.objectContaining({ code: 'XLSX_CONTROL_TEXT_INTEROP', count: 3, address: 'A6' }),
      ]),
    );
    expect(() => writeXlsx(file, XLSX, { unsupported: 'strict' })).toThrow(
      'Strict compatibility check failed',
    );
    const parsed = XLSX.read(result.bytes, { type: 'array' });
    expect(parsed.SheetNames).toEqual(['A']);
    const output = parsed.Sheets.A;
    expect(output.A1.v).toBe('A');
    expect(output.A2.c[0].t).toBe('note A');
    expect(output.A3.l.Target).toBe('https://example.com/A');
    expect(output.A4.f).toBe('"A"');
    expect(output.A5.v).toBe('_xZZZZ_');
    expect(output.A9.l.Tooltip).toBe('before_x000d_after');
    expect(output.A10.l.Tooltip).toBe('tip _x0041_');
  } finally {
    await book.deleteStorage();
  }
});
