import { it, expect } from 'vitest';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { createWorkbook, FileReader } from '@opensheetjs/core';
import {
  fromSheetJS,
  writeXlsx,
  type SheetJSWorkbook,
  type XlsxWriter,
} from '@opensheetjs/adapter-sheetjs';

const examples = [
  'ordinary & text',
  '&amp; &lt; &gt; &apos; &quot;',
  'Al?&+d9d-hMtmrk0}X%H7&#F;h_&}*C(',
  '&#65; &#x41; &#x1F642; &#000;',
  '東京🙂 & text',
  '=SUM(1,2) &amp;',
];
const fixtureBase = '../benchmarks/xlsx-literal-entities-openpyxl-2026-12-03';
const fixtureBytes = readFileSync(new URL(`${fixtureBase}.xlsx`, import.meta.url));
const reference = JSON.parse(readFileSync(new URL(`${fixtureBase}.json`, import.meta.url), 'utf8'));

function fixtureValues(workbook: SheetJSWorkbook) {
  const converted = fromSheetJS(workbook);
  const reader = new FileReader(converted.file);
  try {
    return {
      values: reader.getSheetById(converted.file.sheets[0].id)!.range('A1:E2').getValues(),
      issues: converted.report.issues,
    };
  } finally {
    reader.dispose();
  }
}

function changeWorksheet(edit: (xml: string) => string) {
  const archive = XLSX.CFB.read(new Uint8Array(fixtureBytes), { type: 'array' });
  const name = 'xl/worksheets/sheet1.xml';
  const index = archive.FullPaths.indexOf('Root Entry/' + name);
  const xml = new TextDecoder().decode(archive.FileIndex[index].content as Uint8Array);
  const amended = edit(xml);
  expect(amended).not.toBe(xml);
  XLSX.CFB.utils.cfb_add(archive, '/' + name, new TextEncoder().encode(amended));
  return XLSX.CFB.write(archive, { type: 'array', fileType: 'zip' });
}

for (const fallback of [false, true]) {
  it(`preserves literal XML-like text with ${fallback ? 'compressed fallback' : 'the ordinary writer'}`, async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Text', rows: 1, columns: 10 }] });
    try {
      await book.getSheets()[0].range('A1:F1').setValues([examples]);
      const file = await book.toJSON();
      const sharedStringFlags: Array<boolean | undefined> = [];
      const writer: XlsxWriter = {
        ...XLSX,
        write(input, options) {
          sharedStringFlags.push(options.bookSST);
          if (fallback && !options.compression) return new Uint8Array(20 * 1024 * 1024 + 1);
          return XLSX.write(input, options);
        },
      };
      const output = writeXlsx(file, writer, { unsupported: 'strict' });
      expect(sharedStringFlags).toEqual(fallback ? [true, true] : [true]);
      const workbook = XLSX.read(output.bytes, { type: 'array', bookFiles: true, dense: true });
      const imported = fromSheetJS(workbook);
      const reader = new FileReader(imported.file);
      try {
        expect(reader.getSheetById(imported.file.sheets[0].id)!.range('A1:F1').getValues()).toEqual(
          [examples],
        );
      } finally {
        reader.dispose();
      }
    } finally {
      book.dispose();
    }
  });
}

it('retains the ordinary serialization for text without an XML entity', async () => {
  const book = await createWorkbook();
  try {
    await book
      .getSheets()[0]
      .range('A1')
      .setValues([['ordinary & text']]);
    const output = writeXlsx(await book.toJSON(), XLSX, { unsupported: 'strict' });
    const workbook = XLSX.read(output.bytes, { type: 'array', bookFiles: true });
    expect(workbook.Sheets[workbook.SheetNames[0]].A1.v).toBe('ordinary & text');
    expect((workbook as SheetJSWorkbook).files?.['xl/sharedStrings.xml']).toBeUndefined();
  } finally {
    book.dispose();
  }
});

it('recovers the independently read literal values in sparse and dense workbooks', () => {
  expect(createHash('sha256').update(fixtureBytes).digest('hex')).toBe(reference.sha256);
  for (const dense of [false, true]) {
    const parsed = XLSX.read(fixtureBytes, { dense });
    expect(fixtureValues(parsed).values).not.toEqual(reference.values);
    const verified = XLSX.read(fixtureBytes, { bookFiles: true, dense });
    const { values, issues } = fixtureValues(verified);
    expect(values).toEqual(reference.values);
    expect(issues).toContainEqual(
      expect.objectContaining({ code: 'XLSX_ENTITY_TEXT_RECOVERED', count: 4, address: 'A1' }),
    );
    expect(issues.some(({ code }) => code === 'XLSX_ENTITY_TEXT_INSPECTION_INCOMPLETE')).toBe(
      false,
    );
  }
});

it('preserves a caller-modified value and reports the corroboration mismatch', () => {
  const workbook = XLSX.read(fixtureBytes, { bookFiles: true });
  workbook.Sheets[reference.sheet].A1.v = 'Caller override';
  const { values, issues } = fixtureValues(workbook);
  expect(values).toEqual([
    ['Caller override', ...reference.values[0].slice(1)],
    reference.values[1],
  ]);
  expect(issues).toContainEqual(
    expect.objectContaining({
      code: 'XLSX_ENTITY_TEXT_INSPECTION_INCOMPLETE',
      action: 'approximated',
    }),
  );
});

it('reports an ambiguous worksheet with a duplicate cell without rewriting its parsed values', () => {
  const bytes = changeWorksheet((xml) =>
    xml.replace('</row>', '<c r="A1" t="str"><v>Duplicate</v></c></row>'),
  );
  const workbook = XLSX.read(bytes, { bookFiles: true });
  const { values, issues } = fixtureValues(workbook);
  expect(values).toEqual(fixtureValues(XLSX.read(bytes)).values);
  expect(issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_ENTITY_TEXT_INSPECTION_INCOMPLETE' }),
  );
});

it('leaves formula caches to the existing formula policy and reports the unverified string', () => {
  const bytes = changeWorksheet((xml) =>
    xml.replace('<c r="A1" t="str"><v>', '<c r="A1" t="str"><f>"&amp;amp;"</f><v>'),
  );
  const workbook = XLSX.read(bytes, { bookFiles: true });
  const { values, issues } = fixtureValues(workbook);
  expect(values[0][0]).toBe('&amp;');
  expect(values[0].slice(1)).toEqual(reference.values[0].slice(1));
  expect(issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_ENTITY_TEXT_INSPECTION_INCOMPLETE' }),
  );
  expect(issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_ENTITY_TEXT_RECOVERED', count: 3, address: 'B1' }),
  );
});

it('does not classify an entity-like formula literal as a cached string', () => {
  const bytes = changeWorksheet((xml) =>
    xml.replace(
      '<c r="D1" t="str"><v>ordinary &amp; text</v></c>',
      '<c r="D1" t="str"><f>"&amp;amp;"</f></c>',
    ),
  );
  const { issues, values } = fixtureValues(XLSX.read(bytes, { bookFiles: true }));
  expect(values[0][3]).toBe('&amp;');
  expect(issues.some(({ code }) => code === 'XLSX_ENTITY_TEXT_INSPECTION_INCOMPLETE')).toBe(false);
});

it('warns when literal entity candidates sit outside the text inspection budget', () => {
  const bytes = changeWorksheet((xml) =>
    xml.replace('</worksheet>', '<!--' + ' '.repeat(4 * 1024 * 1024) + '--></worksheet>'),
  );
  const workbook = XLSX.read(bytes, { bookFiles: true });
  const { values, issues } = fixtureValues(workbook);
  expect(values).toEqual(fixtureValues(XLSX.read(bytes)).values);
  expect(issues).toContainEqual(
    expect.objectContaining({ code: 'XLSX_ENTITY_TEXT_INSPECTION_INCOMPLETE' }),
  );
  expect(() => fromSheetJS(workbook, { unsupported: 'strict' })).toThrowError(
    expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
  );
});
