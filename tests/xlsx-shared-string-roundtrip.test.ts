import { it, expect } from 'vitest';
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
