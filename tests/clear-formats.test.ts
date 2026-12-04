import { expect, it } from 'vitest';
import { createWorkbook } from '@opensheetjs/core';
import { fromSheetJS } from '@opensheetjs/adapter-sheetjs';

it('removes a legacy per-cell number format and refreshes a display-based filter', async () => {
  const book = await createWorkbook();
  try {
    const { file } = fromSheetJS({
      SheetNames: ['Amounts'],
      Sheets: {
        Amounts: {
          '!ref': 'A1:B2',
          A1: { t: 's', v: 'Amount' },
          A2: { t: 'n', v: 12, z: '0.00' },
          B2: { t: 'n', f: 'A2*2' },
        },
      },
    });
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    const amount = sheet.range('A2');
    await amount.setStyle({ bold: true });
    await amount.setNote('');
    await sheet.setFilter({ column: 0, query: '12.00' });
    expect(await amount.getDisplayValues()).toEqual([['12.00']]);
    expect((await book.getCell(sheet.id, 1, 0))?.numberFormat).toBe('0.00');
    expect(book.filteredRows(sheet.id)).not.toContain(1);

    await amount.clearFormats();
    expect(await amount.getDisplayValues()).toEqual([['12']]);
    expect(await sheet.range('A2:B2').getValues()).toEqual([[12, 24]]);
    expect(await amount.getNotes()).toEqual([['']]);
    expect(book.filteredRows(sheet.id)).toContain(1);
    await book.undo();
    expect(await amount.getDisplayValues()).toEqual([['12.00']]);
    expect(book.filteredRows(sheet.id)).not.toContain(1);
    await book.redo();
    expect(await amount.getDisplayValues()).toEqual([['12']]);
    expect(book.filteredRows(sheet.id)).toContain(1);
  } finally {
    await book.deleteStorage();
  }
});

it('rejects partial merges and preserves redo after an unchanged clear', async () => {
  const book = await createWorkbook();
  try {
    const [sheet] = book.getSheets();
    const merged = sheet.range('A1:B1');
    await merged.merge();
    await merged.setStyle({ strike: true });
    const revision = book.revision;
    await expect(sheet.range('A1').clearFormats()).rejects.toMatchObject({ code: 'INVALID_RANGE' });
    expect(book.revision).toBe(revision);
    expect(await sheet.getConditionalStyles('A1')).toEqual([{ strike: true }]);

    await merged.clearFormats();
    expect(await book.getCell(sheet.id, 0, 0)).toBeUndefined();
    expect(book.sheetData(sheet.id).merges).toEqual([merged.bounds]);
    await book.undo();
    const undone = book.revision;
    await expect(sheet.range('A2:B2').clearFormats()).resolves.toBeUndefined();
    expect(book.revision).toBe(undone);
    expect(await book.redo()).toBe(true);
    expect(await sheet.getConditionalStyles('A1')).toEqual([{}]);
  } finally {
    await book.deleteStorage();
  }
});

it('clears staged formats and keeps formats set by later commands in the batch', async () => {
  const book = await createWorkbook();
  try {
    const [sheet] = book.getSheets();
    await book.transaction({}, async (tx) => {
      const [staged] = tx.getSheets();
      await staged.range('A66:A67').setStyle({ bold: true, numberFormat: '0.00' });
      await staged.range('A66:A67').clearFormats();
      await staged.range('A67').setStyle({ italic: true });
    });
    expect(await book.getCell(sheet.id, 65, 0)).toBeUndefined();
    expect(await sheet.getConditionalStyles('A67')).toEqual([{ italic: true }]);
    await book.undo();
    expect(await book.getCell(sheet.id, 66, 0)).toBeUndefined();
  } finally {
    await book.deleteStorage();
  }
});

it('removes requested style properties without mutating shared styles or creating blank cells', async () => {
  const book = await createWorkbook();
  try {
    const { file } = fromSheetJS({
      SheetNames: ['Amounts'],
      Sheets: {
        Amounts: { '!ref': 'A1:B1', A1: { t: 'n', v: 12, z: '0.00' }, B1: { t: 'n', v: 6 } },
      },
    });
    await book.importJSON(file);
    const [sheet] = book.getSheets();
    const style = { bold: true, border: true, borderColor: '#112233' };
    await sheet.range('A1:B1').setStyle(style);
    const before = book.revision;
    await expect(sheet.range('A1').clearFormats({ properties: [] })).rejects.toMatchObject({
      code: 'INVALID_ARGUMENT',
    });
    expect(book.revision).toBe(before);
    await sheet.range('A1:A65').clearFormats({ properties: ['border', 'borderColor'] });
    expect(await sheet.getConditionalStyles('A1:B1')).toEqual([{ bold: true }, style]);
    expect(await sheet.range('A1').getDisplayValues()).toEqual([['12.00']]);
    expect(await book.getCell(sheet.id, 64, 0)).toBeUndefined();
    await sheet.range('A1').clearFormats({ properties: ['numberFormat'] });
    expect(await sheet.range('A1').getDisplayValues()).toEqual([['12']]);
    await book.undo();
    const undone = book.revision;
    await expect(
      sheet.range('A1:A65').clearFormats({ properties: ['border', 'borderColor'] }),
    ).resolves.toBeUndefined();
    expect(book.revision).toBe(undone);
    expect(await book.redo()).toBe(true);
    expect(await sheet.getConditionalStyles('A1:B1')).toEqual([{ bold: true }, style]);
    expect(await sheet.range('A1').getDisplayValues()).toEqual([['12']]);
  } finally {
    await book.deleteStorage();
  }
});
