import { expect, it } from 'vitest';
import { createWorkbook, openWorkbook, verifyBinary, type PrintSettings } from '@opensheetjs/core';
import { exportPrint } from '@opensheetjs/formats';
import { toSheetJS, writeXlsx } from '@opensheetjs/adapter-sheetjs';
import * as XLSX from 'xlsx';

const settings: PrintSettings = {
  paper: 'A5',
  orientation: 'landscape',
  pageOrder: 'downThenOver',
  scale: 75,
  firstPageNumber: 0,
  cellErrors: 'blank',
  blackAndWhite: true,
  headerFooter: { header: { left: 'Sample' }, footer: { right: '&P of &N' } },
  appearance: {
    gridLines: false,
    headings: true,
    horizontalCentered: true,
    verticalCentered: true,
  },
  margins: { top: 0.5, right: 0.25, bottom: 0.25, left: 0, header: 0.1 },
  range: { startRow: 0, endRow: 20, startColumn: 0, endColumn: 4 },
  repeatRows: [0, 1],
  repeatColumns: [0, 1],
  rowBreaks: [11],
  columnBreaks: [2],
};

it('round-trips worksheet print settings through history, reopen and native backups', async () => {
  let book = await createWorkbook({ sheets: [{ name: 'Report' }, { name: 'Control' }] });
  const [sheet, control] = book.getSheets();
  const sheetId = sheet.id;
  try {
    await expect(sheet.setPrintSettings({ paper: undefined })).resolves.toBeUndefined();
    await sheet.range('A1').setValues([['Header']]);
    await sheet.range('E22').setValues([['Outside print area']]);
    await sheet.setPrintSettings(settings);
    const read = sheet.getPrintSettings()!;
    read.range!.endRow = 22;
    read.margins!.left = 1.5;
    expect(sheet.getPrintSettings()).toEqual(settings);
    await expect(sheet.setPrintSettings({ ...settings, rowBreaks: [20] })).rejects.toMatchObject({
      code: 'INVALID_RANGE',
    });
    await expect(sheet.setPrintSettings({ repeatColumns: [0, 1] })).rejects.toMatchObject({
      code: 'INVALID_RANGE',
    });
    await expect(
      sheet.setPrintSettings({ blackAndWhite: 'false' } as unknown as PrintSettings),
    ).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
    expect(control.getPrintSettings()).toBeUndefined();

    await book.transaction({}, async (tx) => {
      const sheet = tx.getSheetById(sheetId)!;
      await sheet.insertRows(0, 2);
      await sheet.deleteColumns(1, 1);
    });
    const { columnBreaks, ...withoutColumnBreaks } = settings;
    expect(sheet.getPrintSettings()).toEqual({
      ...withoutColumnBreaks,
      range: { startRow: 2, endRow: 22, startColumn: 0, endColumn: 3 },
      repeatRows: [2, 3],
      rowBreaks: [13],
    });
    expect(await book.undo()).toBe(true);
    expect(await sheet.setPrintSettings({ ...settings, rowBreaks: [11, 11] })).toBeUndefined();
    expect(await book.redo()).toBe(true);
    expect(await book.undo()).toBe(true);

    const id = book.id;
    await book.close();
    book = await openWorkbook(id);
    expect(book.getSheetById(sheetId)!.getPrintSettings()).toEqual(settings);
    await book.verifyHistory();

    const native = await book.toNativeJSON();
    if (native.schemaVersion !== 3) throw new Error('Expected a worksheet-only workbook');
    expect(native.sheets[0].printSettings).toEqual(settings);
    const output = exportPrint(native, { sheetId });
    expect(output.report.pages).toBe(4);
    expect(output.text).not.toContain('Outside print area');
    expect(exportPrint(native, { sheetId, range: null }).text).toContain('Outside print area');
    expect(exportPrint(native, { sheetId, range: 'E22' }).report.pages).toBe(1);

    const issues = writeXlsx(native, XLSX).report.issues;
    expect(issues).toContainEqual(
      expect.objectContaining({
        code: 'XLSX_PRINT_SETTINGS_EXPORTED',
        action: 'preserved',
        sheetId,
      }),
    );
    expect(() => toSheetJS(native, { unsupported: 'strict' })).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_FEATURE' }),
    );
    expect(() => writeXlsx(native, XLSX, { unsupported: 'strict' })).not.toThrow();

    const pageLimits = { scale: { pagesWide: 2, pagesTall: 0 } };
    await book.getSheetById(control.id)!.setPrintSettings(pageLimits);
    const nativeWithFit = await book.toNativeJSON();
    const parts: BlobPart[] = [];
    for await (const part of book.streamBinary()) parts.push(part as BlobPart);
    const backup = new Blob(parts);
    await expect(verifyBinary(backup)).resolves.toMatchObject({ sheets: 2 });
    await book.verifyMigrationBackup(backup);
    const restored = await createWorkbook();
    try {
      await restored.importBinary(backup);
      expect(restored.getSheetById(sheetId)!.getPrintSettings()).toEqual(settings);
      expect(restored.getSheetById(control.id)?.getPrintSettings()).toEqual(pageLimits);
      await restored.importJSON(nativeWithFit);
      expect(restored.getSheetById(sheetId)!.getPrintSettings()).toEqual(settings);
      expect(restored.getSheetById(control.id)?.getPrintSettings()).toEqual(pageLimits);
      const corrupt = structuredClone(native);
      corrupt.sheets[0].printSettings!.range!.endRow = 999;
      await expect(restored.importJSON(corrupt)).rejects.toMatchObject({ code: 'INVALID_RANGE' });
      expect(restored.getSheetById(sheetId)!.getPrintSettings()).toEqual(settings);
      await restored.getSheetById(sheetId)!.deleteRows(0, 20);
      expect(restored.getSheetById(sheetId)!.getPrintSettings()).toEqual({
        paper: 'A5',
        orientation: 'landscape',
        pageOrder: 'downThenOver',
        scale: 75,
        firstPageNumber: 0,
        cellErrors: 'blank',
        blackAndWhite: true,
        headerFooter: settings.headerFooter,
        appearance: settings.appearance,
        margins: settings.margins,
      });
      await restored.getSheetById(sheetId)!.setPrintSettings(null);
      expect(restored.getSheetById(sheetId)!.getPrintSettings()).toBeUndefined();
    } finally {
      await restored.deleteStorage();
    }
  } finally {
    await book.deleteStorage();
  }
});
