import { expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { writeXlsx } from '@opensheetjs/adapter-sheetjs';
import { createWorkbook } from '@opensheetjs/core';

it('validates and preserves very hidden worksheets through history and native backups', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Rates' }, { name: 'Report' }] });
  try {
    const [rates, report] = book.getSheets();
    await rates.range('A1').setValues([[17]]);
    await report.range('B2').setFormulas([['Rates!A1*2']]);
    await rates.setHidden(true);
    await rates.setHidden('veryHidden');
    expect(rates.getVisibility()).toBe('veryHidden');
    expect(await report.range('B2').getValues()).toEqual([[34]]);
    await expect(report.setHidden('veryHidden')).rejects.toThrow(
      'Cannot hide the last visible sheet',
    );
    expect(await book.undo()).toBe(true);
    expect(rates.getVisibility()).toBe('hidden');
    const revision = book.revision;
    await expect(rates.setHidden(true)).resolves.toBeUndefined();
    expect(book.revision).toBe(revision);
    expect(await book.redo()).toBe(true);

    const parts: BlobPart[] = [];
    for await (const part of book.streamBinary()) parts.push(part as BlobPart);
    const restored = await createWorkbook();
    try {
      await restored.importBinary(new Blob(parts));
      expect(restored.getSheetByName('Rates')?.getVisibility()).toBe('veryHidden');
      const json = await book.toNativeJSON();
      await restored.importJSON(json);
      expect(restored.getSheetByName('Rates')?.getVisibility()).toBe('veryHidden');
      json.sheets[0].hidden = false;
      const revision = restored.revision;
      await expect(restored.importJSON(json)).rejects.toThrow(
        'Very hidden sheets must also be marked hidden',
      );
      expect(restored.revision).toBe(revision);
      expect(restored.getSheetByName('Rates')?.getVisibility()).toBe('veryHidden');
    } finally {
      await restored.deleteStorage();
    }

    await rates.setHidden(false);
    expect(rates.getVisibility()).toBe('visible');
    expect(book.sheetData(rates.id).veryHidden).toBeUndefined();
  } finally {
    await book.deleteStorage();
  }
});

it('stores the formula view independently of calculated values and skips no-op writes', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Summary' }, { name: 'Rates' }] });
  try {
    const [summary, rates] = book.getSheets();
    await rates.range('A1').setValues([[1284]]);
    await summary.range('B2').setFormulas([['Rates!A1+2']]);
    await summary.setFormulasVisible(true);
    expect(summary.getFormulasVisible()).toBe(true);
    expect(rates.getFormulasVisible()).toBe(false);
    expect(await summary.range('B2').getValues()).toEqual([[1286]]);
    await book.undo();
    const revision = book.revision;
    await expect(summary.setFormulasVisible(false)).resolves.toBeUndefined();
    expect(book.revision).toBe(revision);
    expect(await book.redo()).toBe(true);
    const parts: BlobPart[] = [];
    for await (const part of book.streamBinary()) parts.push(part as BlobPart);
    const restored = await createWorkbook();
    try {
      await restored.importBinary(new Blob(parts));
      expect(restored.getSheetByName('Summary')?.getFormulasVisible()).toBe(true);
      await restored.importJSON(await book.toNativeJSON());
      expect(restored.getSheetByName('Summary')?.getFormulasVisible()).toBe(true);
      expect(await restored.getSheetByName('Summary')?.range('B2').getValues()).toEqual([[1286]]);
    } finally {
      await restored.deleteStorage();
    }
  } finally {
    await book.deleteStorage();
  }
});

it('persists exact worksheet zoom through history and native backups', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Summary' }, { name: 'Rates' }] });
  try {
    const [summary, rates] = book.getSheets();
    await summary.setViewZoom(135);
    expect(summary.getViewZoom()).toBe(135);
    expect(rates.getViewZoom()).toBeUndefined();
    expect(await book.undo()).toBe(true);
    const revision = book.revision;
    await expect(summary.setViewZoom(null)).resolves.toBeUndefined();
    for (const value of [49, 201, 125.5])
      await expect(summary.setViewZoom(value)).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
    expect(book.revision).toBe(revision);
    expect(await book.redo()).toBe(true);
    await rates.setViewZoom(100);
    const parts: BlobPart[] = [];
    for await (const part of book.streamBinary()) parts.push(part as BlobPart);
    const restored = await createWorkbook();
    try {
      await restored.importBinary(new Blob(parts));
      expect(restored.getSheets().map((sheet) => sheet.getViewZoom())).toEqual([135, 100]);
      await restored.importJSON(await book.toNativeJSON());
      expect(restored.getSheets().map((sheet) => sheet.getViewZoom())).toEqual([135, 100]);
    } finally {
      await restored.deleteStorage();
    }
  } finally {
    await book.deleteStorage();
  }
});

it('persists screen headings independently of print settings and preserves redo on a no-op', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Summary' }, { name: 'Rates' }] });
  try {
    const [summary, rates] = book.getSheets();
    const appearance = {
      headings: true,
      gridLines: false,
      horizontalCentered: false,
      verticalCentered: false,
    };
    await summary.setPrintSettings({ appearance });
    await summary.setHeadersVisible(false);
    expect(summary.getHeadersVisible()).toBe(false);
    expect(rates.getHeadersVisible()).toBe(true);
    expect(await book.undo()).toBe(true);
    const revision = book.revision;
    await expect(summary.setHeadersVisible(true)).resolves.toBeUndefined();
    expect(book.revision).toBe(revision);
    expect(await book.redo()).toBe(true);
    const parts: BlobPart[] = [];
    for await (const part of book.streamBinary()) parts.push(part as BlobPart);
    const restored = await createWorkbook();
    try {
      await restored.importBinary(new Blob(parts));
      expect(restored.getSheetByName('Summary')?.getHeadersVisible()).toBe(false);
      await restored.importJSON(await book.toNativeJSON());
      expect(restored.getSheetByName('Summary')?.getHeadersVisible()).toBe(false);
      expect(restored.getSheetByName('Summary')?.getPrintSettings()?.appearance).toEqual(
        appearance,
      );
    } finally {
      await restored.deleteStorage();
    }
  } finally {
    await book.deleteStorage();
  }
});

it('persists numeric zero visibility through history and native backups', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Summary' }, { name: 'Rates' }] });
  try {
    const [summary, rates] = book.getSheets();
    await summary.range('B2').setValues([[0]]);
    await summary.range('B3').setFormulas([['1-1']]);
    await summary.setZerosVisible(false);
    expect(summary.getZerosVisible()).toBe(false);
    expect(rates.getZerosVisible()).toBe(true);
    expect(await summary.range('B2:B3').getValues()).toEqual([[0], [0]]);
    expect(await book.undo()).toBe(true);
    const revision = book.revision;
    await expect(summary.setZerosVisible(true)).resolves.toBeUndefined();
    expect(book.revision).toBe(revision);
    expect(await book.redo()).toBe(true);
    const parts: BlobPart[] = [];
    for await (const part of book.streamBinary()) parts.push(part as BlobPart);
    const restored = await createWorkbook();
    try {
      await restored.importBinary(new Blob(parts));
      expect(restored.getSheetByName('Summary')?.getZerosVisible()).toBe(false);
      await restored.importJSON(await book.toNativeJSON());
      expect(restored.getSheetByName('Summary')?.getZerosVisible()).toBe(false);
      expect(await restored.getSheetByName('Summary')?.range('B2:B3').getValues()).toEqual([
        [0],
        [0],
      ]);
    } finally {
      await restored.deleteStorage();
    }
  } finally {
    await book.deleteStorage();
  }
});

it('persists gridline visibility without changing print settings or losing redo', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Orders' }, { name: 'Rates' }] });
  try {
    const [orders, rates] = book.getSheets();
    const appearance = {
      gridLines: true,
      headings: false,
      horizontalCentered: false,
      verticalCentered: false,
    };
    await orders.setPrintSettings({ appearance });
    await orders.setGridLinesVisible(false);
    expect(orders.getGridLinesVisible()).toBe(false);
    expect(rates.getGridLinesVisible()).toBe(true);
    await book.undo();
    const revision = book.revision;
    await expect(orders.setGridLinesVisible(true)).resolves.toBeUndefined();
    expect(book.revision).toBe(revision);
    expect(await book.redo()).toBe(true);
    expect(orders.getPrintSettings()?.appearance).toEqual(appearance);
    const native = await book.toNativeJSON();
    const parts: BlobPart[] = [];
    for await (const part of book.streamBinary()) parts.push(part as BlobPart);
    const restored = await createWorkbook();
    try {
      await restored.importBinary(new Blob(parts));
      expect(restored.getSheetByName('Orders')?.getGridLinesVisible()).toBe(false);
      await restored.importJSON(native);
      expect(restored.getSheetByName('Orders')?.getGridLinesVisible()).toBe(false);
    } finally {
      await restored.deleteStorage();
    }
  } finally {
    await book.deleteStorage();
  }
});

it('keeps a worksheet tab color through staged changes, history and binary restore', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Orders' }, { name: 'Inventory' }] });
  try {
    const [orders, inventory] = book.getSheets();
    await book.transaction({}, async (tx) => {
      const staged = tx.getSheetById(orders.id)!;
      await staged.setTabColor('#7D2E68');
      await tx.renameSheet(orders.id, 'Dispatch');
      await tx.moveSheet(orders.id, 1);
      expect(orders.getTabColor()).toBeUndefined();
    });
    expect(book.getSheets().map(({ name }) => name)).toEqual(['Inventory', 'Dispatch']);
    expect(orders.getTabColor()).toBe('#7d2e68');
    await expect(inventory.setTabColor('red')).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
    await orders.setTabColor(null);
    await book.undo();
    const revision = book.revision;
    await expect(orders.setTabColor('#7D2E68')).resolves.toBeUndefined();
    expect(book.revision).toBe(revision);
    expect(await book.redo()).toBe(true);
    expect(orders.getTabColor()).toBeUndefined();
    await book.undo();
    const parts: BlobPart[] = [];
    for await (const part of book.streamBinary()) parts.push(part as BlobPart);
    const restored = await createWorkbook();
    try {
      await restored.importBinary(new Blob(parts));
      expect(restored.getSheets().map((sheet) => [sheet.name, sheet.getTabColor()])).toEqual([
        ['Inventory', undefined],
        ['Dispatch', '#7d2e68'],
      ]);
      await restored.importJSON(await book.toNativeJSON());
      expect(restored.getSheetByName('Dispatch')?.getTabColor()).toBe('#7d2e68');
    } finally {
      await restored.deleteStorage();
    }
  } finally {
    await book.deleteStorage();
  }
});

it('keeps one sheet visible, skips unchanged hides and persists hidden sheets', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Report' }, { name: 'Data' }] });
  try {
    const [report, data] = book.getSheets();
    await data.range('A1').setValues([[8]]);
    await report.range('A1').setFormulas([['Data!A1*2']]);
    await data.setHidden(true);
    expect(book.sheetData(data.id).hidden).toBe(true);
    expect(await report.range('A1').getValues()).toEqual([[16]]);
    const revision = book.revision;
    await expect(report.setHidden(true)).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
    await expect(
      book.transaction({}, async (tx) => {
        await tx
          .getSheetById(data.id)!
          .range('A1')
          .setValues([[99]]);
        await tx.getSheetById(report.id)!.setHidden(true);
      }),
    ).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
    expect(book.revision).toBe(revision);
    expect(await data.range('A1').getValues()).toEqual([[8]]);

    await book.transaction({}, async (tx) => {
      await tx.getSheetById(data.id)!.setHidden(false);
      await tx.getSheetById(report.id)!.setHidden(true);
    });
    expect(book.sheetData(report.id).hidden).toBe(true);
    await book.undo();
    const undone = book.revision;
    await expect(data.setHidden(true)).resolves.toBeUndefined();
    expect(book.revision).toBe(undone);
    expect(await book.redo()).toBe(true);
    expect(book.sheetData(report.id).hidden).toBe(true);

    const native = await book.toNativeJSON();
    expect(native.sheets.map(({ id, hidden }) => [id, hidden])).toEqual([
      [report.id, true],
      [data.id, false],
    ]);
    const table = XLSX.read(writeXlsx(native, XLSX).bytes).Workbook!.Sheets;
    expect(table?.map(({ Hidden }) => Hidden ?? 0)).toEqual([1, 0]);
    const parts: BlobPart[] = [];
    for await (const part of book.streamBinary()) parts.push(part as BlobPart);
    const restored = await createWorkbook();
    try {
      await restored.importBinary(new Blob(parts));
      expect(restored.sheetData(report.id).hidden).toBe(true);
      expect(await restored.getSheetById(report.id)!.range('A1').getValues()).toEqual([[16]]);
    } finally {
      await restored.deleteStorage();
    }
  } finally {
    await book.deleteStorage();
  }
});

it('reorders staged sheets in command order and preserves redo after a no-op move', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'A' }, { name: 'B' }, { name: 'C' }] });
  try {
    const [a, b, c] = book.getSheets();
    await book.transaction({}, async (tx) => {
      await tx.removeSheet(b.id);
      const d = await tx.addSheet('D');
      await tx.moveSheet(d.id, 0);
      expect(tx.getSheets().map(({ id }) => id)).toEqual([d.id, a.id, c.id]);
      expect(tx.getSheetById(b.id)).toBeUndefined();
      await tx.moveSheet(a.id, 2);
      expect(tx.getSheets().map(({ id }) => id)).toEqual([d.id, c.id, a.id]);
      expect(book.getSheets().map(({ id }) => id)).toEqual([a.id, b.id, c.id]);
    });
    expect(book.getSheets().map(({ name }) => name)).toEqual(['D', 'C', 'A']);
    await book.undo();
    expect(book.getSheets().map(({ name }) => name)).toEqual(['A', 'B', 'C']);
    const revision = book.revision;
    await expect(book.moveSheet(a.id, 3)).rejects.toMatchObject({ code: 'INVALID_RANGE' });
    await expect(book.moveSheet('unknown', 0)).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
    await expect(book.moveSheet(a.id, 0)).resolves.toBeUndefined();
    expect(book.revision).toBe(revision);
    expect(await book.redo()).toBe(true);
    expect(book.getSheets().map(({ name }) => name)).toEqual(['D', 'C', 'A']);
    await expect(
      book.transaction({}, async (tx) => {
        await tx.moveSheet(a.id, 0);
        await tx.moveSheet(c.id, 3);
      }),
    ).rejects.toMatchObject({ code: 'INVALID_RANGE' });
    expect(book.getSheets().map(({ name }) => name)).toEqual(['D', 'C', 'A']);
  } finally {
    await book.deleteStorage();
  }
});

it('preserves sheet order, identities and references in native backups and XLSX', async () => {
  const book = await createWorkbook({ sheets: [{ name: 'Report' }, { name: 'Rates' }] });
  try {
    const [report, rates] = book.getSheets();
    await rates.range('A1').setValues([[17]]);
    await report.range('A1').setFormulas([['Rates!A1*2']]);
    await book.moveSheet(rates.id, 0);

    const native = await book.toNativeJSON();
    expect(native.sheets.map(({ id }) => id)).toEqual([rates.id, report.id]);
    expect(await report.range('A1').getValues()).toEqual([[34]]);
    const bytes = writeXlsx(native, XLSX).bytes;
    const file = XLSX.read(bytes);
    expect(file.SheetNames).toEqual(['Rates', 'Report']);
    expect(file.Sheets.Rates.A1.v).toBe(17);
    expect(file.Sheets.Report.A1.f).toMatch(/^'?Rates'?!A1\*2$/);

    const parts: BlobPart[] = [];
    for await (const part of book.streamBinary()) parts.push(part as BlobPart);
    const restored = await createWorkbook();
    try {
      await restored.importBinary(new Blob(parts));
      expect(restored.getSheets().map(({ id }) => id)).toEqual([rates.id, report.id]);
      expect(await restored.getSheetById(report.id)!.range('A1').getValues()).toEqual([[34]]);
    } finally {
      await restored.deleteStorage();
    }
  } finally {
    await book.deleteStorage();
  }
});
