import { describe, expect, it } from 'vitest';
import { createWorkbook, createWorkbookFile } from '@opensheetjs/core';
import { exportPrint } from '@opensheetjs/formats';

describe('paginated print export', () => {
  it('combines titles outside the print area with hidden tracks and preserved merges', async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Sales', rows: 8, columns: 6 }] });
    try {
      const [sheet] = book.getSheets();
      await sheet.range('A1').setValues([['Repeated corner']]);
      await sheet.range('A3').setValues([['Repeated row label']]);
      await sheet.range('A2').setValues([['Gap outside print area']]);
      await sheet.range('B3').setValues([['<img src=x onerror=alert(1)>']]);
      await sheet.range('C3').setFormulas([['1/0']]);
      await sheet.range('B4').setValues([['Hidden content']]);
      await sheet.range('B5').setValues([['Merged title']]);
      await sheet.range('B5:C5').merge();
      await sheet.setRowHidden(3, true);
      const file = await book.toNativeJSON();
      const options = {
        sheetId: sheet.id,
        range: 'B3:D6',
        layout: { repeatRows: [0, 1], repeatColumns: [0, 1], rowBreaks: [3, 4] },
      } as const;
      const { text, report } = exportPrint(file, options);
      expect(report).toMatchObject({ pages: 2, scale: 100, errorCells: 1 });
      expect(text.match(/Repeated corner/g)).toHaveLength(2);
      expect(text).toContain('Repeated row label');
      expect(text).toContain('span 1/span 2');
      expect(text).toContain('&lt;img src=x onerror=alert(1)&gt;');
      expect(text).not.toMatch(/Gap outside print area|Hidden content|<img/);
      expect(() => exportPrint(file, { ...options, layout: { columnBreaks: [2] } })).toThrow(
        /splits the merge at B5/,
      );
      expect(() => exportPrint(file, { ...options, range: 'C3:D6' })).toThrow(
        /splits the merge at B5/,
      );
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });

  it('paginates automatically and rejects out-of-range and illegible layouts', () => {
    const file = createWorkbookFile({ sheets: [{ name: 'Data', rows: 100, columns: 25 }] });
    const sheetId = file.sheets[0].id;
    expect(
      exportPrint(file, {
        sheetId,
        range: 'A1:G65',
        layout: { paper: 'letter', repeatRows: [0, 1], repeatColumns: [0, 1] },
      }).report.pages,
    ).toBe(4);
    const fit = exportPrint(file, {
      sheetId,
      range: 'A1:G65',
      layout: { paper: 'letter', scale: 'fit-width' },
    }).report;
    expect(fit.pages).toBe(2);
    expect(fit.scale).toBeCloseTo(87.38);
    expect(() =>
      exportPrint(file, {
        sheetId,
        range: 'A1:Y65',
        layout: { scale: 'fit-width' },
      }),
    ).toThrow(/too small/);
    expect(() =>
      exportPrint(file, {
        sheetId,
        range: 'A1:B4',
        layout: { repeatRows: [1, 3] },
      }),
    ).toThrow(/must precede or start/);
    expect(() =>
      exportPrint(file, {
        sheetId,
        range: 'A1:B4',
        layout: { rowBreaks: [4] },
      }),
    ).toThrow(/between cells/);
  });

  it('uses the saved legacy filter against formatted values', async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Orders', rows: 5, columns: 4 }] });
    try {
      const [sheet] = book.getSheets();
      await sheet.range('A1:B3').setValues([
        ['Unit price', 'Label'],
        [2, 'Matching invoice'],
        ['2', 'Excluded invoice'],
      ]);
      await sheet.range('A2').setStyle({ numberFormat: '0.00' });
      await sheet.setFilter({ column: 0, query: '2.00' });
      const file = await book.toNativeJSON();
      expect(book.filteredRows(sheet.id)).toEqual([2, 3, 4]);
      const { text } = exportPrint(file, { sheetId: sheet.id, range: 'B1:B3' });
      expect(text).toContain('Label');
      expect(text).toContain('Matching invoice');
      expect(text).not.toContain('Excluded invoice');
      expect(() => exportPrint(file, { sheetId: sheet.id, range: 'B3' })).toThrow(
        /no visible cells/,
      );
      file.sheets[0].merges = [sheet.range('B2:B3').bounds];
      expect(() => exportPrint(file, { sheetId: sheet.id, range: 'B1:B3' })).toThrow(
        /splits the merge at B2/,
      );
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });

  it('preserves typed OR matching and fails on incomplete filter results', async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Orders', rows: 5, columns: 4 }] });
    try {
      const [sheet] = book.getSheets();
      await sheet.range('A1:B4').setValues([
        ['Check', 'Label'],
        [true, 'Boolean match'],
        ['PASS', 'Text match'],
        ['true', 'Filtered row'],
      ]);
      await sheet.range('A5').setFormulas([['#LIMIT!']]);
      const file = await book.toNativeJSON();
      file.sheets[0].filter = {
        mode: 'any',
        headerRows: 1,
        criteria: [
          { column: 0, operator: 'eq', value: true },
          { column: 0, operator: 'eq', value: 'pass' },
        ],
      };
      const { text } = exportPrint(file, { sheetId: sheet.id, range: 'B1:B4' });
      expect(text).toContain('Boolean match');
      expect(text).toContain('Text match');
      expect(text).not.toContain('Filtered row');
      expect(() => exportPrint(file, { sheetId: sheet.id, range: 'B1:B5' })).toThrow(
        expect.objectContaining({
          code: 'LIMIT_EXCEEDED',
          message: 'Cannot print an incomplete filter calculation',
        }),
      );
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });

  it('bounds work when a narrow print area has many filter comparisons', () => {
    const file = createWorkbookFile({ sheets: [{ name: 'Data', rows: 8, columns: 4 }] });
    const [sheet] = file.sheets;
    sheet.filter = {
      mode: 'all',
      headerRows: 0,
      criteria: Array.from({ length: 64 }, () => ({ column: 0, operator: 'isBlank' })),
    };
    sheet.rows = { nextId: 4000, order: [[0, 4000, 1]] };
    expect(() => exportPrint(file, { sheetId: sheet.id, range: 'A1:A4000' })).toThrow(
      /filter evaluation budget/,
    );
  });
});
