import { describe, expect, it } from 'vitest';
import { createWorkbook, createWorkbookFile } from '@opensheetjs/core';
import { exportPrint } from '@opensheetjs/formats';

describe('paginated print export', () => {
  it('prints schema 5 conditional formats at the worksheet priority and relative anchor', async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Orders', rows: 6, columns: 4 }] });
    try {
      const [sheet] = book.getSheets();
      await sheet.range('A2:B5').setValues([
        [10, 'Match both'],
        [2, 'Match text'],
        ['10', 'Typed text'],
        [3, 'Base style'],
      ]);
      await sheet.range('D1').setValues([[8]]);
      await sheet.range('B2:B5').setStyle({ bold: true, color: '#222222' });
      const range = sheet.range('B2:B5').bounds;
      await sheet.setConditionalFormats([
        {
          id: 'high',
          range,
          condition: { kind: 'formula', expression: 'AND(ISNUMBER($A2),$A2>=$D$1)' },
          style: { bold: false, background: '#55aa77' },
          stopIfTrue: true,
        },
        {
          id: 'text',
          range,
          condition: { kind: 'text', operator: 'startsWith', value: 'match', caseSensitive: false },
          style: { color: '#000088' },
          stopIfTrue: false,
        },
        {
          id: 'number',
          range: sheet.range('A2:A5').bounds,
          condition: { kind: 'number', operator: 'gte', first: 8 },
          style: { underline: true },
          stopIfTrue: false,
        },
      ]);
      const file = await book.toNativeJSON();
      expect(file.schemaVersion).toBe(5);
      const { text, report } = exportPrint(file, { sheetId: sheet.id, range: 'A2:B5' });
      const style = (address: string) =>
        text.match(new RegExp(`data-cell="${address}" style="([^"]+)"`))?.[1];
      expect(style('B2')).toContain('background:#55aa77');
      expect(style('B2')).toContain('color:#222222');
      expect(style('B2')).not.toContain('font-weight:bold');
      expect(style('B3')).toContain('color:#000088');
      expect(style('B3')).toContain('font-weight:bold');
      expect(style('B4')).not.toContain('background:');
      expect(style('B5')).toContain('color:#222222');
      expect(style('A2')).toContain('text-decoration-line:underline');
      expect(style('A4')).not.toContain('text-decoration-line');
      expect(report.warnings).toEqual([]);
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });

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

  it('fits both axes without enlarging or splitting the print area', () => {
    const file = createWorkbookFile({ sheets: [{ name: 'Data', rows: 600, columns: 25 }] });
    const sheetId = file.sheets[0].id;
    const layout = {
      scale: 'fit-page',
      margins: { top: 0, right: 0, bottom: 0, left: 0, header: 0.25, footer: 0.25 },
      headerFooter: { footer: { center: 'Page &P of &N' } },
      repeatRows: [0, 1],
      repeatColumns: [0, 1],
    } as const;
    const { text, report } = exportPrint(file, {
      sheetId,
      range: 'B2:I80',
      layout: { ...layout, rowBreaks: [30], columnBreaks: [4] },
    });
    expect(report.pages).toBe(1);
    expect(report.scale).toBeCloseTo((1096 / (80 * 24 + 16)) * 100);
    expect(report.warnings).toContain('Small print scale. Check text legibility before printing.');
    expect(text).toContain('<span>Page 1 of 1</span>');
    expect(exportPrint(file, { sheetId, range: 'B2:C3', layout }).report.scale).toBe(100);
    expect(exportPrint(file, { sheetId, range: 'B2:Y3', layout }).report.scale).toBeCloseTo(
      (791 / (25 * 120)) * 100,
    );
    expect(() => exportPrint(file, { sheetId, range: 'B2:I600', layout })).toThrow(
      /Fit to one page would make the printout too small/,
    );
  });

  it('fits the height without shrinking wide data onto a single column group', () => {
    const file = createWorkbookFile({ sheets: [{ name: 'Schedule', rows: 600, columns: 20 }] });
    const sheetId = file.sheets[0].id;
    const layout = {
      scale: 'fit-height',
      repeatColumns: [0, 1],
      rowBreaks: [20],
      columnBreaks: [4],
    } as const;
    const { report } = exportPrint(file, { sheetId, range: 'B1:R55', layout });
    expect(report.scale).toBeCloseTo((992 / (55 * 24)) * 100);
    expect(report.pages).toBe(3);
    expect(exportPrint(file, { sheetId, range: 'B1:R23', layout }).report.scale).toBe(100);
    expect(() => exportPrint(file, { sheetId, range: 'B1:R600', layout })).toThrow(
      /Fit to height would make the printout too small/,
    );
  });

  it('fits the maximum page counts using whole tracks and repeated titles', () => {
    const file = createWorkbookFile({ sheets: [{ name: 'Depot', rows: 1000, columns: 30 }] });
    const sheetId = file.sheets[0].id;
    const layout = {
      scale: { pagesWide: 2, pagesTall: 3 },
      repeatRows: [0, 1],
      repeatColumns: [0, 1],
      rowBreaks: [20],
      columnBreaks: [4],
    } as const;
    const { report } = exportPrint(file, { sheetId, range: 'B2:N150', layout });
    expect(report.pages).toBe(6);
    // Thirteen body columns need groups of seven and six, with a title column on both.
    expect(report.scale).toBeCloseTo((711 / (8 * 120)) * 100);
    expect(
      exportPrint(file, {
        sheetId,
        range: 'B2:C4',
        layout: { ...layout, rowBreaks: [], columnBreaks: [] },
      }).report,
    ).toMatchObject({ pages: 1, scale: 100 });
    expect(
      exportPrint(file, {
        sheetId,
        range: 'B2:N150',
        layout: { ...layout, scale: { pagesWide: 2, pagesTall: 0 } },
      }).report.pages,
    ).toBe(6);
    expect(() =>
      exportPrint(file, {
        sheetId,
        range: 'B2:N1000',
        layout: {
          ...layout,
          scale: { pagesTall: 2, pagesWide: 0 },
        },
      }),
    ).toThrow(/would make the printout too small/);
    expect(() =>
      exportPrint(file, {
        sheetId,
        layout: { scale: { pagesWide: 0, pagesTall: 0 } },
      }),
    ).toThrow(/valid page limits/);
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
      const filter = file.sheets[0].filter;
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
      file.sheets[0].filter = filter;
      expect(() =>
        exportPrint(file, { sheetId: sheet.id, range: 'A5', layout: { cellErrors: 'blank' } }),
      ).toThrow(
        expect.objectContaining({
          code: 'LIMIT_EXCEEDED',
          message: 'Cannot print an incomplete calculation',
        }),
      );
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });

  it('changes only printed error values and keeps diagnostics with a range override', async () => {
    const book = await createWorkbook();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('A1:B1').setValues([[null, '#DIV/0!']]);
      await sheet.range('A1').setFormulas([['1/0']]);
      await sheet.setPrintSettings({ cellErrors: 'blank' });
      const file = await book.toNativeJSON();
      const options = { sheetId: sheet.id, range: 'A1:B1' };
      const report = exportPrint(file, options);
      expect(report.text).not.toContain('data-cell="A1"');
      expect(report.text).toMatch(/data-cell="B1"[^>]*>#DIV\/0!<\/div>/);
      expect(report.report.errorCells).toBe(1);
      expect(report.report.warnings).toContain('1 cell contains spreadsheet errors: A1.');
      for (const [cellErrors, value] of [
        ['displayed', '#DIV/0!'],
        ['dash', '--'],
        ['NA', '#N/A'],
      ] as const) {
        const output = exportPrint(file, { ...options, layout: { cellErrors } });
        expect(output.text).toMatch(new RegExp(`data-cell="A1"[^>]*>${value}</div>`));
        expect(output.report.errorCells).toBe(1);
      }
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

  it('charges conditional formatting work across print pages and skips hidden cells', async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Orders', rows: 80, columns: 2 }] });
    try {
      const [sheet] = book.getSheets();
      const range = sheet.range('A1:A80').bounds;
      await sheet.setConditionalFormats(
        Array.from({ length: 64 }, (_, index) => ({
          id: `text-${index}`,
          range,
          condition: {
            kind: 'text',
            operator: 'contains',
            value: 'q'.repeat(4096),
            caseSensitive: true,
          },
          style: { bold: true },
          stopIfTrue: false,
        })),
      );
      const { id: sheetId } = sheet;
      const file = await book.toNativeJSON();
      const layout = { rowBreaks: [20, 40, 60] };
      expect(() => exportPrint(file, { sheetId, range, layout })).toThrow(
        /conditional formatting viewport exceeds text work budget/i,
      );
      for (let row = 36; row < 80; row++) await sheet.setRowHidden(row, true);
      const hidden = await book.toNativeJSON();
      expect(exportPrint(hidden, { sheetId, range, layout }).report.pages).toBe(2);
    } finally {
      await book.deleteStorage();
      await book.close();
    }
  });
});
