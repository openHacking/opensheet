import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import { createWorkbook, openWorkbook } from '@opensheetjs/core';
import { createSnapshot } from '../packages/core/src/model.js';
import { reduceCommand } from '../packages/core/src/commands.js';

// Independent left-to-right oracle: no regular expressions or built-in replace operation.
function replaceLiteral(source: string, query: string, replacement: string) {
  let output = '';
  for (let at = 0; at < source.length; ) {
    if (source.startsWith(query, at)) {
      output += replacement;
      at += query.length;
    } else output += source[at++];
  }
  return output;
}

describe('literal replacement model', () => {
  it('uses all staged filters for workbook replacement before publishing any replacement', async () => {
    const book = await createWorkbook({ sheets: [{ name: 'Source' }, { name: 'Filtered' }] });
    try {
      const [source, filtered] = book.getSheets();
      await source.range('A1').setValues([['gate']]);
      await filtered.range('A1:A2').setValues([['gate'], ['gate']]);
      await filtered
        .range('B1:B2')
        .setFormulas([['IF(Source!A1="old",0,1)'], ['IF(Source!A1="old",1,0)']]);
      await filtered.setFilter({
        mode: 'all',
        headerRows: 0,
        criteria: [{ column: 1, operator: 'eq', value: 1 }],
      });
      const options = { scope: 'visibleWorksheets', visibleOnly: true } as const;
      expect(await book.previewReplaceText(source.id, 'gate', 'new', options)).toMatchObject({
        cells: 2,
      });
      await book.transaction({}, async (tx) => {
        await tx
          .getSheetById(source.id)!
          .range('A1')
          .setValues([['old']]);
        await tx
          .getSheetById(source.id)!
          .range('A2')
          .setValues([['gate']]);
        await tx.replaceText(source.id, 'gate', 'new', undefined, options);
      });
      expect(await source.range('A1:A2').getValues()).toEqual([['old'], ['new']]);
      expect(await filtered.range('A1:A2').getValues()).toEqual([['gate'], ['new']]);
    } finally {
      await book.close();
    }
  });

  it.each([
    ['aİXY i-Z', 'i', '$&', 'a$&XY $&-Z', false],
    ['aİXY I\u0307Z', '\u0307', '!', 'a!XY I!Z', false],
    ['ΟΣ ΟΣΑ', 'ος', 'q', 'q ΟΣΑ', false],
    ['İ', 'i\u0307', 'full', 'full', true],
    ['İ', 'i', 'part', 'İ', true],
  ])(
    'maps an insensitive match in %s back to its original text',
    (source, query, replacement, expected, wholeCell) => {
      const snapshot = createSnapshot({ sheets: [{ name: 'Model', rows: 1, columns: 1 }] });
      const [sheet] = snapshot.sheets;
      sheet.cells['0:0'] = { rowId: 0, columnId: 0, input: { type: 'string', value: source } };
      reduceCommand(snapshot, {
        type: 'core.cells.replace',
        payload: { sheetId: sheet.id, query, replacement, wholeCell, caseSensitive: false },
      });
      expect(sheet.cells['0:0'].input).toEqual({ type: 'string', value: expected });
    },
  );

  it('checks insensitive growth in original UTF-16 units and preserves the prior revision', async () => {
    const book = await createWorkbook();
    try {
      const [sheet] = book.getSheets();
      const source = 'İ'.repeat(10923);
      await sheet.range('A1:A2').setValues([['i'], [source]]);
      const revision = book.revision;
      await expect(
        book.previewReplaceText(sheet.id, 'i\u0307', 'abc', { caseSensitive: false }),
      ).rejects.toMatchObject({
        code: 'LIMIT_EXCEEDED',
      });
      await expect(
        book.replaceText(sheet.id, 'i\u0307', 'abc', undefined, { caseSensitive: false }),
      ).rejects.toMatchObject({
        code: 'LIMIT_EXCEEDED',
      });
      expect(book.revision).toBe(revision);
      expect(await sheet.range('A1:A2').getValues()).toEqual([['i'], [source]]);
    } finally {
      await book.close();
    }
  });

  it('matches independent substring and whole-cell models over replayable generated inputs', () => {
    const text = (minLength: number, maxLength: number) =>
      fc
        .array(fc.constantFrom('a', 'b', '$', '&', "'", '😀', '\n', '\ud800'), {
          minLength,
          maxLength,
        })
        .map((parts) => parts.join(''));
    fc.assert(
      fc.property(
        text(0, 40),
        text(1, 4),
        text(0, 8),
        fc.boolean(),
        (source, query, replacement, wholeCell) => {
          const snapshot = createSnapshot({ sheets: [{ name: 'Model', rows: 1, columns: 1 }] });
          const sheet = snapshot.sheets[0];
          sheet.cells['0:0'] = { rowId: 0, columnId: 0, input: { type: 'string', value: source } };
          reduceCommand(snapshot, {
            type: 'core.cells.replace',
            payload: { sheetId: sheet.id, query, replacement, wholeCell },
          });
          expect(sheet.cells['0:0'].input).toEqual({
            type: 'string',
            value: wholeCell
              ? source === query
                ? replacement
                : source
              : replaceLiteral(source, query, replacement),
          });
        },
      ),
      { seed: 271828, numRuns: 1000 },
    );
  });

  it('uses whole-cell matching in preview and writes through the workbook API', async () => {
    const book = await createWorkbook();
    try {
      const [sheet] = book.getSheets();
      await sheet.range('A1:A3').setValues([['a'], ['aa'], ['A']]);
      await sheet.range('A4').setFormulas([['"a"']]);
      const range = sheet.range('A1:A4').bounds;
      const revision = book.revision;
      const replacement = '$&' + 'x'.repeat(32766);
      expect(
        await book.previewReplaceText(sheet.id, 'a', replacement, { range, wholeCell: true }),
      ).toEqual({ cells: 1, revision });
      expect(await book.previewReplaceText(sheet.id, 'a', 'a', { range, wholeCell: true })).toEqual(
        { cells: 0, revision },
      );
      await book.replaceText(sheet.id, 'a', replacement, range, { wholeCell: true });
      expect(await sheet.range('A1:A4').getValues()).toEqual([[replacement], ['aa'], ['A'], ['a']]);
      expect(await sheet.range('A4').getFormulas()).toEqual([['"a"']]);
      expect(await book.undo()).toBe(true);
      const unchanged = book.revision;
      expect(
        await book.replaceText(sheet.id, 'a', 'a', range, { wholeCell: true }),
      ).toBeUndefined();
      expect(book.revision).toBe(unchanged);
      expect(book.canRedo).toBe(true);
    } finally {
      await book.close();
    }
  });

  it('accepts exactly the text limit and rejects one unit over without changing history', async () => {
    let book = await createWorkbook();
    try {
      let sheet = book.getSheets()[0];
      await sheet.range('A1').setValues([['a'.repeat(16384)]]);
      await book.replaceText(sheet.id, 'a', 'aa');
      expect((await sheet.range('A1').getValues())[0][0]).toBe('a'.repeat(32768));
      await book.undo();
      await sheet.range('A1').setValues([['a'.repeat(16385)]]);
      const revision = book.revision;
      await expect(book.replaceText(sheet.id, 'a', 'aa')).rejects.toMatchObject({
        code: 'LIMIT_EXCEEDED',
      });
      expect(book.revision).toBe(revision);
      const id = book.id;
      await book.close();
      book = await openWorkbook(id);
      sheet = book.getSheets()[0];
      expect((await sheet.range('A1').getValues())[0][0]).toBe('a'.repeat(16385));
      await book.undo();
      expect((await sheet.range('A1').getValues())[0][0]).toBe('a'.repeat(16384));
    } finally {
      await book.close();
    }
  });

  it('resolves scoped replacement against row and column identities in the snapshot', () => {
    const snapshot = createSnapshot({ sheets: [{ name: 'Model', rows: 2, columns: 2 }] });
    const sheet = snapshot.sheets[0];
    sheet.rowOrder.reverse();
    sheet.columnOrder.reverse();
    for (const rowId of sheet.rowOrder)
      for (const columnId of sheet.columnOrder)
        sheet.cells[`${rowId}:${columnId}`] = {
          rowId,
          columnId,
          input: { type: 'string', value: 'keep' },
        };
    reduceCommand(snapshot, {
      type: 'core.cells.replace',
      payload: {
        sheetId: sheet.id,
        query: 'keep',
        replacement: 'changed',
        range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
      },
    });
    expect(
      Object.entries(sheet.cells)
        .filter(([, cell]) => cell.input.type === 'string' && cell.input.value === 'changed')
        .map(([key]) => key),
    ).toEqual(['1:1']);
  });
});
