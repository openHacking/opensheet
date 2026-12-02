import { expect, it, vi } from 'vitest';
import { createWorkbook, verifyJSON } from '@opensheetjs/core';
import { parseNamedFormula } from '@opensheetjs/formula';
import {
  decodeFileCells,
  encodeWorkbookFile,
  validateWorkbookFile,
  type FileBlock,
} from '../packages/core/src/file-codec.js';
import { createSnapshot } from '../packages/core/src/model.js';
import {
  namedRangeWorkbookFileSchema,
  stageNamedRangeDowngrade,
  stageNamedRangeFile,
  stageNamedRangeUpgrade,
  verifyNamedRangeJSON,
  type NamedRangeWorkbookFile,
} from '../packages/core/src/named-range-file.js';
import { createNamedRangeBinder } from '../packages/core/src/named-range-model.js';
import {
  upgradeConditionalFile,
  upgradeValidationFile,
} from '../packages/core/src/validation-file-migration.js';

const firstCell = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };

function fixture() {
  const snapshot = createSnapshot({
    sheets: [
      { name: 'Orders', rows: 70, columns: 2 },
      { name: 'Rates', rows: 3, columns: 2 },
    ],
  });
  const [orders, rates] = snapshot.sheets;
  orders.cells['0:0'] = { rowId: 0, columnId: 0, input: { type: 'number', value: 8 } };
  orders.cells['65:0'] = {
    rowId: 65,
    columnId: 0,
    input: { type: 'formula', expression: 'UnitRate*2' },
  };
  rates.cells['0:0'] = { rowId: 0, columnId: 0, input: { type: 'number', value: 12 } };
  const v3 = encodeWorkbookFile(snapshot);
  const v4 = upgradeValidationFile(v3);
  v4.sheets[0].validation.push({
    id: 'positive',
    range: firstCell,
    rule: { kind: 'number', operator: 'gte', first: 0, allowBlank: false, policy: 'reject' },
  });
  const v5 = upgradeConditionalFile(v4);
  v5.sheets[1].conditionalFormats.push({
    id: 'blue',
    range: firstCell,
    condition: { kind: 'number', operator: 'gt', first: 10 },
    style: { color: '#123456' },
    stopIfTrue: false,
  });
  const v6: NamedRangeWorkbookFile = {
    ...v5,
    schemaVersion: 6,
    namedRanges: [
      {
        id: 'global-rate',
        name: 'UnitRate',
        scopeSheetId: null,
        target: { sheetId: rates.id, range: structuredClone(firstCell) },
      },
      { id: 'local-rate', name: 'unitrate', scopeSheetId: rates.id, target: null },
    ],
  };
  return { v3, v4, v5, v6, orders, rates };
}

it('stages supported JSON upgrades with all original pages and rules', async () => {
  const { v3, v4, v5 } = fixture();
  for (const file of [v3, v4, v5]) {
    const pages: FileBlock[] = [];
    const ready = await stageNamedRangeUpgrade(file, async (_sheet, block) => {
      pages.push(block);
    });
    expect(ready.schemaVersion).toBe(6);
    expect(ready.namedRanges).toEqual([]);
    expect(pages).toEqual(file.sheets.flatMap((sheet) => sheet.blocks));
    expect(pages[0]).toBe(file.sheets[0].blocks[0]);
    expect(ready.sheets[0].validation).toEqual(
      file.schemaVersion === 3 ? [] : file.sheets[0].validation,
    );
    expect(ready.sheets[1].conditionalFormats).toEqual(
      file.schemaVersion === 5 ? file.sheets[1].conditionalFormats : [],
    );
    expect(ready.sheets.every((sheet) => !('blocks' in sheet))).toBe(true);
  }
});

it('stages detached names whose definitions bind against the validated file geometry', async () => {
  const { v6, orders, rates } = fixture();
  expect(namedRangeWorkbookFileSchema.safeParse(v6).success).toBe(true);
  const staged: FileBlock[] = [];
  const ready = await stageNamedRangeFile(v6, async (_sheet, page) => {
    staged.push(page);
  });
  v6.namedRanges[0].target!.range.startRow = 1;
  expect(ready.namedRanges[0].target?.range.startRow).toBe(0);
  const bound = createNamedRangeBinder(ready.namedRanges, [
    { name: orders.name, id: orders.id, rows: 70, columns: 2 },
    { name: rates.name, id: rates.id, rows: 3, columns: 2 },
  ]);
  const snapshotCells = decodeFileCells(staged[1], []);
  const input = Object.values(snapshotCells)[0].input;
  if (input.type !== 'formula') throw new Error('Expected named formula');
  expect(bound(orders.id, parseNamedFormula(input.expression))).toMatchObject({
    kind: 'binary',
    left: { kind: 'ref', sheet: rates.name, row: 0, column: 0 },
  });
  expect(bound(rates.id, parseNamedFormula('UnitRate'))).toMatchObject({ error: '#REF!' });
});

it('rejects bad names, broken geometry and lossy downgrade before the page sink', async () => {
  const { v6 } = fixture();
  const stage = vi.fn(async () => {});
  for (const namedRanges of [
    undefined,
    [...v6.namedRanges, { ...v6.namedRanges[0], id: 'duplicate', name: 'UNITRATE' }],
    [{ ...v6.namedRanges[0], name: 'A1' }],
    [{ ...v6.namedRanges[0], scopeSheetId: 'missing' }],
    [
      {
        ...v6.namedRanges[0],
        target: { ...v6.namedRanges[0].target!, range: { ...firstCell, endRow: 10 } },
      },
    ],
  ]) {
    await expect(stageNamedRangeFile({ ...v6, namedRanges }, stage)).rejects.toMatchObject({
      code: 'INVALID_ARGUMENT',
    });
  }
  await expect(
    stageNamedRangeDowngrade({ ...v6, namedRanges: [v6.namedRanges[1]] }, stage),
  ).rejects.toMatchObject({ code: 'UNSUPPORTED_FEATURE' });
  expect(stage).not.toHaveBeenCalled();
  const legacy = await stageNamedRangeDowngrade({ ...v6, namedRanges: [] }, stage);
  expect(legacy.schemaVersion).toBe(5);
  expect(legacy.sheets[1].conditionalFormats).toEqual(v6.sheets[1].conditionalFormats);
  expect(legacy.sheets[0].validation).toEqual(v6.sheets[0].validation);
  expect(stage).toHaveBeenCalledTimes(3);
});

it('stops staging on cancellation before calling the next page sink', async () => {
  const { v6 } = fixture();
  const controller = new AbortController();
  const stage = vi.fn(async (_sheet: number, _block: FileBlock, signal?: AbortSignal) => {
    expect(signal).toBe(controller.signal);
    controller.abort();
  });
  await expect(stageNamedRangeFile(v6, stage, controller.signal)).rejects.toMatchObject({
    name: 'AbortError',
  });
  expect(stage).toHaveBeenCalledTimes(1);
});

it('verifies the candidate JSON while legacy readers keep the active workbook intact', async () => {
  const { v6 } = fixture();
  const text = JSON.stringify(v6);
  expect(await verifyNamedRangeJSON(text)).toEqual({
    workbookId: v6.workbookId,
    sheets: 2,
    pages: 3,
    cells: 3,
  });
  const duplicate = structuredClone(v6);
  duplicate.sheets[0].blocks.push(duplicate.sheets[0].blocks[0]);
  await expect(verifyNamedRangeJSON(JSON.stringify(duplicate))).rejects.toThrow(
    'Duplicate imported block',
  );
  await expect(verifyJSON(text)).rejects.toMatchObject({ code: 'UNSUPPORTED_VERSION' });
  expect(() => validateWorkbookFile(v6)).toThrow('unsupported');
  const book = await createWorkbook();
  try {
    const [sheet] = book.getSheets();
    await sheet.range('A1').setValues([['Original']]);
    const revision = book.revision;
    await expect(book.importJSON(text)).rejects.toMatchObject({ code: 'UNSUPPORTED_VERSION' });
    expect(book.revision).toBe(revision);
    expect(await sheet.range('A1').getValues()).toEqual([['Original']]);
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});
