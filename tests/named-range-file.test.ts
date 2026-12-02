import { expect, it, vi } from 'vitest';
import {
  BinaryReader,
  createWorkbook,
  FileReader,
  openWorkbook,
  streamNamedRangeBinary,
  verifyBinary,
  verifyJSON,
} from '@opensheetjs/core';
import { parseNamedFormula } from '@opensheetjs/formula';
import {
  decodeFileCells,
  encodeWorkbookFile,
  validateWorkbookFile,
  type FileBlock,
} from '../packages/core/src/file-codec.js';
import { createSnapshot } from '../packages/core/src/model.js';
import { readBinary, writeBinary } from '../packages/core/src/binary-file.js';
import { decodeBlock } from '../packages/core/src/block-codec.js';
import {
  namedRangeWorkbookFileSchema,
  stageNamedRangeDowngrade,
  stageNamedRangeFile,
  stageNamedRangeUpgrade,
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
  return { v3, v4, v5, v6, orders, rates, snapshot };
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
  const empty = { ...structuredClone(v6), namedRanges: [] };
  await expect(stageNamedRangeDowngrade(empty, stage)).rejects.toMatchObject({
    code: 'UNSUPPORTED_FEATURE',
  });
  expect(stage).not.toHaveBeenCalled();
  empty.sheets[0].blocks[1].data.formulas!.values[0] = 'A1*2';
  empty.sheets[0].validation.push({
    id: 'missing-name',
    range: firstCell,
    rule: {
      kind: 'formula',
      expression: 'IFERROR(MissingName,TRUE)',
      allowBlank: false,
      policy: 'reject',
    },
  });
  await expect(stageNamedRangeDowngrade(empty, stage)).rejects.toMatchObject({
    code: 'UNSUPPORTED_FEATURE',
  });
  expect(stage).not.toHaveBeenCalled();
  empty.sheets[0].validation.pop();
  const legacy = await stageNamedRangeDowngrade(empty, stage);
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

it('verifies schema 6 JSON and rejects a malformed replacement atomically', async () => {
  const { v6 } = fixture();
  const text = JSON.stringify(v6);
  expect(await verifyJSON(text)).toEqual({
    workbookId: v6.workbookId,
    sheets: 2,
    pages: 3,
    cells: 3,
  });
  const duplicate = structuredClone(v6);
  duplicate.sheets[0].blocks.push(duplicate.sheets[0].blocks[0]);
  await expect(verifyJSON(JSON.stringify(duplicate))).rejects.toThrow('Duplicate imported block');
  await expect(verifyJSON(JSON.stringify({ ...v6, namedRanges: undefined }))).rejects.toMatchObject(
    {
      code: 'INVALID_ARGUMENT',
    },
  );
  expect(() => validateWorkbookFile(v6)).toThrow('unsupported');
  const book = await createWorkbook();
  try {
    const [sheet] = book.getSheets();
    await sheet.range('A1').setValues([['Original']]);
    const revision = book.revision;
    await expect(book.importJSON(duplicate)).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
    expect(book.revision).toBe(revision);
    expect(await sheet.range('A1').getValues()).toEqual([['Original']]);
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});

it('calculates names across pages and sheets while preserving the formula source', () => {
  const { v3, v4, v5, v6, orders, rates, snapshot } = fixture();
  for (const file of [v3, v4, v5]) {
    const reader = new FileReader(file);
    expect(reader.value(rates.id, 0, 0)).toBe(12);
    expect(reader.value(orders.id, 65, 0)).toEqual({ error: '#NAME?' });
  }
  rates.cells['0:1'] = {
    rowId: 0,
    columnId: 1,
    input: { type: 'formula', expression: 'UnitRate' },
  };
  orders.cells['65:1'] = {
    rowId: 65,
    columnId: 1,
    input: { type: 'formula', expression: 'Rates!UnitRate' },
  };
  orders.cells['66:0'] = {
    rowId: 66,
    columnId: 0,
    input: { type: 'formula', expression: 'CycleName' },
  };
  const pages = encodeWorkbookFile(snapshot).sheets;
  v6.sheets.forEach((sheet, index) => {
    sheet.blocks = pages[index].blocks;
  });
  v6.namedRanges.push({
    id: 'cycle',
    name: 'CycleName',
    scopeSheetId: null,
    target: { sheetId: orders.id, range: { ...firstCell, startRow: 66, endRow: 67 } },
  });
  const reader = new FileReader(v6);
  v6.namedRanges[0].target = null;
  expect(reader.getSheetById(orders.id)?.range('A66:B67').getValues()).toEqual([
    [24, { error: '#REF!' }],
    [{ error: '#CYCLE!' }, null],
  ]);
  expect(reader.display(orders.id, 65, 0)).toBe('24');
  expect(reader.value(rates.id, 0, 1)).toEqual({ error: '#REF!' });
  expect(reader.getCell(orders.id, 65, 0)?.input).toEqual({
    type: 'formula',
    expression: 'UnitRate*2',
  });
  const duplicate = structuredClone(v6);
  duplicate.namedRanges.push({ ...v6.namedRanges[0], id: 'duplicate' });
  expect(() => new FileReader(duplicate)).toThrow('Duplicate');
});

async function collectBinary(chunks: AsyncIterable<Uint8Array>) {
  const parts: BlobPart[] = [];
  for await (const chunk of chunks) parts.push(chunk as BlobPart);
  return new Blob(parts);
}

it('round-trips schema 6 names, worksheet rules and formula cells through OSB6', async () => {
  const { v6 } = fixture();
  const backup = await collectBinary(streamNamedRangeBinary(v6));
  expect(new Uint8Array(await backup.slice(0, 4).arrayBuffer())).toEqual(
    new Uint8Array([79, 83, 66, 6]),
  );
  expect(await verifyBinary(backup)).toEqual({
    workbookId: v6.workbookId,
    sheets: 2,
    pages: 3,
    cells: 3,
  });
  const reader = await BinaryReader.open(backup);
  expect(reader.metadata).toEqual({
    ...v6,
    sheets: v6.sheets.map((sheet) => ({ ...sheet, blocks: [] })),
  });
  expect(decodeBlock(await reader.page(1)).cells['65:0'].input).toEqual({
    type: 'formula',
    expression: 'UnitRate*2',
  });
  const installed = await createWorkbook();
  try {
    const [sheet] = installed.getSheets();
    await sheet.range('A1').setValues([[91]]);
    await sheet.range('A1').setValues([[92]]);
    expect(await installed.undo()).toBe(true);
    const revision = installed.revision;
    await installed.importBinary(backup);
    expect(installed.revision).toBe(revision + 1);
    expect(await installed.getNamedRanges()).toEqual(v6.namedRanges);
    expect(await installed.getSheets()[0].range('A66').getValues()).toEqual([[24]]);
    expect(await installed.redo()).toBe(false);
  } finally {
    await installed.deleteStorage();
    await installed.close();
  }
});

it('rejects invalid OSB6 metadata before yielding any page or starting conversion', async () => {
  const { v6 } = fixture();
  const backup = await collectBinary(streamNamedRangeBinary(v6));
  const reader = await BinaryReader.open(backup);
  for (const namedRanges of [
    undefined,
    [{ ...v6.namedRanges[0], scopeSheetId: 'missing' }],
    [...v6.namedRanges, { ...v6.namedRanges[0], id: 'duplicate' }],
  ]) {
    const malformed = { ...reader.metadata, namedRanges } as NamedRangeWorkbookFile;
    const invalid = await collectBinary(writeBinary(malformed, (async function* () {})()));
    await expect(BinaryReader.open(invalid)).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
    await expect(readBinary(invalid).next()).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
    await expect(
      streamNamedRangeBinary({ ...v6, namedRanges } as NamedRangeWorkbookFile).next(),
    ).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
  }
  const inline = await collectBinary(writeBinary(v6, (async function* () {})()));
  await expect(readBinary(inline).next()).rejects.toThrow(
    'Native metadata must not contain cell pages',
  );
  const wrongContainer = new Uint8Array(await backup.arrayBuffer());
  wrongContainer[3] = 5;
  await expect(BinaryReader.open(wrongContainer)).rejects.toThrow('requires schema-5 metadata');
  v6.sheets[0].blocks.push(v6.sheets[0].blocks[0]);
  await expect(collectBinary(streamNamedRangeBinary(v6))).rejects.toThrow(
    'Duplicate imported block',
  );
});

it('publishes named-range edits, keeps cross-sheet formulas live and reopens history', async () => {
  const { v6, orders, rates } = fixture();
  const database = 'names-' + crypto.randomUUID();
  let book = await createWorkbook({}, { database });
  let closed = false;
  try {
    await book.importJSON(new Blob([JSON.stringify(v6)]).stream());
    const current = () => book.getSheetById(orders.id)!;
    const value = () => current().range('A66').getValues();
    expect(await value()).toEqual([[24]]);
    const source = book.getSheetById(rates.id)!;
    await source.range('A1').setValues([[15]]);
    expect(await value()).toEqual([[30]]);
    const names = await book.getNamedRanges();
    const revision = book.revision;
    await expect(
      book.setNamedRanges([...names, { ...names[0], id: 'duplicate' }]),
    ).rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
    expect(book.revision).toBe(revision);
    expect(await book.getNamedRanges()).toEqual(v6.namedRanges);
    await book.setNamedRanges(names.map((name) => ({ ...name, target: null })));
    expect(await value()).toEqual([[{ error: '#REF!' }]]);
    expect(await book.undo()).toBe(true);
    expect(await value()).toEqual([[30]]);
    await source.insertRows(0);
    expect((await book.getNamedRanges())[0].target?.range.startRow).toBe(1);
    expect(await value()).toEqual([[30]]);
    const id = book.id;
    await book.close();
    closed = true;
    book = await openWorkbook(id, { database });
    closed = false;
    expect(await value()).toEqual([[30]]);
    expect(await book.undo()).toBe(true);
    expect((await book.getNamedRanges())[0].target?.range.startRow).toBe(0);
    expect(await book.redo()).toBe(true);
    expect((await book.getNamedRanges())[0].target?.range.startRow).toBe(1);
    expect(await book.toNativeJSON()).toMatchObject({
      schemaVersion: 6,
      namedRanges: await book.getNamedRanges(),
    });
    await expect(book.toJSON()).rejects.toMatchObject({ code: 'UNSUPPORTED_FEATURE' });
    const backup = await collectBinary(book.streamBinary());
    await book.verifyMigrationBackup(backup);
    await book.removeSheet(rates.id);
    expect(await value()).toEqual([[{ error: '#REF!' }]]);
    expect(await book.getNamedRanges()).toEqual([{ ...names[0], target: null }]);
  } finally {
    if (!closed) {
      await book.deleteStorage();
      await book.close();
    }
  }
});

it('renames and removes only references bound to the edited definition', async () => {
  const { v6 } = fixture();
  const book = await createWorkbook();
  try {
    await book.importJSON(v6);
    const [orders, rates] = book.getSheets();
    const [global, local] = await book.getNamedRanges();
    await book.setNamedRanges([
      global,
      { ...local, target: { sheetId: orders.id, range: firstCell } },
      { ...global, id: 'global-other', name: 'OtherRate' },
    ]);
    await rates.range('A2:B2').setFormulas([['=unitrate', '=OtherRate']]);
    await orders.range('B66').setFormulas([['=Rates!UNITRATE']]);
    await orders.range('B67').setFormulas([['="UnitRate"']]);
    await orders.range('A66').copyTo(rates.range('A3'), { mode: 'formulas' });
    expect(await rates.range('A3').getValues()).toEqual([[16]]);

    const revision = book.revision;
    await expect(book.renameNamedRange(local.id, 'OtherRate')).rejects.toThrow(
      'would change an existing reference',
    );
    expect(book.revision).toBe(revision);
    expect(await rates.range('A2:B2').getFormulas()).toEqual([['unitrate', 'OtherRate']]);
    await book.renameNamedRange(local.id, 'LocalRate');
    expect(await rates.range('A2:B2').getFormulas()).toEqual([['LocalRate', 'OtherRate']]);
    expect(await orders.range('A66:B66').getFormulas()).toEqual([
      ['UnitRate*2', "'Rates'!LocalRate"],
    ]);
    expect(await orders.range('B67').getFormulas()).toEqual([['"UnitRate"']]);
    expect(await book.getNamedRanges()).toContainEqual({
      ...local,
      name: 'LocalRate',
      target: { sheetId: orders.id, range: firstCell },
    });
    const renamedRevision = book.revision;
    await book.renameNamedRange(local.id, 'LocalRate');
    expect(book.revision).toBe(renamedRevision);

    await book.undo();
    expect(await rates.range('A2:B2').getValues()).toEqual([[8, 12]]);
    await book.removeNamedRange(local.id);
    expect(await rates.range('A2:B2').getValues()).toEqual([[{ error: '#REF!' }, 12]]);
    expect(await orders.range('A66:B66').getValues()).toEqual([[24, { error: '#REF!' }]]);
    expect(await rates.range('A2').getFormulas()).toEqual([['#REF!']]);
    expect(await book.undo()).toBe(true);
    expect(await rates.range('A2').getFormulas()).toEqual([['unitrate']]);
    expect(await book.redo()).toBe(true);
    expect(await rates.range('A2').getValues()).toEqual([[{ error: '#REF!' }]]);
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});

it('rolls back earlier page rewrites when a later formula would bind a shadowing name', async () => {
  const { v6 } = fixture();
  const book = await createWorkbook();
  try {
    await book.importJSON(v6);
    const [orders, rates] = book.getSheets();
    const [global] = await book.getNamedRanges();
    await book.setNamedRanges([
      global,
      { ...global, id: 'local-new', name: 'NewRate', scopeSheetId: rates.id },
    ]);
    await rates.range('A2').setFormulas([['=UnitRate']]);
    await rates.range('B2').setValues([[19]]);
    await book.undo();
    const revision = book.revision;
    await expect(book.renameNamedRange(global.id, 'NewRate')).rejects.toThrow(
      'shadowed where it is referenced',
    );
    expect(book.revision).toBe(revision);
    expect(await orders.range('A66').getFormulas()).toEqual([['UnitRate*2']]);
    expect(await rates.range('A2').getValues()).toEqual([[12]]);
    expect(await book.redo()).toBe(true);
    expect(await rates.range('B2').getValues()).toEqual([[19]]);
    expect((await book.getNamedRanges())[0]).toEqual(global);
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});

it('preserves named rule bindings through relative evaluation, structural edits and native backups', async () => {
  const book = await createWorkbook({
    sheets: [
      { name: 'Orders', rows: 4, columns: 2 },
      { name: 'Rates', rows: 4, columns: 2 },
    ],
  });
  try {
    const [orders, rates] = book.getSheets();
    await orders.range('A1:A2').setValues([[3], [8]]);
    await rates.range('A1').setValues([[8]]);
    const ruleRange = orders.range('A1:A2').bounds;
    const validation = {
      id: 'maximum',
      range: ruleRange,
      rule: {
        kind: 'formula' as const,
        expression: "A1<='Rates'!CeilingValue",
        policy: 'reject' as const,
        allowBlank: false,
      },
    };
    const conditional = {
      id: 'at-maximum',
      range: ruleRange,
      condition: { kind: 'formula' as const, expression: "A1='Rates'!CeilingValue" },
      style: { bold: true },
      stopIfTrue: false,
    };
    await expect(orders.setValidationRules([validation])).rejects.toThrow(
      'Invalid validation formula syntax',
    );
    await expect(orders.setConditionalFormats([conditional])).rejects.toThrow(
      'Invalid conditional formatting formula',
    );
    await book.setNamedRanges([
      {
        id: 'ceiling',
        name: 'CeilingValue',
        scopeSheetId: rates.id,
        target: { sheetId: rates.id, range: firstCell },
      },
    ]);
    await orders.setValidationRules([validation]);
    await orders.setConditionalFormats([conditional]);
    const styles = () => orders.getConditionalStyles('A1:A2');
    expect(await styles()).toEqual([{}, { bold: true }]);
    await expect(rates.range('A1').setValues([[7]])).rejects.toMatchObject({
      code: 'VALIDATION_REJECTED',
    });
    await book.renameNamedRange('ceiling', 'OrderCap');
    await book.renameSheet(rates.id, 'Fee schedule');
    await rates.insertRows(0);
    expect((await orders.getValidationRules())[0].rule).toMatchObject({
      expression: "(A1<='Fee schedule'!OrderCap)",
    });
    expect((await orders.getConditionalFormats())[0].condition).toEqual({
      kind: 'formula',
      expression: "(A1='Fee schedule'!OrderCap)",
    });
    expect(await styles()).toEqual([{}, { bold: true }]);
    await expect(rates.range('A2').setValues([[7]])).rejects.toMatchObject({
      code: 'VALIDATION_REJECTED',
    });

    const native = await book.toNativeJSON();
    const json = JSON.stringify(native);
    await expect(verifyJSON(json)).resolves.toMatchObject({ sheets: 2, cells: 3 });
    await expect(stageNamedRangeFile(native, async () => {})).resolves.toMatchObject({
      schemaVersion: 6,
    });
    const parts = await collectBinary(book.streamBinary());
    await expect(verifyBinary(parts)).resolves.toMatchObject({ sheets: 2, cells: 3 });
    await book.verifyMigrationBackup(parts);
    const restore = await createWorkbook();
    try {
      for (const imported of [() => restore.importJSON(json), () => restore.importBinary(parts)]) {
        await imported();
        const [first, second] = restore.getSheets();
        expect(await first.getValidationRules()).toEqual(await orders.getValidationRules());
        expect(await first.getConditionalStyles('A1:A2')).toEqual([{}, { bold: true }]);
        await expect(second.range('A2').setValues([[7]])).rejects.toMatchObject({
          code: 'VALIDATION_REJECTED',
        });
      }
    } finally {
      await restore.deleteStorage();
      await restore.close();
    }

    const revision = book.revision;
    await expect(book.removeNamedRange('ceiling')).rejects.toMatchObject({
      code: 'VALIDATION_REJECTED',
    });
    expect(book.revision).toBe(revision);
    await orders.setValidationRules([]);
    await book.removeNamedRange('ceiling');
    expect((await orders.getConditionalFormats())[0].condition).toMatchObject({
      expression: '(A1=#REF!)',
    });
    expect(await styles()).toEqual([{}, {}]);
    await book.undo();
    expect(await styles()).toEqual([{}, { bold: true }]);
  } finally {
    await book.deleteStorage();
    await book.close();
  }
});
