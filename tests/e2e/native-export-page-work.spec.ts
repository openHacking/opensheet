import { expect, test } from '@playwright/test';

const core = `/@fs${process.cwd()}/packages/core/src`;

test('native binary export keeps packed columns through style and cache changes', async ({
  page,
}, testInfo) => {
  await page.goto('/');
  const result = await page.evaluate(async (core) => {
    const { Workbook, createWorkbook, createWorkbookFile }: typeof import('@opensheetjs/core') =
      await import(/* @vite-ignore */ `${core}/index.ts`);
    const { BinaryReader }: typeof import('../../packages/core/src/binary-file.js') = await import(
      /* @vite-ignore */ `${core}/binary-file.ts`
    );
    const { ColumnPage, decodeBlock }: typeof import('../../packages/core/src/block-codec.js') =
      await import(/* @vite-ignore */ `${core}/block-codec.ts`);
    const file = createWorkbookFile({ sheets: [{ name: 'Data', rows: 130, columns: 2 }] });
    file.styles = [{ italic: true }, { bold: true }];
    file.sheets[0].blocks = [
      {
        row: 0,
        column: 0,
        data: { numbers: { positions: [0], values: [0] }, negativeZero: [0] },
      },
      {
        row: 1,
        column: 0,
        data: {
          numbers: { positions: [0], values: [42] },
          booleans: { positions: [1], values: [false] },
          styles: [[0, 1, 1]],
          notes: { positions: [0], values: ['Keep this note'] },
        },
      },
      {
        row: 2,
        column: 0,
        data: {
          formulas: { positions: [0], values: ['TYPE(1)'] },
          cached: { positions: [0], values: [{ type: 'number', value: 0 }] },
          cachedNegativeZero: [0],
        },
      },
    ];
    const book = await new Workbook(file).ready();
    const restored = await createWorkbook();
    const id = book.getSheets()[0].id;
    const equals = (a: Uint8Array, b: Uint8Array) =>
      a.length === b.length && a.every((byte, index) => byte === b[index]);
    const sections = (bytes: Uint8Array) => {
      const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
      return bytes.subarray(Math.ceil((8 + view.getUint32(4, true)) / 8) * 8);
    };
    const readSource = (row: number): Promise<Uint8Array> =>
      book['rpc']('exportBlock', [`${id}/${row}/0`, book.revision]);
    const exportBinary = async () => {
      const original = Object.getOwnPropertyDescriptor(ColumnPage.prototype, 'cells')!;
      let maps = 0;
      Object.defineProperty(ColumnPage.prototype, 'cells', {
        ...original,
        get() {
          maps++;
          return original.get!.call(this);
        },
      });
      try {
        const chunks: BlobPart[] = [];
        for await (const bytes of book.streamBinary()) chunks.push(bytes as BlobPart);
        return { blob: new Blob(chunks), maps };
      } finally {
        Object.defineProperty(ColumnPage.prototype, 'cells', original);
      }
    };
    const negativeZero = (input: { type: string; value?: unknown } | undefined) =>
      input?.type === 'number' && Object.is(input.value, -0);
    try {
      const source = await Promise.all([readSource(0), readSource(1), readSource(2)]);
      const first = await exportBinary();
      const fresh = await BinaryReader.open(first.blob);
      const [unstyled, styled, cached] = await Promise.all(
        fresh.directory.map((_, index) => fresh.page(index)),
      );
      await restored.importBinary(first.blob);
      const [restoredSheet] = restored.getSheets();
      const freshCell = await restored.getCell(restoredSheet.id, 128, 0);
      const styledCell = await restored.getCell(restoredSheet.id, 64, 0);
      await book
        .getSheets()[0]
        .range('B1')
        .setValues([[1]]);
      const second = await exportBinary();
      const edited = await BinaryReader.open(second.blob);
      const editedCached = await edited.page(2);
      await restored.importBinary(second.blob);
      const staleCell = await restored.getCell(restored.getSheets()[0].id, 128, 0);
      return {
        maps: [first.maps, second.maps],
        unchangedFrame: equals(source[0], unstyled),
        unstyledNegativeZero: negativeZero(decodeBlock(unstyled).cell(0)?.input),
        originalStyles: decodeBlock(source[1]).styles,
        remappedStyles: decodeBlock(styled).styles,
        styledSectionsIntact: equals(sections(source[1]), sections(styled)),
        cachedFrameIntact: equals(source[2], cached),
        cacheSectionsIntact: equals(sections(source[2]), sections(editedCached)),
        restoredNegativeZero: negativeZero(freshCell?.cached),
        styledCell: {
          input: styledCell?.input,
          style: restored.getStyle(styledCell?.styleId),
          note: styledCell?.note,
          neighbor: decodeBlock(styled).cell(1)?.input,
        },
        formula: staleCell?.input,
        staleCacheRemoved: staleCell?.cached === undefined,
        sourceCacheIntact: negativeZero(decodeBlock(await readSource(2)).cell(0)?.cached),
      };
    } finally {
      await restored.deleteStorage();
      await book.deleteStorage();
    }
  }, core);
  await testInfo.attach('native-export-page-work', {
    body: JSON.stringify(result),
    contentType: 'application/json',
  });
  expect(result).toEqual({
    maps: [0, 0],
    unchangedFrame: true,
    unstyledNegativeZero: true,
    originalStyles: ['s1'],
    remappedStyles: ['s0'],
    styledSectionsIntact: true,
    cachedFrameIntact: true,
    cacheSectionsIntact: true,
    restoredNegativeZero: true,
    styledCell: {
      input: { type: 'number', value: 42 },
      style: { bold: true },
      note: 'Keep this note',
      neighbor: { type: 'boolean', value: false },
    },
    formula: { type: 'formula', expression: 'TYPE(1)' },
    staleCacheRemoved: true,
    sourceCacheIntact: true,
  });
});
