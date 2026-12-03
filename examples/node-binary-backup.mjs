import { openAsBlob } from 'node:fs';
import { BinaryReader, verifyBinary } from '@opensheetjs/core';

const [path, pageIndex, ...extra] = process.argv.slice(2);
if (!path || extra.length)
  throw new Error('Usage: node node-binary-backup.mjs WORKBOOK.opensheet [PAGE_INDEX]');

const source = await openAsBlob(path);
if (pageIndex === undefined) {
  console.log(JSON.stringify(await verifyBinary(source)));
} else {
  const index = Number(pageIndex);
  if (!/^\d+$/.test(pageIndex) || !Number.isSafeInteger(index))
    throw new Error('PAGE_INDEX must be a nonnegative integer');
  const reader = await BinaryReader.open(source);
  const page = await reader.page(index);
  const { sheet, row, column } = reader.directory[index];
  console.log(
    JSON.stringify({
      schemaVersion: reader.metadata.schemaVersion,
      pages: reader.directory.length,
      page: {
        index,
        sheet: reader.metadata.sheets[sheet].name,
        blockRow: row,
        blockColumn: column,
        decodedBytes: page.byteLength,
      },
    }),
  );
}
