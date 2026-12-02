import { BinaryReader } from './binary-file.js';
import { decodeVerifiedBinaryPage } from './binary-verify.js';
import { decodeFileCells, decodeFileMetadata, encodeFileCells } from './file-codec.js';
import { parseWorkbookJSON } from './json-stream.js';
import { sameBackupJSON } from './migration-backup.js';
import { assert } from './types.js';
import { decodeValidationMetadata } from './validation-file-migration.js';
import { abortable, verificationYield } from './verification-yield.js';

async function openSource(input: Blob, signal?: AbortSignal) {
  const reader = await abortable(BinaryReader.open(input), signal);
  assert(
    reader.metadata.schemaVersion === 3,
    'UNSUPPORTED_FEATURE',
    'Conversion requires a schema 3 backup',
  );
  const snapshot = decodeFileMetadata(reader.metadata);
  const ids = Object.keys(snapshot.styles);
  const styles = new Set(ids);
  const styleIndices = new Map(ids.map((id, index) => [id, index]));
  const axes = snapshot.sheets.map((sheet) => ({
    rows: new Set(sheet.rowOrder),
    columns: new Set(sheet.columnOrder),
  }));
  const read = async (index: number) => {
    const { sheet, row, column } = reader.directory[index];
    const bytes = await abortable(reader.page(index, { signal }), signal);
    const { rows, columns } = axes[sheet];
    const cells = decodeVerifiedBinaryPage(bytes, row, column, rows, columns, styles);
    const data = encodeFileCells(Object.values(cells), styleIndices);
    return { row, column, data };
  };
  return { reader, ids, styleIndices, axes, read };
}

/** Stream the experimental JSON schema 4 without materializing native cell pages. */
export async function* streamValidationUpgrade(
  input: Blob,
  signal?: AbortSignal,
): AsyncGenerator<string> {
  signal?.throwIfAborted();
  const { reader, read } = await openSource(input, signal);
  const { sheets, ...header } = reader.metadata;
  const bySheet: number[][] = sheets.map(() => []);
  reader.directory.forEach(({ sheet }, index) => bySheet[sheet].push(index));
  const checkpoint = verificationYield(signal);

  yield JSON.stringify({ ...header, schemaVersion: 4 }).slice(0, -1) + ',"sheets":[';
  for (let sheet = 0; sheet < sheets.length; sheet++) {
    await checkpoint();
    const { blocks: _blocks, ...metadata } = sheets[sheet];
    yield (sheet ? ',' : '') +
      JSON.stringify({ ...metadata, validation: [] }).slice(0, -1) +
      ',"blocks":[';
    let first = true;
    for (const index of bySheet[sheet]) {
      await checkpoint();
      const block = await read(index);
      yield (first ? '' : ',') + JSON.stringify(block);
      first = false;
    }
    yield ']}';
  }
  signal?.throwIfAborted();
  yield ']}';
}

/** Verify a provisional backup independently of the converter before any import staging. */
export async function verifyValidationUpgrade(
  source: Blob,
  candidate: Blob,
  signal?: AbortSignal,
  retainRules = false,
): Promise<void> {
  signal?.throwIfAborted();
  const { reader, ids, styleIndices, axes, read } = await openSource(source, signal);
  const remaining = new Map(
    reader.directory.map(({ sheet, row, column }, index) => [`${sheet}/${row}/${column}`, index]),
  );
  const checkpoint = verificationYield(signal);
  for await (const item of parseWorkbookJSON(candidate, { signal })) {
    await checkpoint();
    if ('metadata' in item) {
      const { file: metadata } = decodeValidationMetadata(item.metadata, retainRules);
      assert(
        sameBackupJSON(reader.metadata, metadata),
        'BACKUP_MISMATCH',
        'Converted backup metadata differs',
      );
      assert(remaining.size === 0, 'BACKUP_MISMATCH', 'Converted backup is missing pages');
      continue;
    }
    const { sheet, block } = item;
    const address = `${sheet}/${block.row}/${block.column}`;
    const index = remaining.get(address);
    assert(
      index !== undefined,
      'BACKUP_MISMATCH',
      'Converted backup has an unexpected or duplicate page',
    );
    const { rows, columns } = axes[sheet];
    const cells = decodeFileCells(block, ids, rows, columns);
    const expected = await read(index);
    assert(
      sameBackupJSON(expected.data, encodeFileCells(Object.values(cells), styleIndices)),
      'BACKUP_MISMATCH',
      'Converted backup page contents differ',
    );
    remaining.delete(address);
  }
  signal?.throwIfAborted();
}
