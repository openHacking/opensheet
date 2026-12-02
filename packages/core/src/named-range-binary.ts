import { writeBinary } from './binary-file.js';
import { encodeBlock } from './block-codec.js';
import { decodeFileCells } from './file-codec.js';
import { decodeNamedRangeMetadata, type NamedRangeWorkbookFile } from './named-range-file.js';
import { BLOCK_COLUMNS, BLOCK_ROWS } from './storage.js';
import { assert } from './types.js';

/** Encode a materialized schema-6 JSON file as an OSB6 stream. */
export async function* streamNamedRangeBinary(
  file: NamedRangeWorkbookFile,
  options: { signal?: AbortSignal } = {},
) {
  const { signal } = options;
  signal?.throwIfAborted();
  assert(file && Array.isArray(file.sheets), 'INVALID_ARGUMENT', 'Invalid workbook file');
  const metadata = { ...file, sheets: file.sheets.map((sheet) => ({ ...sheet, blocks: [] })) };
  const { snapshot, namedRanges } = decodeNamedRangeMetadata(metadata);
  const styles = Object.keys(snapshot.styles);
  async function* pages() {
    for (let sheet = 0; sheet < snapshot.sheets.length; sheet++) {
      signal?.throwIfAborted();
      const axis = snapshot.sheets[sheet];
      const rows = new Set(axis.rowOrder);
      const columns = new Set(axis.columnOrder);
      const seen = new Set<string>();
      const { blocks } = file.sheets[sheet];
      assert(Array.isArray(blocks), 'INVALID_ARGUMENT', 'Invalid sheet blocks');
      for (const block of blocks) {
        signal?.throwIfAborted();
        const cells = decodeFileCells(block, styles, rows, columns);
        const { row, column } = block;
        const address = `${row}/${column}`;
        assert(!seen.has(address), 'INVALID_ARGUMENT', 'Duplicate imported block');
        seen.add(address);
        const bytes = encodeBlock(cells, [row * BLOCK_ROWS], [column * BLOCK_COLUMNS], {});
        yield { sheet, row, column, bytes };
      }
    }
  }
  yield* writeBinary({ ...metadata, namedRanges }, pages(), signal);
}
