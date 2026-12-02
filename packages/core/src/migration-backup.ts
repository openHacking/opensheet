import { BinaryReader } from './binary-file.js';
import { encodeNativeExportPage, type ColumnPage } from './block-codec.js';
import { assert } from './types.js';
import { abortable, verificationYield } from './verification-yield.js';
import type { NativeWorkbookFile } from './validation-file-migration.js';

export function sameBackupJSON(expected: unknown, actual: unknown): boolean {
  if (expected === actual) return true;
  if (
    expected === null ||
    actual === null ||
    typeof expected !== 'object' ||
    typeof actual !== 'object'
  )
    return false;
  if (Array.isArray(expected) !== Array.isArray(actual)) return false;
  const left = expected as Record<string, unknown>,
    right = actual as Record<string, unknown>;
  const keys = Object.keys(left);
  return (
    keys.length === Object.keys(right).length &&
    keys.every((key) => Object.hasOwn(right, key) && sameBackupJSON(left[key], right[key]))
  );
}

/** Match a separately saved native export without depending on frame compression or order. */
export async function openMigrationBackup(
  input: Blob,
  expected: NativeWorkbookFile,
  addressCount: number,
  styles: ReadonlyMap<string, string>,
  keepCached: boolean,
  signal: AbortSignal,
) {
  const backup = await abortable(BinaryReader.open(input), signal);
  assert(
    sameBackupJSON(expected, backup.metadata),
    'BACKUP_MISMATCH',
    'Backup metadata differs from the saved workbook revision',
  );
  assert(backup.directory.length === addressCount, 'BACKUP_MISMATCH', 'Backup page count differs');
  const positions = new Map(
    backup.directory.map(({ sheet, row, column }, index) => [
      `${expected.sheets[sheet].id}/${row}/${column}`,
      index,
    ]),
  );
  const checkpoint = verificationYield(signal);
  return async (address: string, page: ColumnPage): Promise<void> => {
    const index = positions.get(address);
    assert(index !== undefined, 'BACKUP_MISMATCH', 'Backup is missing a saved workbook page');
    const actual = await abortable(backup.page(index, { signal }), signal);
    const encoded = encodeNativeExportPage(page, styles, keepCached);
    assert(actual.length === encoded.length, 'BACKUP_MISMATCH', 'Backup page contents differ');
    for (let start = 0; start < encoded.length; start += 65536) {
      const end = Math.min(start + 65536, encoded.length);
      for (let i = start; i < end; i++)
        assert(actual[i] === encoded[i], 'BACKUP_MISMATCH', 'Backup page contents differ');
      await checkpoint();
    }
  };
}
