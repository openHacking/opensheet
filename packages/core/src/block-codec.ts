import { parseFormula } from '@opensheetjs/formula';
import { assert, key, LIMITS, OpenSheetError, type CellRecord, type CellInput } from './types.js';
import { encodeFileCells, decodeFileCells, type FileBlockData } from './file-codec.js';
export type EncodedBlock = Uint8Array;
const encoder = new TextEncoder();
const decoder = new TextDecoder('utf-8', { fatal: true });
// String columns contain independent values, not UTF-8 files with a BOM.
const valueDecoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const MAX_PAGE_BYTES = 32 * 1024 * 1024;
function decodeText(bytes: Uint8Array, preserveBOM = false): string {
  try {
    return (preserveBOM ? valueDecoder : decoder).decode(bytes);
  } catch {
    throw new OpenSheetError('CORRUPT_STORAGE', 'Invalid page UTF-8');
  }
}
const kinds = ['numbers', 'strings', 'booleans', 'formulas', 'errors'] as const;
type Kind = (typeof kinds)[number];
function columnInput(name: Kind, value: unknown): CellInput {
  switch (name) {
    case 'numbers':
      return { type: 'number', value: value as number };
    case 'strings':
      return { type: 'string', value: value as string };
    case 'booleans':
      return { type: 'boolean', value: value as boolean };
    case 'formulas':
      return { type: 'formula', expression: value as string };
    case 'errors':
      return { type: 'error', code: value as string };
  }
}
type Section = {
  name: Kind;
  positions: { mode: number; count: number; offset: number; bytes: number };
  type: number;
  offset: number;
  bytes: number;
};
const align = (n: number) => Math.ceil(n / 8) * 8;
function zeroPadding(buffer: Uint8Array, start: number, end: number) {
  for (let i = start; i < end; i++) if (buffer[i] !== 0) return false;
  return true;
}
const bitmap = (indices: number[], length: number) => {
  const bytes = new Uint8Array(Math.ceil(length / 8));
  for (const i of indices) bytes[i >> 3] |= 1 << (i & 7);
  return bytes;
};
function positions(indices: number[]) {
  const runs: number[] = [];
  for (const i of indices) {
    if (runs.length && runs.at(-2)! + runs.at(-1)! === i) runs[runs.length - 1]++;
    else runs.push(i, 1);
  }
  const little = (values: number[]) => {
    const bytes = new Uint8Array(values.length * 2),
      view = new DataView(bytes.buffer);
    values.forEach((value, i) => view.setUint16(i * 2, value, true));
    return bytes;
  };
  const list = little(indices),
    run = little(runs),
    bits = bitmap(indices, 2048);
  if (run.byteLength < list.byteLength && run.byteLength <= bits.byteLength)
    return { mode: 1, bytes: run };
  if (bits.byteLength < list.byteLength) return { mode: 2, bytes: bits };
  return { mode: 0, bytes: list };
}
function numbers(values: number[]) {
  const integers = values.every((v) => Number.isInteger(v) && !Object.is(v, -0));
  let data: Int8Array | Int16Array | Int32Array | Float64Array;
  if (integers && values.every((v) => v >= -128 && v <= 127)) data = new Int8Array(values);
  else if (integers && values.every((v) => v >= -32768 && v <= 32767))
    data = new Int16Array(values);
  else if (integers && values.every((v) => v >= -2147483648 && v <= 2147483647))
    data = new Int32Array(values);
  else data = new Float64Array(values);
  // Persisted numeric bytes are little endian on every platform.
  const bytes = new Uint8Array(data.byteLength),
    view = new DataView(bytes.buffer);
  values.forEach((v, i) => {
    if (data.BYTES_PER_ELEMENT === 1) view.setInt8(i, v);
    else if (data.BYTES_PER_ELEMENT === 2) view.setInt16(i * 2, v, true);
    else if (data.BYTES_PER_ELEMENT === 4) view.setInt32(i * 4, v, true);
    else view.setFloat64(i * 8, v, true);
  });
  return { type: data.BYTES_PER_ELEMENT, bytes };
}
const utf16 = (text: string) => {
  const bytes = new Uint8Array(text.length * 2),
    view = new DataView(bytes.buffer);
  for (let i = 0; i < text.length; i++) view.setUint16(i * 2, text.charCodeAt(i), true);
  return bytes;
};
function strings(values: string[]) {
  const wide = values.some((v) =>
    /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(v),
  );
  const unique = [...new Set(values)],
    encode = wide ? utf16 : (s: string) => encoder.encode(s);
  const pack = (texts: string[], dictionary: boolean) => {
    const parts = texts.map(encode),
      arenaBytes = parts.reduce((n, b) => n + b.byteLength, 0);
    const header = 4 + (dictionary ? values.length * 2 : 0) + (texts.length + 1) * 4;
    const bytes = new Uint8Array(header + arenaBytes),
      view = new DataView(bytes.buffer);
    view.setUint32(0, texts.length, true);
    let cursor = 4;
    if (dictionary) {
      const map = new Map(texts.map((v, i) => [v, i]));
      values.forEach((v, i) => view.setUint16(cursor + i * 2, map.get(v)!, true));
      cursor += values.length * 2;
    }
    let offset = 0;
    parts.forEach((part, i) => {
      view.setUint32(cursor + i * 4, offset, true);
      bytes.set(part, header + offset);
      offset += part.byteLength;
    });
    view.setUint32(cursor + texts.length * 4, offset, true);
    return { type: (wide ? 16 : 0) + (dictionary ? 1 : 0), bytes };
  };
  const plain = pack(values, false),
    dict = pack(unique, true);
  return dict.bytes.byteLength < plain.bytes.byteLength ? dict : plain;
}
export function encodeBlock(
  cells: Record<string, CellRecord>,
  rowIds: number[],
  columnIds: number[],
  _dependencies: Record<string, unknown>,
): EncodedBlock {
  const values = Object.values(cells),
    row = Math.floor((values[0]?.rowId ?? rowIds[0] ?? 0) / 64),
    column = Math.floor((values[0]?.columnId ?? columnIds[0] ?? 0) / 32);
  assert(
    values.every((c) => Math.floor(c.rowId / 64) === row && Math.floor(c.columnId / 32) === column),
    'INVALID_ARGUMENT',
    'Cells cross page boundaries',
  );
  const styles = [...new Set(values.flatMap((c) => (c.styleId === undefined ? [] : [c.styleId])))];
  const data = encodeFileCells(values, new Map(styles.map((s, i) => [s, i])));
  const sections: Section[] = [],
    buffers: Uint8Array[] = [];
  let offset = 0;
  for (const name of kinds) {
    const col = data[name];
    if (!col) continue;
    const pos = positions(col.positions);
    const vals =
      name === 'numbers'
        ? numbers(
            (col.values as number[]).map((v, i) =>
              data.negativeZero?.includes(col.positions[i]) ? -0 : v,
            ),
          )
        : name === 'booleans'
          ? {
              type: 0,
              bytes: bitmap(
                col.values.flatMap((v, i) => (v ? [i] : [])),
                col.values.length,
              ),
            }
          : strings(col.values as string[]);
    const section: Section = {
      name,
      positions: { mode: pos.mode, count: col.positions.length, offset, bytes: pos.bytes.length },
      type: vals.type,
      offset: 0,
      bytes: vals.bytes.length,
    };
    buffers.push(pos.bytes);
    offset += align(pos.bytes.length);
    section.offset = offset;
    buffers.push(vals.bytes);
    offset += align(vals.bytes.length);
    sections.push(section);
    delete data[name];
  }
  delete data.negativeZero;
  const meta = encoder.encode(JSON.stringify({ row, column, styles, data, sections }));
  assert(
    align(8 + meta.length) + offset <= MAX_PAGE_BYTES,
    'LIMIT_EXCEEDED',
    'Page exceeds 32 MiB working budget',
  );
  const header = align(8 + meta.length),
    result = new Uint8Array(header + offset),
    view = new DataView(result.buffer);
  result.set([79, 83, 80, 3]);
  view.setUint32(4, meta.length, true);
  result.set(meta, 8);
  let cursor = header;
  for (const bytes of buffers) {
    result.set(bytes, cursor);
    cursor += align(bytes.length);
  }
  return result;
}
// JSON renders unsigned typed arrays as objects with decimal keys and values.
// Count their entries without creating the expanded JSON strings.
function typedArrayJSONEntriesBytes(array: Uint8Array | Uint16Array) {
  let bytes = Math.max(0, array.length - 1);
  for (let start = 0, boundary = 10, digits = 1; start < array.length; boundary *= 10, digits++) {
    const end = Math.min(boundary, array.length);
    bytes += (end - start) * (digits + 3);
    start = end;
  }
  for (let i = 0; i < array.length; i++) {
    const value = array[i];
    bytes += value < 10 ? 1 : value < 100 ? 2 : value < 1000 ? 3 : value < 10000 ? 4 : 5;
  }
  return bytes;
}
export class ColumnPage {
  readonly dependencies: Record<string, unknown> = {};
  readonly row: number;
  readonly column: number;
  readonly styles: string[];
  readonly hasCachedValues: boolean;
  readonly reusableExportPayload: boolean;
  private extra: Record<string, CellRecord>;
  private columns: Array<{
    name: Kind;
    positions: Uint16Array;
    value: (index: number) => unknown;
  }> = [];
  private readonly decodedBytes: number;
  private orderedOffsets?: Uint16Array;
  get bytes() {
    return this.decodedBytes + (this.orderedOffsets?.byteLength ?? 0);
  }
  editPlanningBytes() {
    const { buffer, columns, orderedOffsets, ...rest } = this;
    // Preserve the existing JSON-based edit budget, including sparse metadata and
    // any offset index populated by an earlier scan.
    const skeleton = {
      ...rest,
      buffer: {},
      columns: columns.map(({ name }) => ({ name, positions: {} })),
      ...(orderedOffsets ? { orderedOffsets: {} } : {}),
    };
    return (
      encoder.encode(JSON.stringify(skeleton)).byteLength +
      typedArrayJSONEntriesBytes(buffer) +
      columns.reduce((total, column) => total + typedArrayJSONEntriesBytes(column.positions), 0) +
      (orderedOffsets ? typedArrayJSONEntriesBytes(orderedOffsets) : 0)
    );
  }
  constructor(readonly buffer: Uint8Array) {
    assert(
      buffer.length >= 8 &&
        buffer[0] === 79 &&
        buffer[1] === 83 &&
        buffer[2] === 80 &&
        buffer[3] === 3,
      'CORRUPT_STORAGE',
      'Unsupported page format',
    );
    const view = new DataView(buffer.buffer, buffer.byteOffset, buffer.byteLength),
      size = view.getUint32(4, true),
      base = align(8 + size);
    assert(base <= buffer.length, 'CORRUPT_STORAGE', 'Invalid page header');
    const text = decodeText(buffer.subarray(8, 8 + size));
    let meta: any;
    try {
      meta = JSON.parse(text);
    } catch {
      throw new OpenSheetError('CORRUPT_STORAGE', 'Invalid page metadata JSON');
    }
    const object = (value: unknown): value is Record<string, unknown> =>
      value !== null && typeof value === 'object' && !Array.isArray(value);
    assert(
      object(meta) &&
        Object.keys(meta).every((name) =>
          ['row', 'column', 'styles', 'data', 'sections'].includes(name),
        ) &&
        typeof meta.row === 'number' &&
        Number.isInteger(meta.row) &&
        typeof meta.column === 'number' &&
        Number.isInteger(meta.column) &&
        Array.isArray(meta.styles) &&
        meta.styles.every((style: unknown) => typeof style === 'string') &&
        object(meta.data) &&
        Array.isArray(meta.sections),
      'CORRUPT_STORAGE',
      'Invalid page metadata',
    );
    this.row = meta.row;
    this.column = meta.column;
    this.styles = meta.styles;
    const data: FileBlockData = meta.data;
    const inlineKinds = new Set(kinds.filter((name) => Object.hasOwn(data, name)));
    this.hasCachedValues = data.cached !== undefined || data.cachedNegativeZero !== undefined;
    let reusable = inlineKinds.size === 0 && zeroPadding(buffer, 8 + size, base);
    let previousEnd = 0;
    let sectionTextBytes = 0;
    for (const section of meta.sections as Section[]) {
      assert(
        object(section) &&
          Object.keys(section).every((name) =>
            ['name', 'positions', 'type', 'offset', 'bytes'].includes(name),
          ) &&
          object(section.positions) &&
          Object.keys(section.positions).every((name) =>
            ['mode', 'count', 'offset', 'bytes'].includes(name),
          ) &&
          kinds.includes(section.name) &&
          !Object.hasOwn(data, section.name) &&
          !this.columns.some((c) => c.name === section.name) &&
          Number.isInteger(section.positions.count) &&
          section.positions.count > 0 &&
          section.positions.count <= 2048,
        'CORRUPT_STORAGE',
        'Invalid page section',
      );
      const bounds = (offset: number, bytes: number) => {
        assert(
          Number.isInteger(offset) &&
            Number.isInteger(bytes) &&
            offset >= previousEnd &&
            bytes >= 0 &&
            base + offset + bytes <= buffer.length,
          'CORRUPT_STORAGE',
          'Invalid page offsets',
        );
        reusable &&=
          offset === align(previousEnd) && zeroPadding(buffer, base + previousEnd, base + offset);
        previousEnd = offset + bytes;
      };
      bounds(section.positions.offset, section.positions.bytes);
      const pview = new DataView(
          buffer.buffer,
          buffer.byteOffset + base + section.positions.offset,
          section.positions.bytes,
        ),
        list: number[] = [];
      if (section.positions.mode === 0) {
        assert(
          pview.byteLength === section.positions.count * 2,
          'CORRUPT_STORAGE',
          'Position length',
        );
        for (let i = 0; i < section.positions.count; i++) list.push(pview.getUint16(i * 2, true));
      } else if (section.positions.mode === 1) {
        assert(pview.byteLength % 4 === 0, 'CORRUPT_STORAGE', 'Run length');
        for (let i = 0; i < pview.byteLength; i += 4) {
          const start = pview.getUint16(i, true),
            count = pview.getUint16(i + 2, true);
          assert(
            count > 0 &&
              start + count <= 2048 &&
              list.length + count <= section.positions.count &&
              (list.length === 0 || list[list.length - 1] < start),
            'CORRUPT_STORAGE',
            'Invalid position run',
          );
          for (let j = 0; j < count; j++) list.push(start + j);
        }
      } else {
        assert(
          section.positions.mode === 2 && pview.byteLength === 256,
          'CORRUPT_STORAGE',
          'Bitmap length',
        );
        for (let i = 0; i < 2048; i++) if (pview.getUint8(i >> 3) & (1 << (i & 7))) list.push(i);
      }
      assert(
        list.length === section.positions.count &&
          list.every((v, i) => v < 2048 && (i === 0 || list[i - 1] < v)),
        'CORRUPT_STORAGE',
        'Invalid page positions',
      );
      bounds(section.offset, section.bytes);
      const vview = new DataView(
          buffer.buffer,
          buffer.byteOffset + base + section.offset,
          section.bytes,
        ),
        count = list.length;
      let value: (index: number) => unknown;
      if (section.name === 'numbers') {
        assert(
          [1, 2, 4, 8].includes(section.type) && vview.byteLength === count * section.type,
          'CORRUPT_STORAGE',
          'Numeric length',
        );
        value = (i) =>
          section.type === 1
            ? vview.getInt8(i)
            : section.type === 2
              ? vview.getInt16(i * 2, true)
              : section.type === 4
                ? vview.getInt32(i * 4, true)
                : vview.getFloat64(i * 8, true);
      } else if (section.name === 'booleans') {
        assert(
          section.type === 0 && vview.byteLength === Math.ceil(count / 8),
          'CORRUPT_STORAGE',
          'Boolean length',
        );
        value = (i) => !!(vview.getUint8(i >> 3) & (1 << (i & 7)));
      } else {
        assert(
          [0, 1, 16, 17].includes(section.type) && vview.byteLength >= 4,
          'CORRUPT_STORAGE',
          'String type',
        );
        const dict = section.type % 16 === 1,
          wide = section.type >= 16,
          n = vview.getUint32(0, true),
          offsets = 4 + (dict ? count * 2 : 0),
          arena = offsets + (n + 1) * 4;
        assert(
          n > 0 && n <= count && (!dict ? n === count : true) && arena <= vview.byteLength,
          'CORRUPT_STORAGE',
          'String directory',
        );
        let prev = 0;
        for (let i = 0; i <= n; i++) {
          const at = vview.getUint32(offsets + i * 4, true);
          assert(
            (i === 0 ? at === 0 : at >= prev) &&
              arena + at <= vview.byteLength &&
              (!wide || at % 2 === 0),
            'CORRUPT_STORAGE',
            'String offset',
          );
          if (i > 0) {
            const maxCharacters = section.name === 'errors' ? 50 : LIMITS.text;
            assert(
              at - prev <= maxCharacters * (wide ? 2 : 3),
              'LIMIT_EXCEEDED',
              'Page string exceeds text limit',
            );
          }
          prev = at;
        }
        assert(arena + prev === vview.byteLength, 'CORRUPT_STORAGE', 'Trailing string bytes');
        value = (i) => {
          const index = dict ? vview.getUint16(4 + i * 2, true) : i;
          assert(index < n, 'CORRUPT_STORAGE', 'String dictionary index');
          const start = vview.getUint32(offsets + index * 4, true),
            end = vview.getUint32(offsets + (index + 1) * 4, true);
          if (!wide)
            return decodeText(
              new Uint8Array(vview.buffer, vview.byteOffset + arena + start, end - start),
              true,
            );
          let text = '';
          for (let p = start; p < end; p += 2)
            text += String.fromCharCode(vview.getUint16(arena + p, true));
          return text;
        };
      }
      this.columns.push({ name: section.name, positions: new Uint16Array(list), value });
      const decodedValues: unknown[] = [];
      for (let i = 0; i < list.length; i++) {
        const decoded = value(i);
        if (typeof decoded === 'string') {
          assert(
            decoded.length <= (section.name === 'errors' ? 50 : LIMITS.text),
            'LIMIT_EXCEEDED',
            'Page string exceeds text limit',
          );
          sectionTextBytes += decoded.length * 3;
          assert(
            sectionTextBytes <= 32 * 1024 * 1024,
            'LIMIT_EXCEEDED',
            'Page text exceeds 32 MiB working budget',
          );
        }
        decodedValues.push(decoded);
      }
      (data as any)[section.name] = { positions: list, values: decodedValues };
    }
    this.reusableExportPayload =
      reusable &&
      buffer.length === base + align(previousEnd) &&
      zeroPadding(buffer, base + previousEnd, buffer.length);
    this.extra = decodeFileCells(
      { row: this.row, column: this.column, data },
      this.styles,
      undefined,
      undefined,
      inlineKinds.size === 0,
    );
    // Validate once, then retain only sparse properties. Scalar objects never live in the page cache.
    for (const cell of Object.values(this.extra)) {
      if (cell.input.type === 'formula') {
        try {
          this.dependencies[key(cell.rowId, cell.columnId)] = parseFormula(cell.input.expression);
        } catch {
          this.dependencies[key(cell.rowId, cell.columnId)] = null;
        }
      }
      const kind = {
        number: 'numbers',
        string: 'strings',
        boolean: 'booleans',
        formula: 'formulas',
        error: 'errors',
        blank: undefined,
      }[cell.input.type] as Kind | undefined;
      if (cell.input.type !== 'blank' && (!kind || !inlineKinds.has(kind)))
        delete (cell as Partial<CellRecord>).input;
      if (Object.keys(cell).length === 2) delete this.extra[key(cell.rowId, cell.columnId)];
    }
    this.decodedBytes =
      buffer.byteLength +
      this.columns.reduce((n, c) => n + c.positions.byteLength + 128, 0) +
      JSON.stringify(this.extra).length * 2 +
      Object.keys(this.extra).length * 192 +
      JSON.stringify(this.dependencies).length * 6 +
      1024;
  }
  cell(offset: number): CellRecord | undefined {
    const rowId = this.row * 64 + Math.floor(offset / 32),
      columnId = this.column * 32 + (offset % 32);
    let input: CellInput | undefined;
    for (const col of this.columns) {
      let low = 0,
        high = col.positions.length;
      while (low < high) {
        const mid = (low + high) >>> 1;
        if (col.positions[mid] < offset) low = mid + 1;
        else high = mid;
      }
      if (col.positions[low] !== offset) continue;
      input = columnInput(col.name, col.value(low));
      break;
    }
    const extra = this.extra[key(rowId, columnId)];
    if (!input && !extra) return;
    return { ...extra, rowId, columnId, input: input ?? extra?.input ?? { type: 'blank' } };
  }
  /** Scan occupied cells without constructing a page map or binary-searching each column. */
  *records(
    formulasOnly = false,
    materializedCell?: (position: string) => CellRecord | undefined,
  ): IterableIterator<CellRecord> {
    for (const column of this.columns) {
      if (formulasOnly && column.name !== 'formulas') continue;
      for (let index = 0; index < column.positions.length; index++) {
        const offset = column.positions[index];
        const rowId = this.row * 64 + Math.floor(offset / 32);
        const columnId = this.column * 32 + (offset % 32);
        const position = key(rowId, columnId);
        yield materializedCell?.(position) ?? {
          ...this.extra[position],
          rowId,
          columnId,
          input: columnInput(column.name, column.value(index)),
        };
      }
    }
    for (const cell of Object.values(this.extra))
      if (cell.input && (!formulasOnly || cell.input.type === 'formula')) yield { ...cell };
  }
  private offsets() {
    const offsets = new Set<number>(
      Object.values(this.extra).map((c) => (c.rowId % 64) * 32 + (c.columnId % 32)),
    );
    for (const col of this.columns) for (const offset of col.positions) offsets.add(offset);
    return offsets;
  }
  /** Stable physical row-major order for occupied-cell scan cursors. */
  scanOffsets(): Uint16Array {
    return (this.orderedOffsets ??= Uint16Array.from(this.offsets()).sort());
  }
  get cells(): Record<string, CellRecord> {
    return Object.fromEntries(
      [...this.offsets()].map((offset) => {
        const cell = this.cell(offset)!;
        return [key(cell.rowId, cell.columnId), cell];
      }),
    );
  }
}
export const decodeBlock = (encoded: EncodedBlock) => new ColumnPage(encoded);

export function encodeNativeExportPage(
  page: ColumnPage,
  styles: ReadonlyMap<string, string>,
  keepCached: boolean,
): EncodedBlock {
  if (page.reusableExportPayload) {
    const exportedStyles = page.styles.map((id) => styles.get(id));
    if (exportedStyles.every((id) => id !== undefined)) {
      const stripCached = !keepCached && page.hasCachedValues;
      const { buffer } = page;
      const remapStyles = exportedStyles.some((id, i) => id !== page.styles[i]);
      if (!stripCached && !remapStyles && buffer.length <= MAX_PAGE_BYTES) return buffer;
      if (stripCached || remapStyles) {
        const view = new DataView(buffer.buffer, buffer.byteOffset, buffer.byteLength);
        const size = view.getUint32(4, true);
        const header = JSON.parse(decodeText(buffer.subarray(8, 8 + size))) as {
          styles: string[];
          data: FileBlockData;
        };
        header.styles = exportedStyles;
        if (stripCached) {
          delete header.data.cached;
          delete header.data.cachedNegativeZero;
        }
        const metadata = encoder.encode(JSON.stringify(header));
        const payload = buffer.subarray(align(8 + size));
        const base = align(8 + metadata.length);
        if (base + payload.length <= MAX_PAGE_BYTES) {
          // Section offsets are relative to the payload, so metadata can change size.
          const output = new Uint8Array(base + payload.length);
          output.set(buffer.subarray(0, 4));
          new DataView(output.buffer).setUint32(4, metadata.length, true);
          output.set(metadata, 8);
          output.set(payload, base);
          return output;
        }
      }
    }
  }
  const cells = page.cells;
  for (const cell of Object.values(cells)) {
    if (cell.styleId !== undefined) {
      const exported = styles.get(cell.styleId);
      assert(
        exported !== undefined,
        'CORRUPT_STORAGE',
        'Page style is missing from the export index',
      );
      cell.styleId = exported;
    }
    if (!keepCached) delete cell.cached;
  }
  return encodeBlock(cells, [], [], {});
}
