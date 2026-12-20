import {
  LIMITS,
  OpenSheetError,
  parseInput,
  inputSchema,
  scalarSchema,
  styleSchema,
  cellSchema,
  formatValue,
  isSupportedNumberFormat,
  type CellRecord,
  type Scalar,
  type CellInput,
  type CellStyle,
  type Rect,
} from '@opensheetjs/core';
import { fromCalcClipboardDate, type DateSystem } from './clipboard-date.js';

export type HtmlClipboardCell = {
  input: CellInput;
  style: CellStyle;
  externalText?: string;
  value?: Scalar;
  source?: { row: number; column: number };
  note?: string | null;
  link?: CellRecord['link'] | null;
};

function hasOnlyKeys(value: unknown, keys: readonly string[]): boolean {
  return (
    !!value &&
    typeof value === 'object' &&
    !Array.isArray(value) &&
    Object.keys(value).every((key) => keys.includes(key))
  );
}

function hasOnlyScalarFields(value: unknown, formula: boolean): boolean {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const type = (value as { type?: unknown }).type;
  const field =
    type === 'blank'
      ? undefined
      : type === 'formula' && formula
        ? 'expression'
        : type === 'error'
          ? 'code'
          : ['number', 'string', 'boolean'].includes(String(type))
            ? 'value'
            : undefined;
  return hasOnlyKeys(value, field ? ['type', field] : ['type']);
}

function readCoveredCells(table: HTMLTableElement) {
  const covered = new Map<number, Pick<HtmlClipboardCell, 'style' | 'note' | 'link'>>();
  const encoded = table.getAttribute('data-opensheet-covered');
  if (encoded === null) return covered;
  const invalid = () => new OpenSheetError('INVALID_ARGUMENT', 'Invalid covered clipboard cell');
  let entries: unknown;
  try {
    entries = JSON.parse(encoded);
  } catch {
    throw invalid();
  }
  if (!Array.isArray(entries)) throw invalid();
  for (const entry of entries) {
    if (!Array.isArray(entry) || entry.length !== 5) throw invalid();
    const [row, column, style, note, link] = entry;
    if (
      !Number.isInteger(row) ||
      row < 0 ||
      row >= LIMITS.rows ||
      !Number.isInteger(column) ||
      column < 0 ||
      column >= LIMITS.columns
    )
      throw invalid();
    const key = row * LIMITS.columns + column;
    const parsedStyle = styleSchema.strict().safeParse(style);
    const parsedNote = cellSchema.shape.note.nullable().safeParse(note);
    const parsedLink = cellSchema.shape.link.nullable().safeParse(link);
    if (!parsedStyle.success || !parsedNote.success || !parsedLink.success || covered.has(key))
      throw invalid();
    covered.set(key, { style: parsedStyle.data, note: parsedNote.data, link: parsedLink.data });
  }
  return covered;
}

function color(value: string): string | undefined {
  if (/^#[0-9a-f]{6}$/i.test(value)) return value.toLowerCase();
  if (/^#[0-9a-f]{3}$/i.test(value))
    return (
      '#' +
      [...value.slice(1)]
        .map((c) => c + c)
        .join('')
        .toLowerCase()
    );
  const rgb = /^rgba?\(\s*(\d+),\s*(\d+),\s*(\d+)(?:,\s*(1|1\.0+))?\s*\)$/.exec(value);
  if (rgb && rgb.slice(1, 4).every((v) => Number(v) <= 255))
    return (
      '#' +
      rgb
        .slice(1, 4)
        .map((v) => Number(v).toString(16).padStart(2, '0'))
        .join('')
    );
  return (
    {
      black: '#000000',
      white: '#ffffff',
      red: '#ff0000',
      blue: '#0000ff',
      green: '#008000',
      yellow: '#ffff00',
      gray: '#808080',
    } as Record<string, string>
  )[value.toLowerCase()];
}

function readExternalCell(cell: HTMLElement) {
  let text = '',
    generatedBreak = false;
  let anchor: { node: HTMLAnchorElement; start: number; end: number } | undefined;
  let ambiguousLink = false;
  const tag = (node: Node) => (node instanceof Element ? node.tagName.toUpperCase() : '');
  const block = (node: Node) => /^(P|DIV|LI|PRE|BLOCKQUOTE|H[1-6])$/.test(tag(node));
  function append(value: string, generated = false) {
    if (!value) return;
    text += value;
    generatedBreak = generated;
    if (text.length - (generatedBreak ? 1 : 0) > LIMITS.text)
      throw new OpenSheetError('LIMIT_EXCEEDED', 'Pasted cell text is too long');
  }
  function boundary() {
    if (text && !text.endsWith('\n')) append('\n', true);
  }
  // Iterative depth-first traversal avoids recursion and a sibling-sized work queue.
  let node: Node | null = cell.firstChild;
  while (node) {
    const excluded =
      /^(SCRIPT|STYLE|IFRAME|OBJECT|EMBED|TEMPLATE|NOSCRIPT|SVG|MATH|CANVAS|AUDIO|VIDEO)$/.test(
        tag(node),
      );
    if (!excluded) {
      if (node instanceof HTMLAnchorElement) {
        if (anchor) ambiguousLink = true;
        else anchor = { node, start: text.length, end: text.length };
      }
      if (node.nodeType === Node.TEXT_NODE) append(node.textContent ?? '');
      else if (tag(node) === 'BR') append('\n');
      else if (block(node)) boundary();
      if (node.firstChild) {
        node = node.firstChild;
        continue;
      }
    }
    while (node && node !== cell) {
      if (anchor?.node === node) anchor.end = text.length;
      if (block(node)) boundary();
      if (node.nextSibling) {
        node = node.nextSibling;
        break;
      }
      node = node.parentNode;
    }
    if (node === cell) break;
  }
  if (generatedBreak) text = text.slice(0, -1);
  if (
    !anchor ||
    ambiguousLink ||
    text.slice(0, anchor.start).trim() ||
    text.slice(anchor.end).trim() ||
    !text.slice(anchor.start, anchor.end).trim()
  )
    return { text };
  const tooltip = anchor.node.getAttribute('title');
  const link = cellSchema.shape.link.safeParse({
    target: anchor.node.getAttribute('href'),
    ...(tooltip === null ? {} : { tooltip }),
  });
  return { text, ...(link.success ? { link: link.data } : {}) };
}

function styleOf(cell: HTMLElement): CellStyle {
  const css = cell.style,
    style: CellStyle = {};
  if (css.fontWeight === 'bold' || Number(css.fontWeight) >= 600) style.bold = true;
  else if (css.fontWeight === 'normal' || (css.fontWeight && Number(css.fontWeight) < 600))
    style.bold = false;
  if (css.fontStyle === 'italic' || css.fontStyle === 'oblique') style.italic = true;
  else if (css.fontStyle === 'normal') style.italic = false;
  const decorations = (css.textDecorationLine || css.textDecoration).split(/\s+/);
  if (decorations.includes('underline')) style.underline = true;
  if (decorations.includes('line-through')) style.strike = true;
  const align = css.textAlign || cell.getAttribute('align')?.toLowerCase();
  if (align === 'left' || align === 'center' || align === 'right') style.align = align;
  if (['top', 'middle', 'bottom'].includes(css.verticalAlign))
    style.verticalAlign = css.verticalAlign as CellStyle['verticalAlign'];
  const foreground = color(css.color),
    background = color(css.backgroundColor);
  if (foreground) style.color = foreground;
  if (background) style.background = background;
  const borderColor = color(css.borderColor);
  if (css.borderWidth === '1px' && css.borderStyle === 'solid' && borderColor) {
    style.border = true;
    if (borderColor !== '#8ca098') style.borderColor = borderColor;
  }
  const fontSize = /^(\d+(?:\.\d+)?)(px|pt)$/.exec(css.fontSize);
  if (fontSize) {
    const size = Number(fontSize[1]) * (fontSize[2] === 'pt' ? 4 / 3 : 1);
    if (size >= 8 && size <= 72) style.fontSize = size;
  }
  if (['normal', 'pre-wrap', 'pre-line'].includes(css.whiteSpace)) style.wrap = true;
  else if (css.whiteSpace === 'nowrap') style.wrap = false;
  return style;
}

const fractionFormatPrefix = '# ?';

export function isClipboardNumberFormat(code: string): boolean {
  // Check the numeric display grammar. Date and text metadata use dedicated paths.
  return (
    code.length <= 100 &&
    code !== '@' &&
    !/[\r\n]/.test(code) &&
    (code.startsWith(fractionFormatPrefix) ||
      /^\[[<>=]/.test(code) ||
      /^(?:[#0.,$%Ee+();@-]|"[^"\\\r\n]*")+$/.test(code)) &&
    isSupportedNumberFormat(code)
  );
}

function withoutFractionPadding(text: string): string {
  let end = text.length;
  while (text[end - 1] === ' ' || text[end - 1] === '\u2007') end--;
  return text.slice(0, end);
}

function clipboardScalar(
  cell: HTMLTableCellElement,
  text: string,
  style: CellStyle,
  dateSystem: DateSystem,
): CellInput | undefined {
  const encoded = cell.getAttribute('data-sheets-value');
  if (encoded && encoded.length <= LIMITS.text * 6 + 64) {
    try {
      const value = JSON.parse(encoded);
      if (hasOnlyKeys(value, ['1', '2']) && value['1'] === 2 && value['2'] === text)
        return { type: 'string', value: text };
    } catch {
      // Malformed external metadata leaves the ordinary HTML text path available.
    }
  }
  const code = /^\d{1,5};\d{1,5};([^\r\n]{1,100})$/.exec(cell.getAttribute('sdnum') ?? '')?.[1];
  if (code === '@') return { type: 'string', value: text };
  const raw = cell.getAttribute('sdval');
  if (!raw || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(raw)) return;
  const isoDate = code?.toLowerCase() === 'yyyy-mm-dd';
  const value = isoDate ? fromCalcClipboardDate(Number(raw), dateSystem) : Number(raw);
  // Verify the visible display before trusting a foreign serial or hidden precision.
  if (
    !code ||
    (!isoDate && !isClipboardNumberFormat(code)) ||
    value === undefined ||
    !Number.isFinite(value)
  )
    return;
  const display = formatValue(value, code, dateSystem);
  // Calc omits the fixed denominator's digit padding when displaying a whole number.
  if (
    display !== text &&
    (!code.startsWith(fractionFormatPrefix) ||
      withoutFractionPadding(display) !== withoutFractionPadding(text))
  )
    return;
  style.numberFormat = isoDate ? 'yyyy-mm-dd' : code;
  return { type: 'number', value };
}

/** Parse in an inert template; never attach clipboard DOM to the live document. */
export function parseClipboardHTML(
  html: string,
  dateSystem: DateSystem,
): { rows: HtmlClipboardCell[][]; merges: Rect[]; sourceDateSystem?: DateSystem } | null {
  if (html.length > 2 * 1024 * 1024)
    throw new OpenSheetError('LIMIT_EXCEEDED', 'Paste is too large');
  const template = document.createElement('template');
  template.innerHTML = html;
  const table = template.content.querySelector('table');
  if (!table) return null;
  const version = table.getAttribute('data-opensheet-clipboard');
  let source: { row: number; column: number } | undefined;
  let sourceDateSystem: DateSystem | undefined;
  if (version !== null) {
    if (version !== '1' && version !== '2')
      throw new OpenSheetError('UNSUPPORTED_FEATURE', 'Unknown structured clipboard version');
    const row = table.getAttribute('data-row') ?? '',
      column = table.getAttribute('data-column') ?? '';
    if (
      !/^\d+$/.test(row) ||
      !/^\d+$/.test(column) ||
      Number(row) >= LIMITS.rows ||
      Number(column) >= LIMITS.columns
    )
      throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid structured clipboard origin');
    source = { row: Number(row), column: Number(column) };
    const epoch = table.getAttribute('data-opensheet-date-system');
    if (epoch === '1900' || epoch === '1904') sourceDateSystem = epoch;
    else if (epoch !== null)
      throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid structured clipboard date system');
  }
  if (template.content.querySelectorAll('table').length !== 1)
    throw new OpenSheetError(
      'UNSUPPORTED_FEATURE',
      'Paste one table at a time; nested tables are not supported',
    );
  if (table.querySelector('table'))
    throw new OpenSheetError('UNSUPPORTED_FEATURE', 'Nested clipboard tables are not supported');
  const tableRows = table.rows;
  if (tableRows.length > LIMITS.rows)
    throw new OpenSheetError('LIMIT_EXCEEDED', 'Paste has too many rows');
  const rows: Array<Array<HtmlClipboardCell | undefined>> = Array.from(
    { length: tableRows.length },
    () => [],
  );
  const merges: Rect[] = [];
  const blank: HtmlClipboardCell = { input: { type: 'blank' }, style: {} };
  const structuredBlank = { ...blank, note: null, link: null };
  const covered = version === '2' ? readCoveredCells(table) : undefined;
  let width = 0;
  let groupEnd = 0;
  for (let rowIndex = 0; rowIndex < tableRows.length; rowIndex++) {
    const tr = tableRows[rowIndex];
    const row = rows[rowIndex];
    if (rowIndex === groupEnd) {
      groupEnd++;
      while (groupEnd < tableRows.length && tableRows[groupEnd].parentElement === tr.parentElement)
        groupEnd++;
    }
    let column = 0;
    for (const cell of tr.cells) {
      while (row[column]) column++;
      const endColumn = column + cell.colSpan;
      const endRow = cell.rowSpan === 0 ? groupEnd : rowIndex + cell.rowSpan;
      width = Math.max(width, endColumn);
      if (width > LIMITS.columns || rows.length * width > LIMITS.rangeCells)
        throw new OpenSheetError('LIMIT_EXCEEDED', 'Paste dimensions are too large');
      const merged = endRow !== rowIndex + 1 || endColumn !== column + 1;
      if (endRow > groupEnd || (version === '1' && (cell.rowSpan !== 1 || cell.colSpan !== 1)))
        throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid clipboard table span');
      if (source) {
        let payload: any;
        try {
          payload = JSON.parse(cell.getAttribute('data-opensheet-cell') ?? '');
        } catch {
          throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid structured clipboard cell');
        }
        const input = inputSchema.safeParse(payload?.input),
          value = scalarSchema.safeParse(payload?.value),
          style = styleSchema.strict().safeParse(payload?.style),
          note = cellSchema.shape.note.nullable().safeParse(payload?.note),
          link = cellSchema.shape.link.nullable().safeParse(payload?.link);
        if (
          !hasOnlyKeys(payload, ['input', 'value', 'style', 'note', 'link']) ||
          !hasOnlyScalarFields(payload.input, true) ||
          !hasOnlyScalarFields(payload.value, false) ||
          !input.success ||
          !value.success ||
          !style.success ||
          !note.success ||
          !link.success ||
          source.row + endRow > LIMITS.rows ||
          source.column + endColumn > LIMITS.columns
        )
          throw new OpenSheetError('INVALID_ARGUMENT', 'Invalid structured clipboard cell');
        row[column] = {
          input: input.data,
          value: value.data,
          style: style.data,
          note: note.data,
          link: link.data,
          source: { row: source.row + rowIndex, column: source.column + column },
        };
      } else {
        const { text, link } = readExternalCell(cell);
        const style = styleOf(cell);
        const scalar = clipboardScalar(cell, text, style, dateSystem);
        row[column] = {
          input: scalar ?? parseInput(text),
          style,
          ...(scalar ? {} : { externalText: text }),
          link,
        };
      }
      if (merged) {
        merges.push({ startRow: rowIndex, endRow, startColumn: column, endColumn });
        for (let r = rowIndex; r < endRow; r++) {
          for (let c = column; c < endColumn; c++) {
            if (r === rowIndex && c === column) continue;
            if (rows[r][c])
              throw new OpenSheetError('INVALID_ARGUMENT', 'Overlapping clipboard table spans');
            if (covered && source) {
              const key = r * LIMITS.columns + c;
              rows[r][c] = {
                ...structuredBlank,
                ...covered.get(key),
                source: { row: source.row + r, column: source.column + c },
              };
              covered.delete(key);
            } else rows[r][c] = blank;
          }
        }
      }
      column = endColumn;
    }
  }
  if (!rows.length || !width)
    throw new OpenSheetError('INVALID_ARGUMENT', 'Clipboard table has no cells');
  if (covered?.size)
    throw new OpenSheetError('INVALID_ARGUMENT', 'Covered clipboard cell is outside its merge');
  if (source && rows.some((row) => row.length !== width || row.includes(undefined)))
    throw new OpenSheetError('INVALID_ARGUMENT', 'Structured clipboard must be rectangular');
  return {
    rows: rows.map((row) => Array.from({ length: width }, (_, i) => row[i] ?? blank)),
    merges,
    sourceDateSystem,
  };
}
