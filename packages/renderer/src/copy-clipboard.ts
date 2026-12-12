import { OpenSheetError, toInput, type Range, type Rect, type CellStyle } from '@opensheetjs/core';
import { CLIPBOARD_TEXT_LIMIT, clipboardTextUnits, encodeClipboardText } from './clipboard-text.js';
import { clearAfterClipboard, copyText } from './clipboard.js';
import { clipboardBatches } from './clipboard-batches.js';
import { isClipboardNumberFormat } from './html-clipboard.js';
import { toCalcClipboardDate } from './clipboard-date.js';

const calcTextFormat = ' sdnum="1033;0;@"';

function escape(value: string) {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
function css(style: CellStyle) {
  const decorations = [style.underline ? 'underline' : '', style.strike ? 'line-through' : '']
    .filter(Boolean)
    .join(' ');
  return Object.entries({
    'font-weight': style.bold === undefined ? undefined : style.bold ? 'bold' : 'normal',
    'font-style': style.italic === undefined ? undefined : style.italic ? 'italic' : 'normal',
    'text-decoration': decorations || undefined,
    color: style.color,
    'background-color': style.background,
    'text-align': style.align,
    'vertical-align': style.verticalAlign,
    border: style.border ? `1px solid ${style.borderColor ?? '#8ca098'}` : undefined,
    'font-size': style.fontSize === undefined ? undefined : `${style.fontSize}px`,
    'white-space': style.wrap ? 'pre-wrap' : 'pre',
  })
    .filter(([, value]) => value !== undefined)
    .map(([key, value]) => `${key}:${value}`)
    .join(';');
}

function copiedMerges(bounds: Rect, merges: readonly Rect[]) {
  const slots = new Map<number, Rect | null>();
  const width = bounds.endColumn - bounds.startColumn;
  for (const merge of merges) {
    if (
      merge.startRow >= bounds.endRow ||
      merge.endRow <= bounds.startRow ||
      merge.startColumn >= bounds.endColumn ||
      merge.endColumn <= bounds.startColumn
    )
      continue;
    if (
      merge.startRow < bounds.startRow ||
      merge.endRow > bounds.endRow ||
      merge.startColumn < bounds.startColumn ||
      merge.endColumn > bounds.endColumn
    )
      throw new OpenSheetError('INVALID_RANGE', 'Copy must include the whole merged cell');
    for (let row = merge.startRow; row < merge.endRow; row++)
      for (let column = merge.startColumn; column < merge.endColumn; column++)
        slots.set(
          (row - bounds.startRow) * width + column - bounds.startColumn,
          row === merge.startRow && column === merge.startColumn ? merge : null,
        );
  }
  return slots;
}

export function copyClipboard(range: Range, options: { signal?: AbortSignal } = {}) {
  return captureClipboard(range, options.signal, false);
}

async function captureClipboard(
  range: Range,
  signal: AbortSignal | undefined,
  plainOnOverflow: boolean,
): Promise<{ text: string; html: string }> {
  const book = range.sheet.workbook,
    bounds = { ...range.bounds };
  const revision = book.revision;
  const dateSystem = book.metadata.dateSystem;
  if (signal?.aborted) throw new OpenSheetError('ABORTED', 'Operation cancelled');
  const batches = clipboardBatches(book, range.sheet.id, bounds);
  const merges = copiedMerges(bounds, book.sheetData(range.sheet.id).merges);
  const width = bounds.endColumn - bounds.startColumn;
  const rows: string[][] = [];
  let plainUnits = 0;
  const table = `<table data-opensheet-clipboard="${merges.size ? 2 : 1}" data-row="${bounds.startRow}" data-column="${bounds.startColumn}" data-opensheet-date-system="${dateSystem}"`;
  const covered: string[] = [];
  let coveredLength = 0;
  let html: string | undefined = '';
  for (const batch of batches) {
    if (signal?.aborted) throw new OpenSheetError('ABORTED', 'Operation cancelled');
    const data = await book.readCells(range.sheet.id, batch, {
      fields: ['input', 'value', 'display', 'style', 'numberFormat', 'note', 'link'],
      signal,
    });
    if (signal?.aborted) throw new OpenSheetError('ABORTED', 'Operation cancelled');
    if (data.revision !== revision || book.revision !== revision)
      throw new OpenSheetError('REVISION_CONFLICT', 'Workbook changed during copy');
    for (const cell of data.cells) {
      if (cell.column === bounds.startColumn) {
        if (html !== undefined) html += '<tr>';
        rows.push([]);
      }
      const value = cell.value ?? null;
      if (value && typeof value === 'object' && value.error === '#LIMIT!')
        throw new OpenSheetError('LIMIT_EXCEEDED', 'Cannot copy an incomplete calculation');
      const row = cell.row - bounds.startRow;
      const column = cell.column - bounds.startColumn;
      const merge = merges.get(row * width + column);
      const display = merge === null ? '' : (cell.display ?? '');
      rows[rows.length - 1].push(display);
      if (plainOnOverflow) {
        plainUnits += clipboardTextUnits(display, bounds, cell.row, cell.column);
        if (plainUnits > CLIPBOARD_TEXT_LIMIT)
          throw new OpenSheetError('LIMIT_EXCEEDED', 'Copied text is too large');
      }
      if (html === undefined) continue;
      const scalar =
        value && typeof value === 'object'
          ? { type: 'error' as const, code: value.error }
          : toInput(value);
      const style = {
        ...cell.style,
        ...(cell.numberFormat !== undefined ? { numberFormat: cell.numberFormat } : {}),
      };
      const payload = {
        input: cell.input ?? { type: 'blank' },
        value: scalar,
        style,
        note: cell.note ?? null,
        link: cell.link ?? null,
      };
      if (merge === null) {
        if (Object.keys(style).length || payload.note !== null || payload.link !== null) {
          const entry = escape(JSON.stringify([row, column, style, payload.note, payload.link]));
          covered.push(entry);
          coveredLength += entry.length + (covered.length === 1 ? 0 : 1);
        }
      } else {
        const label = escape(display).replace(/\r\n|\r|\n/g, '<br>');
        const link = cell.link;
        const title = link?.tooltip === undefined ? '' : ` title="${escape(link.tooltip)}"`;
        const body =
          link && display.trim() ? `<a href="${escape(link.target)}"${title}>${label}</a>` : label;
        const span = merge
          ? ` rowspan="${merge.endRow - merge.startRow}" colspan="${merge.endColumn - merge.startColumn}"`
          : '';
        const format = style.numberFormat;
        let typeAttributes = '';
        if (scalar.type === 'string') typeAttributes = calcTextFormat;
        else if (scalar.type === 'number' && format) {
          if (format.toLowerCase() === 'yyyy-mm-dd') {
            const date = toCalcClipboardDate(scalar.value, dateSystem);
            typeAttributes =
              date === undefined ? calcTextFormat : ` sdval="${date}" sdnum="1033;1033;YYYY-MM-DD"`;
          } else if (isClipboardNumberFormat(format))
            typeAttributes = ` sdval="${scalar.value}" sdnum="1033;1033;${escape(format)}"`;
        }
        html += `<td${span}${typeAttributes} data-opensheet-cell="${escape(JSON.stringify(payload))}" style="${escape(css(style))}">${body}</td>`;
      }
      if (cell.column === bounds.endColumn - 1) html += '</tr>';
      const metadataLength = covered.length
        ? ' data-opensheet-covered="[]"'.length + coveredLength
        : 0;
      if (table.length + metadataLength + html.length + '></table>'.length > 2 * 1024 * 1024) {
        if (!plainOnOverflow)
          throw new OpenSheetError('LIMIT_EXCEEDED', 'Structured clipboard is too large');
        html = undefined;
        covered.length = 0;
      }
    }
  }
  const metadata = covered.length ? ` data-opensheet-covered="[${covered.join(',')}]"` : '';
  return {
    text: encodeClipboardText(rows),
    html: html === undefined ? '' : `${table}${metadata}>${html}</table>`,
  };
}

export function cutClipboard(range: Range, canClear: () => boolean) {
  return clearAfterClipboard(
    range.sheet.workbook,
    range,
    () => writeClipboard(range, { allowPlainFallback: true }),
    canClear,
  );
}

export async function writeClipboard(
  range: Range,
  {
    allowPlainFallback = false,
    visibleTextOnly = false,
    signal,
  }: { allowPlainFallback?: boolean; visibleTextOnly?: boolean; signal?: AbortSignal } = {},
) {
  const clipboard = navigator.clipboard;
  if (!clipboard) throw new Error('Clipboard is unavailable.');
  if (typeof ClipboardItem === 'undefined' || !clipboard.write) {
    const text = await copyText(range, { visibleOnly: visibleTextOnly, signal });
    signal?.throwIfAborted();
    await clipboard.writeText(text);
    return;
  }
  const controller = new AbortController();
  signal?.throwIfAborted();
  const abort = () => controller.abort(signal?.reason);
  signal?.addEventListener('abort', abort, { once: true });
  const data = visibleTextOnly
    ? copyText(range, { visibleOnly: true, signal: controller.signal }).then((text) => ({
        text,
        html: '',
      }))
    : captureClipboard(range, controller.signal, allowPlainFallback);
  const types: Record<string, Promise<Blob>> = {
    'text/plain': data.then(({ text }) => new Blob([text], { type: 'text/plain' })),
  };
  if (!visibleTextOnly)
    types['text/html'] = data.then(({ html }) => new Blob([html], { type: 'text/html' }));
  // Observe both producers immediately, including after a rejected clipboard write.
  // A failed permission request must not wait for a stalled workbook read.
  const results = Promise.allSettled(Object.values(types));
  try {
    await clipboard.write([new ClipboardItem(types)]);
    for (const result of await results) if (result.status === 'rejected') throw result.reason;
  } catch (error) {
    controller.abort();
    throw error;
  } finally {
    signal?.removeEventListener('abort', abort);
  }
}
