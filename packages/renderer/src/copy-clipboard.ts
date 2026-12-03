import { OpenSheetError, toInput, type Range, type CellStyle } from '@opensheetjs/core';
import { CLIPBOARD_TEXT_LIMIT, clipboardTextUnits, encodeClipboardText } from './clipboard-text.js';
import { clearAfterClipboard, copyText } from './clipboard.js';
import { clipboardBatches } from './clipboard-batches.js';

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

function includesMerge(range: Range): boolean {
  const { bounds, sheet } = range;
  return sheet.workbook
    .sheetData(sheet.id)
    .merges.some(
      (m) =>
        m.startRow < bounds.endRow &&
        m.endRow > bounds.startRow &&
        m.startColumn < bounds.endColumn &&
        m.endColumn > bounds.startColumn,
    );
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
  if (signal?.aborted) throw new OpenSheetError('ABORTED', 'Operation cancelled');
  if (includesMerge(range))
    throw new OpenSheetError('INVALID_RANGE', 'Unmerge before copying structured cells');
  const rows: string[][] = [];
  let plainUnits = 0;
  let html = `<table data-opensheet-clipboard="1" data-row="${bounds.startRow}" data-column="${bounds.startColumn}">`;
  for (const batch of clipboardBatches(book, range.sheet.id, bounds)) {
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
        if (html) html += '<tr>';
        rows.push([]);
      }
      const value = cell.value ?? null;
      if (value && typeof value === 'object' && value.error === '#LIMIT!')
        throw new OpenSheetError('LIMIT_EXCEEDED', 'Cannot copy an incomplete calculation');
      const display = cell.display ?? '';
      rows[rows.length - 1].push(display);
      if (plainOnOverflow) {
        plainUnits += clipboardTextUnits(display, bounds, cell.row, cell.column);
        if (plainUnits > CLIPBOARD_TEXT_LIMIT)
          throw new OpenSheetError('LIMIT_EXCEEDED', 'Copied text is too large');
      }
      if (!html) continue;
      const scalar =
        value && typeof value === 'object' ? { type: 'error', code: value.error } : toInput(value);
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
      const label = escape(display).replace(/\r\n|\r|\n/g, '<br>');
      const link = cell.link;
      const title = link?.tooltip === undefined ? '' : ` title="${escape(link.tooltip)}"`;
      const body =
        link && display.trim() ? `<a href="${escape(link.target)}"${title}>${label}</a>` : label;
      html += `<td data-opensheet-cell="${escape(JSON.stringify(payload))}" style="${escape(css(style))}">${body}</td>`;
      if (cell.column === bounds.endColumn - 1) html += '</tr>';
      if (html.length + 8 > 2 * 1024 * 1024) {
        if (!plainOnOverflow)
          throw new OpenSheetError('LIMIT_EXCEEDED', 'Structured clipboard is too large');
        html = '';
      }
    }
  }
  return { text: encodeClipboardText(rows), html: html && html + '</table>' };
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
  { allowPlainFallback = false }: { allowPlainFallback?: boolean } = {},
) {
  const clipboard = navigator.clipboard;
  if (!clipboard) throw new Error('Clipboard is unavailable.');
  if (
    typeof ClipboardItem === 'undefined' ||
    !clipboard.write ||
    (allowPlainFallback && includesMerge(range))
  ) {
    await clipboard.writeText(await copyText(range));
    return;
  }
  const controller = new AbortController();
  const data = captureClipboard(range, controller.signal, allowPlainFallback);
  const text = data.then(({ text }) => new Blob([text], { type: 'text/plain' }));
  const html = data.then(({ html }) => new Blob([html], { type: 'text/html' }));
  // Observe both producers immediately, including after a rejected clipboard write.
  // A failed permission request must not wait for a stalled workbook read.
  const results = Promise.allSettled([text, html]);
  try {
    await clipboard.write([new ClipboardItem({ 'text/plain': text, 'text/html': html })]);
  } catch (error) {
    controller.abort();
    throw error;
  }
  for (const result of await results) if (result.status === 'rejected') throw result.reason;
}
