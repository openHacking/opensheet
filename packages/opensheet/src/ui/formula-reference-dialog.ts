import {
  address,
  formulaDraftReferenceSpans,
  rangeAddress,
  type Selection,
  type Workbook,
} from '@opensheetjs/core';
import type { WorkbookDialogFeedback } from './workbook-dialog.js';

async function resolveReferences(
  book: Workbook,
  origin: string,
  expression: string,
  current: () => boolean,
) {
  const sheets = new Map(book.getSheets().map((sheet) => [sheet.name.toLowerCase(), sheet]));
  const seen = new Set<string>();
  const resolved: Selection[] = [];
  for (const hint of formulaDraftReferenceSpans(`=${expression}`)) {
    if (!current()) return [];
    const sheet =
      hint.sheet === undefined ? book.getSheetById(origin) : sheets.get(hint.sheet.toLowerCase());
    if (!sheet) continue;
    if ('name' in hint) {
      const localOnly = hint.sheet !== undefined;
      const key = `${sheet.id}/${localOnly}/${hint.name.toUpperCase()}`;
      if (seen.has(key)) continue;
      seen.add(key);
      const name = await book.resolveNamedRange(hint.name, sheet.id, { localOnly });
      if (name?.target) resolved.push({ sheetId: name.target.sheetId, ...name.target.range });
    } else if (hint.endRow <= sheet.rowCount && hint.endColumn <= sheet.columnCount) {
      const { startRow, endRow, startColumn, endColumn } = hint;
      resolved.push({ sheetId: sheet.id, startRow, endRow, startColumn, endColumn });
    }
  }
  return resolved;
}

export function showFormulaReferenceDialog(
  book: Workbook,
  cell: Pick<Selection, 'sheetId' | 'startRow' | 'startColumn'>,
  actions: {
    modal: WorkbookDialogFeedback['modal'];
    current(): boolean;
    navigate(selection: Selection): void;
  },
) {
  const { sheetId, startRow, startColumn } = cell;
  const content = document.createElement('div');
  const status = document.createElement('p');
  status.setAttribute('role', 'status');
  status.textContent = 'Checking formula…';
  const list = document.createElement('ul');
  list.className = 'os-formula-reference-list';
  list.hidden = true;
  content.append(status, list);
  actions.modal(`Formula references — ${address(startRow, startColumn)}`, content);
  const dialog = content.closest('dialog')!;
  const events = new AbortController();
  const isOpen = () => dialog.open && content.isConnected && !events.signal.aborted;
  const current = () => isOpen() && actions.current();
  const close = () => {
    events.abort();
    if (dialog.open && content.isConnected) dialog.close();
  };
  dialog.addEventListener(
    'close',
    () => {
      if (!dialog.open) close();
    },
    { signal: events.signal },
  );
  dialog.addEventListener(
    'keydown',
    (event) => {
      if (
        !current() ||
        event.altKey ||
        event.ctrlKey ||
        event.metaKey ||
        event.shiftKey ||
        (event.key !== 'ArrowDown' && event.key !== 'ArrowUp')
      )
        return;
      const buttons = [...list.querySelectorAll('button')];
      if (!buttons.length) return;
      const index = buttons.findIndex((button) => button === document.activeElement);
      const direction = event.key === 'ArrowDown' ? 1 : -1;
      const edge = direction > 0 ? 0 : buttons.length - 1;
      const next = index < 0 ? edge : (index + direction + buttons.length) % buttons.length;
      event.preventDefault();
      buttons[next].focus();
    },
    { signal: events.signal },
  );

  const render = (references: Selection[]) => {
    if (!current()) return;
    const seen = new Set<string>();
    const entries = document.createDocumentFragment();
    for (const target of references) {
      const sheet = book.sheetData(target.sheetId);
      if (sheet.hidden) continue;
      const address = rangeAddress(target);
      const key = `${target.sheetId}/${address}`;
      if (seen.has(key)) continue;
      seen.add(key);
      const button = document.createElement('button');
      button.type = 'button';
      button.textContent = target.sheetId === sheetId ? address : `${sheet.name}!${address}`;
      button.onclick = () => {
        if (!current()) {
          close();
          return;
        }
        close();
        actions.navigate(target);
      };
      const entry = document.createElement('li');
      entry.append(button);
      entries.append(entry);
    }
    list.replaceChildren(entries);
    list.hidden = seen.size === 0;
    status.hidden = !list.hidden;
    status.textContent = 'No references available on visible worksheets.';
  };

  void (async () => {
    const cell = book.isLoaded(sheetId, startRow, startColumn)
      ? book.peekCell(sheetId, startRow, startColumn)
      : await book.getCell(sheetId, startRow, startColumn);
    if (!current()) return;
    if (cell?.input.type !== 'formula') {
      status.textContent = 'This cell has no formula.';
      return;
    }
    const expression = cell.input.expression;
    // Draft hints do not parse table references or array literals.
    if (/[\[\]{}]/.test(expression.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g, ''))) {
      status.textContent = 'References are unavailable for this formula.';
      return;
    }
    render(await resolveReferences(book, sheetId, expression, current));
  })().catch(() => {
    if (current()) status.textContent = 'Could not read the formula.';
  });
  return {
    close,
    refresh() {
      if (current()) return true;
      close();
      return false;
    },
  };
}
