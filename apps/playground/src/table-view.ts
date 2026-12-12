import { columnName, rangeAddress, type OpenSheet, type Rect, type Selection } from 'opensheet';
import { $ } from './dom.js';
import type { Feedback } from './feedback.js';

const PAGE_ROWS = 50;
const PAGE_COLUMNS = 20;

function pageStart(position: number, first: number, count: number) {
  return first + Math.floor(Math.max(0, position - first) / count) * count;
}

export function showTableView(
  app: OpenSheet,
  selection: Selection,
  modal: Feedback['modal'],
  onClose: () => void,
) {
  const book = app.getWorkbook();
  const grid = app.getGrid();
  const revision = book.revision;
  const { sheetId } = selection;
  const sheet = book.getSheetById(sheetId)!;
  const used = sheet.getUsedRange().bounds;
  const endRow = Math.max(used.endRow, selection.startRow + 1);
  const endColumn = Math.max(used.endColumn, selection.startColumn + 1);
  let startRow = pageStart(selection.startRow, used.startRow, PAGE_ROWS);
  let startColumn = pageStart(selection.startColumn, used.startColumn, PAGE_COLUMNS);

  const dialog = $<HTMLDialogElement>('dialog');
  const lifetime = new AbortController();
  let activeRead: AbortController | undefined;
  let changed = false;
  const box = document.createElement('div');
  box.className = 'table-view';
  const nav = document.createElement('div');
  nav.className = 'table-view-nav';
  const status = document.createElement('p');
  status.setAttribute('role', 'status');
  const scroller = document.createElement('div');
  scroller.className = 'table-view-scroll';
  scroller.tabIndex = 0;
  scroller.setAttribute('role', 'region');
  scroller.setAttribute('aria-label', 'Worksheet cells');
  const table = document.createElement('table');
  const caption = table.createCaption();
  const head = table.createTHead();
  const body = table.createTBody();
  scroller.append(table);
  const controls = [
    {
      label: 'Previous rows',
      rows: -PAGE_ROWS,
      columns: 0,
      visible: endRow - used.startRow > PAGE_ROWS,
    },
    {
      label: 'Next rows',
      rows: PAGE_ROWS,
      columns: 0,
      visible: endRow - used.startRow > PAGE_ROWS,
    },
    {
      label: 'Previous columns',
      rows: 0,
      columns: -PAGE_COLUMNS,
      visible: endColumn - used.startColumn > PAGE_COLUMNS,
    },
    {
      label: 'Next columns',
      rows: 0,
      columns: PAGE_COLUMNS,
      visible: endColumn - used.startColumn > PAGE_COLUMNS,
    },
  ]
    .filter(({ visible }) => visible)
    .map(({ label, rows, columns }) => {
      const button = document.createElement('button');
      button.type = 'button';
      button.textContent = label;
      button.addEventListener(
        'click',
        () => {
          if (button.getAttribute('aria-disabled') === 'true') return;
          startRow += rows;
          startColumn += columns;
          void loadPage();
        },
        { signal: lifetime.signal },
      );
      nav.append(button);
      return { button, rows, columns };
    });
  if (controls.length) box.append(nav);
  box.append(status, scroller);

  const isCurrent = () => {
    try {
      return (
        app.getGrid() === grid &&
        app.getWorkbook() === book &&
        book.revision === revision &&
        app.selection.get()?.sheetId === sheetId
      );
    } catch {
      return false;
    }
  };
  const invalidate = () => {
    if (changed || isCurrent()) return;
    changed = true;
    activeRead?.abort();
    if (scroller.contains(document.activeElement)) $<HTMLButtonElement>('dialog-close').focus();
    scroller.hidden = true;
    status.classList.remove('os-sr-only');
    status.textContent = 'Workbook changed. Reopen Table view to see the current sheet.';
    for (const { button } of controls) button.setAttribute('aria-disabled', 'true');
  };
  const renderHeader = (row: HTMLTableRowElement, label: string, scope: 'row' | 'col') => {
    const header = document.createElement('th');
    header.scope = scope;
    header.textContent = label;
    row.append(header);
  };
  async function loadPage() {
    if (!isCurrent()) {
      invalidate();
      return;
    }
    activeRead?.abort();
    const controller = new AbortController();
    activeRead = controller;
    const canPublish = () =>
      !controller.signal.aborted && !lifetime.signal.aborted && box.isConnected && dialog.open;
    const range: Rect = {
      startRow,
      startColumn,
      endRow: Math.min(startRow + PAGE_ROWS, endRow),
      endColumn: Math.min(startColumn + PAGE_COLUMNS, endColumn),
    };
    for (const { button, rows, columns } of controls) {
      const row = startRow + rows;
      const col = startColumn + columns;
      button.setAttribute(
        'aria-disabled',
        String(row < used.startRow || row >= endRow || col < used.startColumn || col >= endColumn),
      );
    }
    scroller.hidden = true;
    status.classList.remove('os-sr-only');
    status.textContent = 'Loading cells…';
    try {
      const { cells } = await book.readCells(sheetId, range, {
        fields: ['display'],
        signal: controller.signal,
      });
      if (!canPublish()) return;
      if (!isCurrent()) {
        invalidate();
        return;
      }
      const address = rangeAddress(range);
      caption.textContent = `${sheet.name} — ${address}`;
      head.replaceChildren();
      body.replaceChildren();
      const columns = head.insertRow();
      columns.insertCell();
      for (let column = range.startColumn; column < range.endColumn; column++)
        renderHeader(columns, columnName(column), 'col');
      let index = 0;
      for (let row = range.startRow; row < range.endRow; row++) {
        const tr = body.insertRow();
        renderHeader(tr, String(row + 1), 'row');
        for (let column = range.startColumn; column < range.endColumn; column++)
          tr.insertCell().textContent = cells[index++].display ?? '';
      }
      scroller.hidden = false;
      scroller.scrollTo(0, 0);
      status.classList.add('os-sr-only');
      status.textContent = `Showing ${address}.`;
    } catch (error) {
      if (!canPublish()) return;
      if (!isCurrent()) invalidate();
      else status.textContent = error instanceof Error ? error.message : String(error);
    }
  }

  modal('Accessible table view', box);
  const stopCommit = app.on('workbook:committed', invalidate);
  const stopPersistence = app.on('workbook:persistence', invalidate);
  const stopSelection = app.selection.onChange(invalidate);
  const close = () => lifetime.abort();
  dialog.addEventListener(
    'close',
    () => {
      if (!dialog.open) close();
    },
    { signal: lifetime.signal },
  );
  lifetime.signal.addEventListener(
    'abort',
    () => {
      activeRead?.abort();
      stopCommit();
      stopPersistence();
      stopSelection();
      onClose();
    },
    { once: true },
  );
  void loadPage();
  return close;
}
