import { OpenSheetError, address, type Selection, type Workbook } from '@opensheetjs/core';
import { measureColumnWidths, measureRowHeights } from '@opensheetjs/renderer';
import {
  currentWorkbookDialog,
  startDialogOperation,
  type WorkbookDialogFeedback,
} from './workbook-dialog.js';

export function showFitAxisSizesDialog(
  book: Workbook,
  selection: Selection,
  axis: 'row' | 'column',
  { modal, notice, isCurrent, isTargetCurrent = isCurrent }: WorkbookDialogFeedback,
) {
  const row = axis === 'row';
  const dimension = row ? 'height' : 'width';
  const title = `Fit ${axis} ${dimension}s`;
  const revision = book.revision;
  const form = document.createElement('form');
  form.className = 'sort-form';
  const scope = document.createElement('p');
  const first = address(selection.startRow, selection.startColumn);
  const last = address(selection.endRow - 1, selection.endColumn - 1);
  scope.textContent = `Measure ${first === last ? first : `${first}:${last}`}.`;
  const status = document.createElement('p');
  status.setAttribute('role', 'status');
  const apply = document.createElement('button');
  apply.type = 'submit';
  apply.textContent = `Fit ${dimension}s`;
  const current = () => isTargetCurrent() && book.revision === revision && !book.isReadOnly;
  form.onsubmit = async (event) => {
    event.preventDefault();
    if (apply.disabled || !currentWorkbookDialog(form, status, current)) return;
    if (book.persistenceState.pending) {
      status.textContent = 'Wait for saving to finish.';
      return;
    }
    const dialog = form.closest('dialog')!;
    const operation = startDialogOperation(form, status, apply, 'Cancel fitting');
    const abortOnClose = () => {
      if (!dialog.open || !form.isConnected) operation.abort();
    };
    dialog.addEventListener('close', abortOnClose);
    status.textContent = `Measuring ${axis} ${dimension}s…`;
    let retry = false;
    try {
      const measure = row ? measureRowHeights : measureColumnWidths;
      const sizes = await measure(book, selection, {
        signal: operation.signal,
        isCurrent: () => form.isConnected && dialog.open && current(),
      });
      if (!currentWorkbookDialog(form, status, current)) return;
      if (book.persistenceState.pending) {
        status.textContent = 'Wait for saving to finish.';
        retry = true;
        return;
      }
      const sheet = book.sheetData(selection.sheetId);
      const order = row ? sheet.rowOrder : sheet.columnOrder;
      const metadata = row ? sheet.rows : sheet.columns;
      const runs: { start: number; count: number; size: number }[] = [];
      for (const [index, size] of [...sizes].sort(([a], [b]) => a - b)) {
        const previous = metadata[order[index]]?.size ?? (row ? 30 : undefined);
        if (previous === size) continue;
        const run = runs.at(-1);
        if (run && run.start + run.count === index && run.size === size) run.count++;
        else runs.push({ start: index, count: 1, size });
      }
      // Each resize command copies the axis metadata in the Worker.
      if (row && runs.length > 256)
        throw new OpenSheetError('LIMIT_EXCEEDED', 'Select a smaller range to fit its rows.');
      if (runs.length) {
        status.textContent = `Applying ${axis} ${dimension}s…`;
        await book.transaction({ label: title, signal: operation.signal }, async (tx) => {
          const target = tx.getSheetById(selection.sheetId)!;
          for (const { start, count, size } of runs) {
            if (row) await target.setRowsHeight(start, count, size);
            else await target.setColumnsWidth(start, count, size);
          }
        });
      }
      if (!currentWorkbookDialog(form, status, isCurrent)) return;
      dialog.close();
      const subject = row ? 'Row heights' : 'Column widths';
      notice(runs.length ? `${subject} updated` : `${subject} already fit`);
    } catch (reason) {
      if (!currentWorkbookDialog(form, status, isCurrent)) return;
      status.textContent = operation.signal.aborted
        ? `${row ? 'Row' : 'Column'} fitting cancelled.`
        : reason instanceof Error
          ? reason.message
          : String(reason);
      retry = current();
    } finally {
      dialog.removeEventListener('close', abortOnClose);
      operation.finish(retry);
      if (retry && operation.signal.aborted && form.isConnected && dialog.open) apply.focus();
    }
  };
  form.append(scope, status, apply);
  modal(title, form);
  apply.focus();
}
