import { address, type Selection, type Workbook } from '@opensheetjs/core';
import { measureColumnWidths } from '@opensheetjs/renderer';
import {
  currentWorkbookDialog,
  startDialogOperation,
  type WorkbookDialogFeedback,
} from './workbook-dialog.js';

export function showFitColumnWidthsDialog(
  book: Workbook,
  selection: Selection,
  { modal, notice, isCurrent, isTargetCurrent = isCurrent }: WorkbookDialogFeedback,
) {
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
  apply.textContent = 'Fit widths';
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
    status.textContent = 'Measuring column widths…';
    let retry = false;
    try {
      const widths = await measureColumnWidths(book, selection, {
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
      const changed = [...widths].filter(
        ([column, width]) => sheet.columns[sheet.columnOrder[column]]?.size !== width,
      );
      if (changed.length) {
        status.textContent = 'Applying column widths…';
        await book.transaction(
          { label: 'Fit column widths', signal: operation.signal },
          async (tx) => {
            const target = tx.getSheetById(selection.sheetId)!;
            for (const [column, width] of changed) await target.setColumnsWidth(column, 1, width);
          },
        );
      }
      if (!currentWorkbookDialog(form, status, isCurrent)) return;
      dialog.close();
      notice(changed.length ? 'Column widths updated' : 'Column widths already fit');
    } catch (reason) {
      if (!currentWorkbookDialog(form, status, isCurrent)) return;
      status.textContent = operation.signal.aborted
        ? 'Column fitting cancelled.'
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
  modal('Fit column widths', form);
  apply.focus();
}
