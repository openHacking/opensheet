import {
  address,
  OpenSheetError,
  parseAddress,
  type Selection,
  type Workbook,
} from '@opensheetjs/core';
import { writeWithValidationReview } from '@opensheetjs/renderer';
import {
  currentWorkbookDialog,
  dialogWarningReviewer,
  startDialogOperation,
  type WorkbookDialogFeedback,
} from './workbook-dialog.js';

export function showCopyRangeDialog(
  book: Workbook,
  selection: Selection,
  {
    modal,
    notice,
    isCurrent,
    isTargetCurrent = isCurrent,
    reviewValidationWarning,
  }: WorkbookDialogFeedback,
) {
  const sheet = book.getSheetById(selection.sheetId)!;
  const source = sheet.range(selection);
  const revision = book.revision;
  const form = document.createElement('form');
  form.className = 'sort-form';
  const summary = document.createElement('p');
  summary.textContent = `Copy ${source.address} from ${sheet.name}.`;

  const destination = document.createElement('select');
  for (const candidate of book.getSheets()) {
    if (candidate.id !== sheet.id && !book.sheetData(candidate.id).hidden)
      destination.add(new Option(candidate.name, candidate.id));
  }
  const start = document.createElement('input');
  start.required = true;
  start.value = address(source.bounds.startRow, source.bounds.startColumn);

  const mode = document.createElement('select');
  mode.add(new Option('Values, formulas and formats', 'all'));
  mode.add(new Option('Values only', 'values'));
  mode.add(new Option('Formulas only', 'formulas'));
  mode.add(new Option('Formats only', 'formats'));
  type CopyMode = NonNullable<Parameters<typeof source.copyTo>[1]>['mode'];

  const status = document.createElement('p');
  status.setAttribute('role', 'alert');
  const submit = document.createElement('button');
  submit.type = 'submit';
  submit.textContent = 'Copy range';
  function field(name: string, control: HTMLElement) {
    const label = document.createElement('label');
    label.append(name, control);
    return label;
  }

  let pending = false;
  form.onsubmit = async (event) => {
    event.preventDefault();
    if (pending || !currentWorkbookDialog(form, status, isTargetCurrent)) return;
    if (book.revision !== revision) {
      submit.disabled = true;
      status.textContent = 'Workbook changed. Close this dialog and select the range again.';
      return;
    }
    if (book.isReadOnly) {
      status.textContent = 'Switch off read only to copy cells into another sheet.';
      return;
    }
    const target = book.getSheetById(destination.value);
    if (!target) return;
    let targetRange;
    try {
      const { row, column } = parseAddress(start.value);
      const endRow = row + source.bounds.endRow - source.bounds.startRow;
      const endColumn = column + source.bounds.endColumn - source.bounds.startColumn;
      if (endRow > target.rowCount || endColumn > target.columnCount)
        throw new OpenSheetError(
          'INVALID_RANGE',
          'The copied range would extend past the destination sheet.',
        );
      targetRange = target.range({ startRow: row, endRow, startColumn: column, endColumn });
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : String(error);
      start.focus();
      return;
    }

    pending = true;
    const operation = startDialogOperation(form, status, submit, 'Cancel copy');
    let retry = false;
    status.textContent = 'Copying…';
    try {
      const copyMode = mode.value as CopyMode;
      await writeWithValidationReview(
        book,
        () => source.copyTo(targetRange, { mode: copyMode, signal: operation.signal }),
        {
          signal: operation.signal,
          reviewValidationWarning: dialogWarningReviewer(
            form,
            status,
            isTargetCurrent,
            reviewValidationWarning,
          ),
        },
      );
      if (!currentWorkbookDialog(form, status, isCurrent)) return;
      form.closest('dialog')?.close();
      notice(`Copied to ${target.name}!${targetRange.address}`);
    } catch (error) {
      if (!currentWorkbookDialog(form, status, isCurrent)) return;
      if (error instanceof OpenSheetError && error.code === 'REVISION_CONFLICT') {
        status.textContent = 'Workbook changed. Close this dialog and select the range again.';
        return;
      }
      status.textContent =
        error instanceof OpenSheetError && error.code === 'ABORTED'
          ? 'Copy cancelled.'
          : error instanceof Error
            ? error.message
            : String(error);
      retry = true;
    } finally {
      pending = false;
      operation.finish(retry);
    }
  };

  form.append(
    summary,
    field('Destination sheet', destination),
    field('Start cell', start),
    field('Copy mode', mode),
    status,
    submit,
  );
  modal('Copy to sheet', form);
  destination.focus();
}
