import {
  formatValue,
  isSupportedNumberFormat,
  rangeAddress,
  type Selection,
  type Workbook,
} from '@opensheetjs/core';
import { executeWithValidationReview } from '@opensheetjs/renderer';
import {
  currentWorkbookDialog,
  dialogWarningReviewer,
  type WorkbookDialogFeedback,
} from './workbook-dialog.js';

export async function showNumberFormatDialog(
  book: Workbook,
  selection: Selection,
  {
    modal,
    notice,
    isCurrent,
    isTargetCurrent = isCurrent,
    reviewValidationWarning,
  }: WorkbookDialogFeedback,
  checkWrite: () => void,
) {
  const { sheetId, ...range } = selection;
  const revision = book.revision;
  const dateSystem = book.metadata.dateSystem;
  const single = range.endRow - range.startRow === 1 && range.endColumn - range.startColumn === 1;
  const form = document.createElement('form');
  form.className = 'sort-form os-appearance-form';
  const label = document.createElement('label');
  label.textContent = 'Format code';
  const input = document.createElement('input');
  input.type = 'text';
  input.spellcheck = false;
  input.maxLength = 200;
  input.placeholder = '#,##0.00';
  label.append(input);
  const preview = document.createElement('output');
  preview.setAttribute('aria-label', 'Format preview');
  const status = document.createElement('p');
  status.setAttribute('role', 'alert');
  const apply = document.createElement('button');
  apply.type = 'submit';
  apply.textContent = 'Apply';
  form.append(label, preview, status, apply);
  let original: string | undefined;
  let example: number | string = 1234.56;
  const disable = (disabled: boolean) => (input.disabled = apply.disabled = disabled);
  const updatePreview = () => {
    const format = input.value.trim();
    preview.textContent = isSupportedNumberFormat(format)
      ? `Preview: ${formatValue(example, format, dateSystem)}`
      : '';
    preview.hidden = !preview.textContent;
  };
  input.oninput = () => {
    status.textContent = '';
    updatePreview();
  };
  form.onsubmit = async (event) => {
    event.preventDefault();
    if (!currentWorkbookDialog(form, status, isTargetCurrent) || apply.disabled) return;
    try {
      checkWrite();
      const format = input.value.trim();
      if (input.value === original || format === original) {
        form.closest('dialog')?.close();
        return;
      }
      if (format.length > input.maxLength || !isSupportedNumberFormat(format)) {
        status.textContent = 'Enter a supported number format, such as #,##0.00 or yyyy-mm-dd.';
        input.focus();
        return;
      }
      disable(true);
      await executeWithValidationReview(
        book,
        {
          protocolVersion: 1,
          commandId: crypto.randomUUID(),
          workbookId: book.id,
          baseRevision: revision,
          type: 'core.cells.style',
          payload: { sheetId, range, style: { numberFormat: format } },
        },
        {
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
      notice('Number format updated');
    } catch (error) {
      if (!currentWorkbookDialog(form, status, isTargetCurrent)) return;
      status.textContent = error instanceof Error ? error.message : String(error);
      disable(book.revision !== revision || book.isReadOnly);
    }
  };
  disable(single);
  if (single) status.textContent = 'Loading…';
  updatePreview();
  modal(`Custom number format — ${rangeAddress(range)}`, form);
  if (!single) {
    input.focus();
    return;
  }
  try {
    const { cells } = await book.readCells(sheetId, range, { fields: ['numberFormat', 'value'] });
    if (!currentWorkbookDialog(form, status, isTargetCurrent)) return;
    checkWrite();
    const [cell] = cells;
    original = cell?.numberFormat ?? 'General';
    if (typeof cell?.value === 'number' || typeof cell?.value === 'string') example = cell.value;
    input.value = original;
    status.textContent = '';
    updatePreview();
    disable(false);
    input.focus();
  } catch (error) {
    if (currentWorkbookDialog(form, status, isTargetCurrent))
      status.textContent = error instanceof Error ? error.message : String(error);
  }
}
