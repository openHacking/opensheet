import { rangeAddress, type CellStyle, type Selection, type Workbook } from '@opensheetjs/core';
import { executeWithValidationReview } from '@opensheetjs/renderer';
import {
  currentWorkbookDialog,
  dialogWarningReviewer,
  type WorkbookDialogFeedback,
} from './workbook-dialog.js';

export async function showAppearanceDialog(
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
  const single = range.endRow - range.startRow === 1 && range.endColumn - range.startColumn === 1;
  const form = document.createElement('form');
  form.className = 'sort-form os-appearance-form';
  const field = (text: string) => {
    const label = document.createElement('label');
    label.textContent = text;
    const input = document.createElement('input');
    label.append(input);
    form.append(label);
    return input;
  };
  const size = field('Font size (px)');
  size.type = 'number';
  size.min = '8';
  size.max = '72';
  size.step = 'any';
  const color = field('Text color');
  const background = field('Background');
  const borderColor = field('Border color');
  for (const input of [color, background, borderColor]) {
    input.pattern = '#[0-9a-fA-F]{6}';
    input.placeholder = '#RRGGBB';
    input.spellcheck = false;
  }
  const status = document.createElement('p');
  status.setAttribute('role', 'alert');
  const apply = document.createElement('button');
  apply.type = 'submit';
  apply.textContent = 'Apply';
  const disable = (disabled: boolean) => {
    size.disabled =
      color.disabled =
      background.disabled =
      borderColor.disabled =
      apply.disabled =
        disabled;
  };
  form.append(status, apply);
  let original: CellStyle = {};
  form.onsubmit = async (event) => {
    event.preventDefault();
    if (!currentWorkbookDialog(form, status, isTargetCurrent) || !form.reportValidity()) return;
    const patch: CellStyle = {};
    if (size.value && size.valueAsNumber !== original.fontSize) patch.fontSize = size.valueAsNumber;
    if (color.value && color.value.toLowerCase() !== original.color?.toLowerCase())
      patch.color = color.value.toLowerCase();
    if (background.value && background.value.toLowerCase() !== original.background?.toLowerCase())
      patch.background = background.value.toLowerCase();
    if (
      borderColor.value &&
      (!original.border || borderColor.value.toLowerCase() !== original.borderColor?.toLowerCase())
    ) {
      patch.border = true;
      patch.borderColor = borderColor.value.toLowerCase();
    }
    try {
      checkWrite();
      if (!Object.keys(patch).length) {
        form.closest('dialog')?.close();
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
          payload: { sheetId, range, style: patch },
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
      notice('Cell appearance updated');
    } catch (error) {
      if (!currentWorkbookDialog(form, status, isTargetCurrent)) return;
      status.textContent = error instanceof Error ? error.message : String(error);
      disable(book.revision !== revision || book.isReadOnly);
    }
  };
  disable(single);
  if (single) status.textContent = 'Loading…';
  modal(`Cell appearance — ${rangeAddress(range)}`, form);
  if (!single) {
    size.focus();
    return;
  }
  try {
    const data = await book.readCells(sheetId, range, { fields: ['style'] });
    if (!currentWorkbookDialog(form, status, isTargetCurrent)) return;
    checkWrite();
    original = data.cells[0]?.style ?? {};
    size.value = original.fontSize === undefined ? '' : String(original.fontSize);
    color.value = original.color ?? '';
    background.value = original.background ?? '';
    borderColor.value = original.border ? (original.borderColor ?? '') : '';
    status.textContent = '';
    disable(false);
    size.focus();
  } catch (error) {
    if (currentWorkbookDialog(form, status, isTargetCurrent))
      status.textContent = error instanceof Error ? error.message : String(error);
  }
}
