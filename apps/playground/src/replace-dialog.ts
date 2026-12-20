import {
  LIMITS,
  OpenSheetError,
  rangeAddress,
  type Selection,
  type Workbook,
} from '@opensheetjs/core';
import type { OpenSheet } from 'opensheet';
import { currentWorkbookDialog, type WorkbookDialogFeedback } from './feedback.js';
import { $ } from './dom.js';

export function showReplaceDialog(
  book: Workbook,
  selection: Selection,
  initialQuery: string,
  {
    modal,
    notice,
    isCurrent,
    watchWorkbook,
    executeWithValidationReview,
  }: WorkbookDialogFeedback & {
    watchWorkbook: (listener: () => void) => () => void;
    executeWithValidationReview: OpenSheet['commands']['executeWithValidationReview'];
  },
  initialOptions: {
    withinSelection: boolean;
    acrossVisibleWorksheets: boolean;
    wholeCell: boolean;
    caseSensitive: boolean;
    visibleOnly: boolean;
  },
) {
  const baseRevision = book.revision;
  const form = document.createElement('form');
  form.className = 'sort-form';
  const { sheetId, startRow, endRow, startColumn, endColumn } = selection;
  const range = { startRow, endRow, startColumn, endColumn };
  const acrossVisibleWorksheets = initialOptions.acrossVisibleWorksheets;
  const field = (text: string, input: HTMLInputElement) => {
    const label = document.createElement('label');
    label.textContent = text;
    label.append(input);
    return label;
  };
  const query = document.createElement('input');
  query.value = initialQuery;
  query.required = true;
  query.maxLength = LIMITS.text;
  const replacement = document.createElement('input');
  replacement.maxLength = LIMITS.text;
  const status = document.createElement('p');
  status.setAttribute('role', 'alert');
  const preview = document.createElement('button');
  preview.type = 'button';
  preview.tabIndex = 0;
  preview.textContent = 'Preview';
  const save = document.createElement('button');
  save.type = 'submit';
  save.tabIndex = 0;
  const scope = document.createElement('input');
  scope.type = 'checkbox';
  scope.tabIndex = 0;
  scope.checked = initialOptions.withinSelection;
  const wholeCell = document.createElement('input');
  wholeCell.type = 'checkbox';
  wholeCell.tabIndex = 0;
  wholeCell.checked = initialOptions.wholeCell;
  const matchCase = document.createElement('input');
  matchCase.type = 'checkbox';
  matchCase.tabIndex = 0;
  matchCase.checked = initialOptions.caseSensitive;
  const includeHidden = document.createElement('input');
  includeHidden.type = 'checkbox';
  includeHidden.tabIndex = 0;
  includeHidden.checked = !initialOptions.visibleOnly;
  const labelAction = () => {
    save.textContent = acrossVisibleWorksheets
      ? 'Replace in visible worksheets'
      : scope.checked
        ? 'Replace in selection'
        : 'Replace all';
  };
  scope.onchange = labelAction;
  labelAction();
  const controls = [query, replacement, scope, wholeCell, matchCase, includeHidden, preview, save];
  const disable = (disabled: boolean) =>
    controls.forEach((control) => {
      control.disabled = disabled;
    });
  if (book.isReadOnly) {
    disable(true);
    status.textContent = 'Read only. Replacement is disabled.';
  }
  const dialog = $<HTMLDialogElement>('dialog');
  const stale = 'Workbook changed. Close this dialog and try again.';
  let pendingPreview: AbortController | undefined;
  let pendingReplace: AbortController | undefined;
  let stopWatching: (() => void) | undefined;
  let showingPreview = false;
  let composingField: EventTarget | null = null;
  let compositionKey: 'Enter' | 'Escape' | undefined;
  const replaceOptions = () => ({
    ...(acrossVisibleWorksheets
      ? { scope: 'visibleWorksheets' as const }
      : scope.checked
        ? { range }
        : {}),
    wholeCell: wholeCell.checked,
    caseSensitive: matchCase.checked,
    visibleOnly: !includeHidden.checked,
  });
  const clearPreview = () => {
    stopWatching?.();
    stopWatching = undefined;
    pendingPreview?.abort();
    pendingPreview = undefined;
    if (showingPreview) status.textContent = '';
    showingPreview = false;
  };
  form.addEventListener('input', clearPreview);
  form.addEventListener('compositionstart', (event) => {
    composingField = event.target;
    clearPreview();
  });
  form.addEventListener('compositionend', (event) => {
    if (composingField === event.target) composingField = null;
  });
  form.addEventListener('focusout', (event) => {
    if (composingField === event.target) composingField = null;
    compositionKey = undefined;
  });
  // The IME can finish composition before the same key's dialog action runs.
  form.addEventListener('keydown', (event) => {
    if (event.key === 'Enter' || event.key === 'Escape') {
      compositionKey =
        composingField || event.isComposing || event.keyCode === 229 ? event.key : undefined;
    }
  });
  form.addEventListener('keyup', (event) => {
    if (compositionKey === event.key) compositionKey = undefined;
  });
  const keepComposingDialogOpen = (event: Event) => {
    if (form.isConnected && (composingField || compositionKey === 'Escape')) event.preventDefault();
  };
  dialog.addEventListener('cancel', keepComposingDialogOpen);
  dialog.addEventListener(
    'close',
    () => {
      dialog.removeEventListener('cancel', keepComposingDialogOpen);
      clearPreview();
      pendingReplace?.abort();
    },
    { once: true },
  );
  preview.onclick = async () => {
    if (composingField) return;
    clearPreview();
    if (!currentWorkbookDialog(form, status, isCurrent) || !form.reportValidity()) return;
    if (book.revision !== baseRevision) {
      status.textContent = stale;
      return;
    }
    const controller = new AbortController();
    pendingPreview = controller;
    showingPreview = true;
    status.textContent = 'Checking replacements…';
    stopWatching = watchWorkbook(() => {
      if (form.isConnected && dialog.open && isCurrent() && book.revision === baseRevision) return;
      clearPreview();
      disable(true);
      if (currentWorkbookDialog(form, status, isCurrent)) status.textContent = stale;
    });
    try {
      const { cells } = await book.previewReplaceText(sheetId, query.value, replacement.value, {
        ...replaceOptions(),
        signal: controller.signal,
      });
      if (pendingPreview !== controller || !currentWorkbookDialog(form, status, isCurrent)) return;
      status.textContent = cells
        ? `${cells} ${cells === 1 ? 'cell' : 'cells'} will change.`
        : 'No text would change.';
    } catch (error) {
      if (pendingPreview !== controller || !currentWorkbookDialog(form, status, isCurrent)) return;
      status.textContent =
        error instanceof OpenSheetError && error.code === 'REVISION_CONFLICT'
          ? stale
          : error instanceof Error
            ? error.message
            : String(error);
    } finally {
      if (pendingPreview === controller) pendingPreview = undefined;
    }
  };
  form.onsubmit = async (event) => {
    event.preventDefault();
    if (pendingReplace || composingField || compositionKey === 'Enter') return;
    if (!currentWorkbookDialog(form, status, isCurrent)) return;
    if (!form.reportValidity()) return;
    clearPreview();
    const controller = new AbortController();
    pendingReplace = controller;
    disable(true);
    status.textContent = 'Replacing…';
    try {
      const commit = await executeWithValidationReview(
        {
          protocolVersion: 1,
          commandId: crypto.randomUUID(),
          workbookId: book.id,
          baseRevision,
          type: 'core.cells.replace',
          payload: {
            sheetId,
            query: query.value,
            replacement: replacement.value,
            ...replaceOptions(),
          },
        },
        {
          signal: controller.signal,
          isCurrent: () => form.isConnected && dialog.open && isCurrent(),
        },
      );
      if (currentWorkbookDialog(form, status, isCurrent)) {
        dialog.close();
        notice(commit ? 'Text replaced' : 'No text changed');
      }
    } catch (error) {
      if (!currentWorkbookDialog(form, status, isCurrent)) return;
      if (error instanceof OpenSheetError && error.code === 'REVISION_CONFLICT') {
        status.textContent = stale;
        return;
      }
      status.textContent =
        error instanceof OpenSheetError && error.code === 'ABORTED'
          ? 'Replacement cancelled.'
          : error instanceof Error
            ? error.message
            : String(error);
      try {
        disable(book.isReadOnly);
      } catch {
        /* A replaced workbook stays disabled. */
      }
    } finally {
      pendingReplace = undefined;
    }
  };
  form.append(field('Find text', query), field('Replace with', replacement));
  if (!acrossVisibleWorksheets)
    form.append(field(`Within selection (${rangeAddress(range)})`, scope));
  form.append(
    field('Match whole cell', wholeCell),
    field('Match case', matchCase),
    field('Include hidden cells', includeHidden),
  );
  form.append(status, preview, save);
  modal('Replace text', form);
  if (!book.isReadOnly) (query.value ? replacement : query).focus();
}
