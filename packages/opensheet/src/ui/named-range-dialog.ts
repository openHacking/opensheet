import {
  OpenSheetError,
  rangeAddress,
  type Command,
  type NamedRange,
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

export async function showNamedRangeDialog(
  book: Workbook,
  selection: Selection,
  feedback: WorkbookDialogFeedback,
  canEdit: () => boolean,
  goTo: (selection: Selection) => void,
) {
  const { modal, notice, isCurrent, isTargetCurrent = isCurrent } = feedback;
  const baseRevision = book.revision;
  const { sheetId, ...range } = selection;
  const form = document.createElement('form');
  form.className = 'sort-form os-named-range-form';
  const controls = document.createElement('div');
  controls.className = 'os-named-range-controls';
  controls.hidden = true;
  const entries = document.createElement('select');
  const name = document.createElement('input');
  name.required = true;
  name.maxLength = 255;
  name.autocomplete = 'off';
  const scope = document.createElement('select');
  scope.add(new Option('Workbook', ''));
  scope.add(new Option(book.sheetData(sheetId).name, sheetId));
  const target = document.createElement('output');
  target.setAttribute('aria-label', 'Target range');
  function field(text: string, control: HTMLElement) {
    const label = document.createElement('label');
    label.textContent = text;
    label.append(control);
    return label;
  }
  const nameField = field('Name', name);
  const scopeField = field('Scope', scope);
  const actionRow = document.createElement('div');
  actionRow.className = 'sort-level';
  function button(text: string, type: 'button' | 'submit' = 'button') {
    const element = document.createElement('button');
    element.type = type;
    element.textContent = text;
    actionRow.append(element);
    return element;
  }
  const save = button('Create name', 'submit');
  const go = button('Go to range');
  const remove = button('Delete name');
  const status = document.createElement('p');
  status.setAttribute('role', 'alert');
  status.textContent = 'Loading…';
  controls.append(
    field('Named range', entries),
    nameField,
    scopeField,
    field('Target', target),
    actionRow,
  );
  form.append(controls, status);

  const definitions = new Map<string, NamedRange>();
  const selected = () => definitions.get(entries.value);
  const stale = 'Workbook changed. Reopen Named ranges to continue.';
  const writable = () => canEdit() && !book.isReadOnly;
  const current = () => currentWorkbookDialog(form, status, isCurrent);
  const checkRevision = () => {
    if (!current()) return false;
    if (baseRevision === book.revision && !book.persistenceState.pending) return true;
    status.textContent = stale;
    return false;
  };
  const refresh = () => {
    const entry = selected();
    const targetRange = entry ? entry.target : { sheetId, range };
    const sheet = targetRange && book.sheetData(targetRange.sheetId);
    const edit = writable();
    nameField.hidden = !edit;
    name.disabled = !edit;
    scopeField.hidden = !!entry || !edit;
    scope.disabled = scopeField.hidden;
    save.hidden = !edit;
    save.textContent = entry ? 'Rename' : 'Create name';
    save.disabled = !edit || !name.value.trim() || entry?.name === name.value.trim();
    remove.hidden = !edit || !entry;
    remove.disabled = remove.hidden;
    go.hidden = !entry;
    go.disabled = !sheet || sheet.hidden;
    target.value =
      sheet && targetRange
        ? `${sheet.name}!${rangeAddress(targetRange.range)}${sheet.hidden ? ' (hidden)' : ''}`
        : '#REF!';
  };
  entries.onchange = () => {
    if (!checkRevision()) return;
    name.value = selected()?.name ?? '';
    status.textContent = '';
    refresh();
  };
  name.oninput = () => {
    if (checkRevision()) refresh();
  };
  go.onclick = () => {
    if (!checkRevision()) return;
    const destination = selected()?.target;
    if (!destination || book.sheetData(destination.sheetId).hidden) return;
    form.closest('dialog')?.close();
    goTo({ ...destination.range, sheetId: destination.sheetId });
  };
  let pending = false;
  const persist = async (deleting: boolean) => {
    if (pending || !checkRevision() || !writable()) return;
    const entry = selected();
    if (!entry && !isTargetCurrent()) {
      status.textContent = 'Selection changed. Reopen Named ranges to use the new selection.';
      return;
    }
    if (deleting ? !entry : save.disabled) return;
    const value = name.value.trim();
    const command: Command = deleting
      ? { type: 'core.workbook.removeNamedRange', payload: { id: entry!.id } }
      : entry
        ? { type: 'core.workbook.renameNamedRange', payload: { id: entry.id, name: value } }
        : {
            type: 'core.workbook.namedRanges',
            payload: {
              names: [
                ...definitions.values(),
                {
                  id: crypto.randomUUID(),
                  name: value,
                  scopeSheetId: scope.value || null,
                  target: { sheetId, range },
                },
              ],
            },
          };
    pending = true;
    status.textContent = 'Saving…';
    const operation = startDialogOperation(form, status, deleting ? remove : save, 'Cancel save');
    let retry = false;
    try {
      await writeWithValidationReview(
        book,
        () =>
          book.execute(
            {
              ...command,
              protocolVersion: 1,
              commandId: crypto.randomUUID(),
              workbookId: book.id,
              baseRevision,
            },
            { signal: operation.signal },
          ),
        {
          signal: operation.signal,
          reviewValidationWarning: dialogWarningReviewer(
            form,
            status,
            isCurrent,
            feedback.reviewValidationWarning,
          ),
        },
      );
      if (!current()) return;
      form.closest('dialog')?.close();
      notice(deleting ? 'Name deleted' : entry ? 'Name renamed' : 'Name created');
    } catch (error) {
      if (!current()) return;
      retry = baseRevision === book.revision && writable();
      status.textContent = !retry
        ? stale
        : error instanceof OpenSheetError && error.code === 'ABORTED'
          ? 'Save cancelled.'
          : error instanceof Error
            ? error.message
            : String(error);
    } finally {
      pending = false;
      operation.finish(retry);
      if (retry) refresh();
    }
  };
  form.onsubmit = (event) => {
    event.preventDefault();
    void persist(false);
  };
  remove.onclick = () => void persist(true);
  modal('Named ranges', form);
  try {
    const names = await book.getNamedRanges();
    if (!checkRevision()) return;
    const edit = writable();
    if (edit) entries.add(new Option('New named range', ''));
    for (const entry of names) {
      definitions.set(entry.id, entry);
      const scopeName = entry.scopeSheetId ? book.sheetData(entry.scopeSheetId).name : 'Workbook';
      entries.add(new Option(`${entry.name} · ${scopeName}`, entry.id));
    }
    if (!entries.options.length) {
      status.textContent = 'No named ranges.';
      return;
    }
    entries.value = names[0]?.id ?? '';
    name.value = selected()?.name ?? '';
    refresh();
    status.textContent = '';
    controls.hidden = false;
    (selected() ? entries : name).focus();
  } catch (error) {
    if (current()) status.textContent = error instanceof Error ? error.message : String(error);
  }
}
