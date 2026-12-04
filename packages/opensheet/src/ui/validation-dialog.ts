import {
  address,
  intersects,
  OpenSheetError,
  rangeAddress,
  uid,
  type Selection,
  type ValidationEntry,
  type Workbook,
} from '@opensheetjs/core';
import { writeWithValidationReview } from '@opensheetjs/renderer';
import {
  describeValidationRule,
  labeledValidationField,
  validationRuleFields,
} from './validation-rule-fields.js';
import {
  currentWorkbookDialog,
  dialogWarningReviewer,
  startDialogOperation,
  type WorkbookDialogFeedback,
} from './workbook-dialog.js';

export function validationErrorMessage(error: unknown, book?: Workbook): string {
  const message = error instanceof Error ? error.message : String(error);
  if (!book || !(error instanceof OpenSheetError) || error.code !== 'VALIDATION_REJECTED')
    return message;
  const report = error.details as
    | { sheetId: string; details: Array<{ row: number; column: number; policy: string }> }
    | undefined;
  if (typeof report?.sheetId !== 'string' || !Array.isArray(report.details)) return message;
  const invalid = report.details.find(
    (entry) =>
      entry?.policy === 'reject' &&
      Number.isSafeInteger(entry.row) &&
      Number.isSafeInteger(entry.column) &&
      entry.row >= 0 &&
      entry.column >= 0,
  );
  const sheet = book.getSheetById(report.sheetId);
  return sheet && invalid
    ? `${sheet.name}!${address(invalid.row, invalid.column)} fails data validation.`
    : message;
}

export async function showValidationDialog(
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
  const baseRevision = book.revision;
  const form = document.createElement('form');
  form.className = 'sort-form os-validation-form';
  const controls = document.createElement('fieldset');
  controls.className = 'sort-form';
  controls.disabled = true;
  const rule = document.createElement('select');
  const range = document.createElement('input');
  range.required = true;
  range.spellcheck = false;
  const fields = validationRuleFields();
  const buttons = document.createElement('div');
  buttons.className = 'sort-level';
  const remove = document.createElement('button');
  remove.type = 'button';
  remove.textContent = 'Delete rule';
  const save = document.createElement('button');
  save.type = 'submit';
  save.textContent = 'Save rule';
  const status = document.createElement('p');
  status.setAttribute('role', 'alert');
  status.textContent = 'Loading rules…';
  buttons.append(save, remove);
  controls.append(
    labeledValidationField('Rule', rule),
    labeledValidationField('Applies to', range),
    fields.element,
    buttons,
  );
  form.append(controls, status);
  let rules: ValidationEntry[] = [];
  let pending = false;
  const current = () => isTargetCurrent() && book.revision === baseRevision && !book.isReadOnly;
  const stale = 'Workbook changed. Open Data validation again.';
  const loadRule = () => {
    const selected = rules.find(({ id }) => id === rule.value);
    range.value = rangeAddress(selected?.range ?? selection);
    fields.load(
      selected?.rule ?? {
        kind: 'number',
        operator: 'gte',
        first: 0,
        allowBlank: true,
        policy: 'reject',
      },
    );
    remove.disabled = selected === undefined;
    status.textContent = '';
  };
  rule.onchange = loadRule;

  const persist = async (deleting: boolean) => {
    if (pending || !currentWorkbookDialog(form, status, isTargetCurrent)) return;
    if (!current()) {
      status.textContent = stale;
      controls.disabled = true;
      return;
    }
    let next: ValidationEntry[];
    try {
      const index = rules.findIndex(({ id }) => id === rule.value);
      if (deleting) {
        if (index < 0) return;
        next = rules.filter((entry) => entry.id !== rule.value);
      } else {
        const entry: ValidationEntry = {
          id: rules[index]?.id ?? uid('rule'),
          range: sheet.range(range.value).bounds,
          rule: fields.read(),
        };
        next = [...rules];
        if (index < 0) next.push(entry);
        else next[index] = entry;
      }
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : String(error);
      return;
    }

    pending = true;
    const trigger = deleting ? remove : save;
    const operation = startDialogOperation(form, status, trigger, 'Cancel save');
    let retry = false;
    status.textContent = 'Saving…';
    try {
      const command = {
        protocolVersion: 1 as const,
        workbookId: book.id,
        commandId: uid('cmd'),
        baseRevision,
        type: 'core.sheet.validation',
        payload: { sheetId: sheet.id, rules: next },
      };
      await writeWithValidationReview(
        book,
        () => book.execute(command, { signal: operation.signal }),
        {
          signal: operation.signal,
          reviewValidationWarning: dialogWarningReviewer(
            form,
            status,
            current,
            reviewValidationWarning,
          ),
        },
      );
      if (!currentWorkbookDialog(form, status, isCurrent)) return;
      form.closest('dialog')?.close();
      notice(deleting ? 'Validation rule deleted' : 'Validation rule saved');
    } catch (error) {
      if (!currentWorkbookDialog(form, status, isCurrent)) return;
      retry = current() && !(error instanceof OpenSheetError && error.code === 'REVISION_CONFLICT');
      status.textContent = !retry
        ? stale
        : error instanceof OpenSheetError && error.code === 'ABORTED'
          ? 'Save cancelled.'
          : validationErrorMessage(error, book);
    } finally {
      pending = false;
      operation.finish(retry);
    }
  };
  form.onsubmit = (event) => {
    event.preventDefault();
    void persist(false);
  };
  remove.onclick = () => void persist(true);
  modal('Data validation', form);
  try {
    rules = await sheet.getValidationRules();
    if (!currentWorkbookDialog(form, status, isTargetCurrent)) return;
    if (!current()) {
      status.textContent = stale;
      return;
    }
    rule.add(new Option('New rule', ''));
    for (const entry of rules)
      rule.add(
        new Option(
          `${rangeAddress(entry.range)} · ${describeValidationRule(entry.rule)}`,
          entry.id,
        ),
      );
    rule.value = rules.find((entry) => intersects(entry.range, selection))?.id ?? '';
    loadRule();
    controls.disabled = false;
    (rule.value ? rule : range).focus();
  } catch (error) {
    if (!currentWorkbookDialog(form, status, isCurrent)) return;
    status.textContent = error instanceof Error ? error.message : String(error);
  }
}
