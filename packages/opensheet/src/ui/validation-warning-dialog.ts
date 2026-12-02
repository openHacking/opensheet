import {
  address,
  OpenSheetError,
  type ValidationWarningDetails,
  type Workbook,
} from '@opensheetjs/core';
import { WorkbookDialog } from './workbook-dialog.js';

export class ValidationWarningDialog {
  private dismiss?: () => void;

  constructor(private container: HTMLElement) {}

  review(
    book: Workbook,
    details: ValidationWarningDetails,
    isCurrent: () => boolean,
    signal?: AbortSignal,
  ): Promise<boolean> {
    if (signal?.aborted || !isCurrent()) return Promise.resolve(false);
    const active = () => isCurrent() && !book.isReadOnly && book.revision === details.revision;
    const conflict = () =>
      new OpenSheetError('REVISION_CONFLICT', 'Workbook changed. Try the edit again.');
    if (!active()) return Promise.reject(conflict());
    this.close();

    const dialog = new WorkbookDialog(this.container);
    const form = document.createElement('form');
    form.className = 'sort-form';
    const summary = document.createElement('p');
    summary.textContent =
      details.warnings === 1 ? '1 validation warning' : `${details.warnings} validation warnings`;
    const examples = document.createElement('ul');
    for (const { sheetId, row, column, ruleId } of details.details.slice(0, 8)) {
      const item = document.createElement('li');
      const sheet = book.getSheetById(sheetId)?.name ?? sheetId;
      item.textContent = `${sheet}!${address(row, column)} · ${ruleId}`;
      examples.append(item);
    }
    const buttons = document.createElement('div');
    buttons.className = 'sort-level';
    const cancel = document.createElement('button');
    cancel.type = 'button';
    cancel.textContent = 'Cancel';
    const save = document.createElement('button');
    save.type = 'submit';
    save.textContent = 'Save anyway';
    buttons.append(cancel, save);
    form.append(summary, examples, buttons);

    return new Promise((resolve, reject) => {
      const finish = (approved: boolean, error?: unknown) => {
        if (this.dismiss !== dismiss) return;
        this.dismiss = undefined;
        signal?.removeEventListener('abort', dismiss);
        dialog.element.removeEventListener('close', dismiss);
        if (dialog.element.open) dialog.element.close();
        dialog.element.remove();
        if (error !== undefined) reject(error);
        else resolve(approved);
      };
      const dismiss = () => finish(false);
      this.dismiss = dismiss;
      cancel.onclick = dismiss;
      dialog.element.addEventListener('close', dismiss, { once: true });
      signal?.addEventListener('abort', dismiss, { once: true });
      form.onsubmit = (event) => {
        event.preventDefault();
        if (!active()) finish(false, conflict());
        else finish(true);
      };
      try {
        if (signal?.aborted) dismiss();
        else {
          dialog.show('Review validation warnings', form);
          cancel.focus();
        }
      } catch (error) {
        finish(false, error);
      }
    });
  }

  close() {
    this.dismiss?.();
  }
}
