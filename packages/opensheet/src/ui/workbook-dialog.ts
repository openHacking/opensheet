import type { ValidationReviewOptions } from '@opensheetjs/renderer';

export type WorkbookDialogFeedback = {
  modal(title: string, content: HTMLElement): void;
  notice(message: string): void;
  isCurrent(): boolean;
  isTargetCurrent?(): boolean;
  reviewValidationWarning?: ValidationReviewOptions['reviewValidationWarning'];
};

export function currentWorkbookDialog(
  form: HTMLElement,
  status: HTMLElement,
  isCurrent: () => boolean,
) {
  if (!form.closest('dialog')?.open) return false;
  if (isCurrent()) return true;
  status.textContent = 'Workbook changed. Check the previous operation before trying again.';
  return false;
}

export function dialogWarningReviewer(
  form: HTMLElement,
  status: HTMLElement,
  isCurrent: () => boolean,
  review: ValidationReviewOptions['reviewValidationWarning'],
): ValidationReviewOptions['reviewValidationWarning'] {
  if (!review) return;
  return async (details, signal) =>
    currentWorkbookDialog(form, status, isCurrent) &&
    (await review(details, signal)) &&
    currentWorkbookDialog(form, status, isCurrent);
}

export function startDialogOperation(
  form: HTMLFormElement,
  status: HTMLElement,
  trigger: HTMLButtonElement,
  cancelLabel: string,
) {
  const controller = new AbortController();
  const controls = form.querySelectorAll<
    HTMLButtonElement | HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement
  >('button:enabled, input:enabled, select:enabled, textarea:enabled');
  controls.forEach((control) => (control.disabled = true));
  const cancel = document.createElement('button');
  cancel.type = 'button';
  cancel.textContent = cancelLabel;
  cancel.onclick = () => {
    cancel.disabled = true;
    status.textContent = 'Cancelling…';
    controller.abort();
  };
  form.append(cancel);
  cancel.focus();
  return {
    signal: controller.signal,
    abort: () => controller.abort(),
    finish(retry: boolean) {
      const restoreFocus =
        document.activeElement === cancel || document.activeElement === document.body;
      cancel.remove();
      if (retry) {
        controls.forEach((control) => (control.disabled = false));
        if (restoreFocus) trigger.focus();
      }
    },
  };
}

export class WorkbookDialog {
  readonly element = document.createElement('dialog');
  private title = document.createElement('h2');
  private content = document.createElement('div');
  private close = document.createElement('button');
  private composingField: Node | null = null;
  private compositionKey: 'Enter' | 'Escape' | undefined;

  constructor(container: HTMLElement) {
    this.element.className = 'os-workbook-dialog';
    this.title.id = `os-dialog-${crypto.randomUUID()}`;
    this.element.setAttribute('aria-labelledby', this.title.id);
    this.close.type = 'button';
    this.close.setAttribute('aria-label', 'Close dialog');
    this.close.textContent = '×';
    this.close.onclick = () => this.element.close();
    this.content.addEventListener('compositionstart', (event) => {
      if (event.target instanceof Node) this.composingField = event.target;
    });
    this.content.addEventListener('compositionend', (event) => {
      if (this.composingField === event.target) this.composingField = null;
    });
    this.content.addEventListener('focusout', (event) => {
      if (this.composingField === event.target) this.composingField = null;
      this.compositionKey = undefined;
    });
    this.element.addEventListener('keydown', (event) => {
      if (event.key !== 'Enter' && event.key !== 'Escape') return;
      if (event.repeat && event.key === this.compositionKey) return;
      // Composition can finish before the browser performs this key's default action.
      this.compositionKey =
        this.content.contains(this.composingField) || event.isComposing || event.keyCode === 229
          ? event.key
          : undefined;
    });
    this.element.addEventListener('keyup', (event) => {
      if (this.compositionKey === event.key) this.compositionKey = undefined;
    });
    this.element.addEventListener('cancel', (event) => {
      if (this.content.contains(this.composingField) || this.compositionKey === 'Escape')
        event.preventDefault();
    });
    this.content.addEventListener(
      'submit',
      (event) => {
        if (!this.content.contains(this.composingField) && this.compositionKey !== 'Enter') return;
        event.preventDefault();
        event.stopPropagation();
      },
      { capture: true },
    );
    const header = document.createElement('header');
    header.append(this.title, this.close);
    this.element.append(header, this.content);
    container.append(this.element);
  }

  show(title: string, content: HTMLElement) {
    this.composingField = null;
    this.compositionKey = undefined;
    this.title.textContent = title;
    this.content.replaceChildren(content);
    this.element.scrollTop = 0;
    if (!this.element.open) this.element.showModal();
  }
}
