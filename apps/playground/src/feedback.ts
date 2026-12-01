import { createBindings } from './bindings.js';
import { $ } from './dom.js';
export function createFeedback() {
  const bindings = createBindings();
  let timer: ReturnType<typeof setTimeout> | undefined;
  function notice(message: string) {
    const status = $('notice');
    status.textContent = message;
    status.hidden = false;
    clearTimeout(timer);
    const dismiss = () => {
      if (timer !== timeout) return;
      clearTimeout(timeout);
      timer = undefined;
      status.hidden = true;
    };
    const timeout = setTimeout(dismiss, 5000);
    timer = timeout;
    return dismiss;
  }
  function modal(title: string, content: HTMLElement) {
    $('dialog-title').textContent = title;
    $('dialog-content').replaceChildren(content);
    $('dialog').scrollTop = 0;
    ($('dialog') as HTMLDialogElement).showModal();
  }
  bindings.on($('dialog-close'), 'click', () => ($('dialog') as HTMLDialogElement).close());
  function textModal(title: string, text: string) {
    const pre = document.createElement('pre');
    pre.textContent = text;
    modal(title, pre);
  }
  return {
    notice,
    modal,
    textModal,
    dispose() {
      clearTimeout(timer);
      bindings.dispose();
    },
  };
}
export type Feedback = ReturnType<typeof createFeedback>;
export type WorkbookDialogFeedback = Pick<Feedback, 'modal' | 'notice'> & {
  isCurrent: () => boolean;
};

export function currentWorkbookDialog(
  form: HTMLElement,
  status: HTMLElement,
  isCurrent: () => boolean,
) {
  if (!form.isConnected || !($('dialog') as HTMLDialogElement).open) return false;
  if (isCurrent()) return true;
  status.textContent = 'Workbook changed. Check the previous operation before trying again.';
  return false;
}
