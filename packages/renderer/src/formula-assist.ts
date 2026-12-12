import {
  formulaHelp,
  formulaNameSpanAt,
  type FormulaHelp,
  type NamedRange,
  type Workbook,
} from '@opensheetjs/core';
import { cycleFormulaReference, namesAtRevision } from './formula-references.js';
let nextId = 0;

type NameContext = { book: Workbook; sheetId: string };
type Choice = {
  start: number;
  end: number;
  text: string;
  label: string;
  namesFor?: NameContext & { revision: number };
};

export class FormulaAssist {
  readonly element = document.createElement('div');
  private list = document.createElement('div');
  private hint = document.createElement('div');
  private choices: Choice[] = [];
  private nameRequest?: ReturnType<typeof namesAtRevision>;
  private selected = 0;
  private composing = false;
  private picking = false;
  constructor(
    private input: HTMLInputElement | HTMLTextAreaElement,
    signal: AbortSignal,
    private mode: 'bar' | 'cell' = 'bar',
    private nameContext?: () => NameContext | undefined,
  ) {
    const id = `os-formula-help-${++nextId}`;
    this.element.className = 'os-formula-assist';
    this.list.id = id;
    this.list.setAttribute('role', 'listbox');
    this.list.setAttribute('aria-label', 'Formula suggestions');
    this.hint.id = `${id}-hint`;
    this.hint.setAttribute('role', 'status');
    this.hint.setAttribute('aria-live', 'polite');
    this.hint.setAttribute('aria-atomic', 'true');
    this.element.append(this.list, this.hint);
    if (mode === 'bar') input.setAttribute('role', 'combobox');
    input.setAttribute('aria-autocomplete', 'list');
    if (mode === 'bar') {
      input.setAttribute('aria-keyshortcuts', 'Alt+ArrowDown F4');
      input.title = 'Alt+Down: select a cell reference; F4: change reference anchoring';
    } else {
      input.setAttribute('aria-keyshortcuts', 'F4');
    }
    input.setAttribute('aria-controls', id);
    input.setAttribute('aria-describedby', this.hint.id);
    this.hide();
    input.addEventListener('input', () => this.refresh(), { signal });
    input.addEventListener('focus', () => this.refresh(), { signal });
    input.addEventListener('click', () => this.refresh(), { signal });
    input.addEventListener(
      'select',
      () => {
        if (input.selectionStart !== input.selectionEnd) this.refresh();
      },
      { signal },
    );
    input.addEventListener(
      'keyup',
      (e) => {
        const { key, shiftKey } = e as KeyboardEvent;
        if (
          ['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(key) ||
          ((!this.choices.length || shiftKey) && ['ArrowUp', 'ArrowDown'].includes(key))
        )
          this.refresh();
      },
      { signal },
    );
    input.addEventListener(
      'blur',
      () => {
        this.composing = false;
        this.hide();
      },
      { signal },
    );
    input.addEventListener(
      'compositionstart',
      () => {
        this.composing = true;
        this.hide();
      },
      { signal },
    );
    input.addEventListener(
      'compositionend',
      () => {
        this.composing = false;
        this.refresh();
      },
      { signal },
    );
    input.addEventListener(
      'keydown',
      (event) => {
        const e = event as KeyboardEvent;
        if (
          this.picking ||
          this.composing ||
          e.isComposing ||
          e.keyCode === 229 ||
          input.readOnly ||
          e.altKey ||
          e.ctrlKey ||
          e.metaKey
        )
          return;
        if (e.key === 'F4' && !e.shiftKey) {
          const start = input.selectionStart ?? 0;
          const end = input.selectionEnd ?? start;
          const edit = cycleFormulaReference(input.value, start, end);
          if (edit) {
            e.preventDefault();
            input.setRangeText(edit.text, edit.start, edit.end, start === end ? 'end' : 'select');
            input.dispatchEvent(new Event('input', { bubbles: true }));
          }
          return;
        }
        const count = this.choices.length;
        if (!count) return;
        if (!e.shiftKey && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
          e.preventDefault();
          this.selected = (this.selected + (e.key === 'ArrowDown' ? 1 : -1) + count) % count;
          this.renderOptions();
        } else if (e.key === 'Enter' || (e.key === 'Tab' && !e.shiftKey)) {
          e.preventDefault();
          this.accept();
        } else if (e.key === 'Escape') {
          e.preventDefault();
          this.hide();
        }
      },
      { signal },
    );
    this.list.addEventListener(
      'mousedown',
      (event) => {
        const option = (event.target as Element).closest<HTMLElement>('[data-formula-choice]');
        if (!option) return;
        event.preventDefault();
        this.selected = Number(option.dataset.formulaChoice);
        this.accept();
      },
      { signal },
    );
  }
  hide() {
    this.choices = [];
    this.nameRequest = undefined;
    this.list.replaceChildren();
    this.hint.textContent = '';
    this.element.hidden = true;
    if (this.mode === 'bar') this.input.setAttribute('aria-expanded', 'false');
    this.input.removeAttribute('aria-activedescendant');
  }
  setPicking(picking: boolean) {
    this.picking = picking;
    this.hide();
  }
  announceReference(text: string) {
    this.hint.textContent = text;
    this.element.hidden = false;
  }
  refresh(keepChoice = false) {
    if (this.picking) return;
    if (this.composing || this.input.readOnly || document.activeElement !== this.input) {
      this.hide();
      return;
    }
    const chosen = keepChoice ? this.choices[this.selected]?.label : undefined;
    const source = this.input.value;
    const cursor = this.input.selectionStart ?? source.length;
    const hasSelection = (this.input.selectionEnd ?? cursor) !== cursor;
    const { completion, call } = formulaHelp(source, cursor);
    this.choices =
      completion && !hasSelection
        ? completion.functions.map(({ name, signature }) => ({
            start: completion.start,
            end: completion.end,
            text: name,
            label: signature,
          }))
        : [];
    if (!hasSelection) this.addNameChoices(source, cursor);
    this.selected = Math.max(
      0,
      this.choices.findIndex(({ label }) => label === chosen),
    );
    this.renderOptions();
    this.renderHint(call);
    this.element.hidden = !this.choices.length && !call;
  }
  private renderHint(call: FormulaHelp['call']) {
    if (!call) {
      this.hint.textContent = '';
      return;
    }
    const { signature, description, maxArgs } = call.definition;
    const detail =
      maxArgs > 0 && call.argument >= maxArgs
        ? ` Supports up to ${maxArgs} arguments. ${description}`
        : ` ${description}`;
    const { parameter } = call;
    if (!parameter) {
      if (this.hint.textContent !== signature + detail) this.hint.textContent = signature + detail;
      return;
    }
    const name = signature.slice(parameter.start, parameter.end);
    const announcement = ` Argument ${call.argument + 1}, ${name.replace(/^\[|\]$/g, '')}.`;
    if (this.hint.textContent === signature + announcement + detail) return;
    const active = document.createElement('strong');
    active.textContent = name;
    const spoken = document.createElement('span');
    spoken.className = 'os-sr-only';
    spoken.textContent = announcement;
    this.hint.replaceChildren(
      signature.slice(0, parameter.start),
      active,
      signature.slice(parameter.end),
      spoken,
      detail,
    );
  }
  private addNameChoices(source: string, cursor: number) {
    const context = this.nameContext?.();
    const span = context?.book.usesNamedFormulas() && formulaNameSpanAt(source, cursor);
    if (!context || !span) return;
    const { book, sheetId } = context;
    const scope = span.sheet === undefined ? sheetId : book.getSheetByName(span.sheet)?.id;
    if (!scope) return;
    const entry = namesAtRevision(book);
    if (!entry.names) {
      if (this.nameRequest === entry) return;
      this.nameRequest = entry;
      void entry.pending.then((names) => {
        if (this.nameRequest !== entry) return;
        this.nameRequest = undefined;
        if (names && this.nameContext?.()?.book === book && book.revision === entry.revision)
          this.refresh(true);
      });
      return;
    }
    const prefix = span.prefix.toUpperCase();
    const inScope = (scopes: ReadonlyMap<string | null, NamedRange> | undefined) =>
      scopes?.get(scope) ?? (span.sheet === undefined ? scopes?.get(null) : undefined);
    if (prefix === span.name.toUpperCase() && inScope(entry.names.get(prefix))?.target) {
      this.choices = [];
      return;
    }
    let added = 0;
    for (const [key, scopes] of entry.names) {
      if (!key.startsWith(prefix) || key === span.name.toUpperCase()) continue;
      const range = inScope(scopes);
      if (!range?.target) continue;
      this.choices.push({
        start: span.start,
        end: span.end,
        text: range.name,
        label: range.name,
        namesFor: { ...context, revision: entry.revision },
      });
      if (++added === 8) break;
    }
  }
  private renderOptions() {
    this.list.replaceChildren();
    this.choices.forEach(({ label }, index) => {
      const option = document.createElement('div');
      option.id = `${this.list.id}-${index}`;
      option.dataset.formulaChoice = String(index);
      option.setAttribute('role', 'option');
      option.setAttribute('aria-selected', String(index === this.selected));
      option.textContent = label;
      this.list.append(option);
      if (index === this.selected) this.input.setAttribute('aria-activedescendant', option.id);
    });
    if (this.mode === 'bar')
      this.input.setAttribute('aria-expanded', String(this.choices.length > 0));
    if (!this.choices.length) this.input.removeAttribute('aria-activedescendant');
  }
  private accept() {
    const choice = this.choices[this.selected];
    if (!choice) return;
    const { start, end, text, namesFor } = choice;
    if (namesFor) {
      const current = this.nameContext?.();
      if (
        current?.book !== namesFor.book ||
        current.sheetId !== namesFor.sheetId ||
        current.book.revision !== namesFor.revision
      ) {
        this.refresh();
        return;
      }
    }
    const isFunction = !namesFor;
    const hasParen = this.input.value[end] === '(';
    this.input.setRangeText(text + (isFunction && !hasParen ? '(' : ''), start, end, 'end');
    if (isFunction && hasParen) {
      const cursor = (this.input.selectionStart ?? 0) + 1;
      this.input.setSelectionRange(cursor, cursor);
    }
    this.input.dispatchEvent(new Event('input', { bubbles: true }));
    if (!isFunction) {
      // Accepting a name must leave the next Enter available to commit the formula.
      this.choices = [];
      this.renderOptions();
      this.element.hidden = !this.hint.textContent;
    }
  }
}
