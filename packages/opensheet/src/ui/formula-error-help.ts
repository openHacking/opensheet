import { address, formulaErrorExplanation, type Selection, type Workbook } from '@opensheetjs/core';
import { FormulaReferencePreview } from '@opensheetjs/renderer';

type FormulaError = {
  book: Workbook;
  revision: number;
  sheetId: string;
  row: number;
  column: number;
  code: string;
  expression: string;
};

let nextId = 0;
const MAX_CELLS = 128;
const MAX_MATCHES = 8;

export class FormulaErrorHelp {
  private button = document.createElement('button');
  private details = document.createElement('div');
  private explanation = document.createElement('div');
  private references = document.createElement('div');
  private preview = new FormulaReferencePreview();
  private context?: FormulaError;
  private scan?: AbortController;

  constructor(
    container: HTMLElement,
    private actions: { select(selection: Selection): void; focus(): void },
    signal: AbortSignal,
  ) {
    const { button, details, explanation, references } = this;
    button.type = 'button';
    button.className = 'os-formula-error-button';
    button.hidden = true;
    button.setAttribute('aria-expanded', 'false');
    details.className = 'os-formula-error-details';
    details.id = `os-formula-error-${++nextId}`;
    details.hidden = true;
    explanation.setAttribute('role', 'status');
    references.className = 'os-formula-error-references';
    references.setAttribute('role', 'group');
    references.setAttribute('aria-label', 'References with matching errors');
    references.hidden = true;
    details.append(explanation, references);
    button.setAttribute('aria-controls', details.id);
    button.setAttribute('aria-keyshortcuts', 'ArrowDown');
    container.append(button, details);
    button.addEventListener('click', () => (details.hidden ? this.open() : this.close()), {
      signal,
    });
    const onEscape = (event: KeyboardEvent) => {
      if (event.key !== 'Escape' || details.hidden) return;
      event.preventDefault();
      this.close();
      button.focus();
    };
    button.addEventListener(
      'keydown',
      (event) => {
        onEscape(event);
        if (event.key !== 'ArrowDown' || details.hidden) return;
        const first = references.querySelector('button');
        if (!first) return;
        event.preventDefault();
        first.focus();
      },
      { signal },
    );
    details.addEventListener('keydown', onEscape, { signal });
    signal.addEventListener('abort', () => this.close(), { once: true });
  }

  update(book: Workbook, selection: Selection, code: string, expression: string) {
    const text = formulaErrorExplanation(code);
    if (!text) return this.clear();
    const { sheetId, startRow: row, startColumn: column } = selection;
    const current = this.context;
    if (
      current?.book === book &&
      current.revision === book.revision &&
      current.sheetId === sheetId &&
      current.row === row &&
      current.column === column &&
      current.code === code &&
      current.expression === expression
    )
      return;

    const restoreFocus = this.details.contains(document.activeElement);
    this.close();
    this.context = { book, revision: book.revision, sheetId, row, column, code, expression };
    this.button.hidden = false;
    this.button.textContent = code;
    this.button.setAttribute('aria-label', `Explain formula error ${code}`);
    this.explanation.textContent = `${code}: ${text} The error may originate in a referenced cell.`;
    if (restoreFocus) this.button.focus();
  }

  clear() {
    const restoreFocus =
      document.activeElement === this.button || this.details.contains(document.activeElement);
    this.context = undefined;
    this.button.hidden = true;
    this.close();
    if (restoreFocus) this.actions.focus();
  }

  private close() {
    this.scan?.abort();
    this.scan = undefined;
    this.preview.clear();
    this.details.hidden = true;
    this.button.setAttribute('aria-expanded', 'false');
    this.references.hidden = true;
    this.references.replaceChildren();
  }

  private isOpen(context: FormulaError) {
    return (
      this.context === context && !this.details.hidden && context.book.revision === context.revision
    );
  }

  private open() {
    const context = this.context;
    if (!context || context.book.revision !== context.revision) return;
    this.details.hidden = false;
    this.button.setAttribute('aria-expanded', 'true');
    this.preview.update(
      context.book,
      context.sheetId,
      `=${context.expression}`,
      (references) => {
        if (!this.isOpen(context)) return;
        this.scan?.abort();
        const scan = new AbortController();
        this.scan = scan;
        void this.findMatches(
          context,
          references.map(({ selection }) => selection),
          scan.signal,
        ).catch(() => {
          if (!scan.signal.aborted && this.isOpen(context)) {
            this.references.textContent = 'Could not read the referenced cells.';
            this.references.hidden = false;
          }
        });
      },
      () => this.isOpen(context),
    );
  }

  private async findMatches(context: FormulaError, ranges: Selection[], signal: AbortSignal) {
    const { book, code } = context;
    let remaining = MAX_CELLS;
    const seen = new Set<string>();
    const matches = new Map<string, Selection>();
    const visibility = new Map<string, ReturnType<Workbook['cellVisibility']>>();
    for (const { sheetId, ...bounds } of ranges) {
      const cells = (bounds.endRow - bounds.startRow) * (bounds.endColumn - bounds.startColumn);
      const id = `${sheetId}/${address(bounds.startRow, bounds.startColumn)}/${address(bounds.endRow - 1, bounds.endColumn - 1)}`;
      if (seen.has(id) || cells > remaining || book.sheetData(sheetId).hidden) continue;
      seen.add(id);
      remaining -= cells;
      const response = await book.readCells(sheetId, bounds, { fields: ['value'], signal });
      if (signal.aborted || !this.isOpen(context) || response.revision !== context.revision) return;
      for (const { row, column, value } of response.cells) {
        if (sheetId === context.sheetId && row === context.row && column === context.column)
          continue;
        if (value && typeof value === 'object' && value.error === code) {
          if (!visibility.has(sheetId)) visibility.set(sheetId, book.cellVisibility(sheetId));
          if (visibility.get(sheetId)?.(row, column) === false) continue;
          matches.set(`${sheetId}/${row}/${column}`, {
            sheetId,
            startRow: row,
            endRow: row + 1,
            startColumn: column,
            endColumn: column + 1,
          });
          if (matches.size === MAX_MATCHES) break;
        }
      }
      if (!remaining || matches.size === MAX_MATCHES) break;
    }
    if (signal.aborted || !this.isOpen(context)) return;
    if (this.references.contains(document.activeElement)) this.button.focus();
    this.references.replaceChildren();
    this.references.hidden = !matches.size;
    for (const selection of matches.values()) {
      const button = document.createElement('button');
      const { sheetId, startRow, startColumn } = selection;
      const cell = address(startRow, startColumn);
      const label = sheetId === context.sheetId ? cell : `${book.sheetData(sheetId).name}!${cell}`;
      button.type = 'button';
      button.textContent = label;
      button.setAttribute('aria-label', `Go to ${label}`);
      button.addEventListener('click', () => {
        if (!this.isOpen(context)) return;
        this.close();
        this.actions.select(selection);
        this.actions.focus();
      });
      this.references.append(button);
    }
  }
}
