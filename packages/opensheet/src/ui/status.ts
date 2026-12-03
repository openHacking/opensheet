import type { Selection, Workbook } from '@opensheetjs/core';

type SelectionSummary = { book: Workbook; revision: number; key: string; label?: string };

export class StatusBar {
  readonly element = document.createElement('div');
  private summary?: SelectionSummary;

  constructor() {
    this.element.className = 'os-status';
    this.element.textContent = 'Ready';
  }
  private show(label: string) {
    const text = `${label}  ·  Local only`;
    if (this.element.textContent !== text) this.element.textContent = text;
  }

  async update(book: Workbook, s: Selection | null) {
    if (!s) {
      this.summary = undefined;
      return;
    }
    const count = (s.endRow - s.startRow) * (s.endColumn - s.startColumn);
    const label = count > 1 ? `${count} cells` : 'Ready';
    if (count <= 1 || count > 10000) {
      this.summary = undefined;
      this.show(label);
      return;
    }
    const key = JSON.stringify([s.sheetId, s.startRow, s.endRow, s.startColumn, s.endColumn]);
    const revision = book.revision;
    const previous = this.summary;
    if (previous?.book === book && previous.revision === revision && previous.key === key) {
      this.show(previous.label ?? label);
      return;
    }

    const summary: SelectionSummary = { book, revision, key };
    this.summary = summary;
    this.show(label);
    try {
      const values = await book.getSheetById(s.sheetId)!.range(s).getValues();
      if (this.summary !== summary || book.revision !== revision) return;
      let sum = 0;
      let hasNumbers = false;
      for (const row of values)
        for (const value of row)
          if (typeof value === 'number') {
            sum += value;
            hasNumbers = true;
          }
      summary.label = hasNumbers ? `${label} · Sum ${sum.toLocaleString()}` : label;
      this.show(summary.label);
    } catch (error) {
      if (this.summary !== summary || book.revision !== revision) return;
      this.summary = undefined;
      throw error;
    }
  }
}
