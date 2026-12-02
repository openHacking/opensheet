import {
  address,
  OpenSheetError,
  type CellValue,
  type ValidationEntry,
  type Workbook,
} from '@opensheetjs/core';

type Choice = string | number | boolean;
export type ValidationCellTarget = {
  sheetId: string;
  row: number;
  column: number;
  revision: number;
  selectionVersion: number;
};
type VisibleCell = ValidationCellTarget & {
  stamp: string;
  x: number;
  y: number;
  value: CellValue;
};

function listChoices(rules: ValidationEntry[], row: number, column: number): Choice[] {
  const lists = rules.flatMap(({ range, rule }) =>
    rule.kind === 'list' &&
    row >= range.startRow &&
    row < range.endRow &&
    column >= range.startColumn &&
    column < range.endColumn
      ? [rule]
      : [],
  );
  const rejecting = lists.filter((rule) => rule.policy === 'reject');
  const source = rejecting[0] ?? lists[0];
  if (!source) return [];
  const seen = new Set<Choice>();
  let choices = source.values.filter((value) => {
    if (value === '' || seen.has(value)) return false;
    seen.add(value);
    return true;
  });
  for (const { values } of rejecting.slice(1)) {
    if (!choices.length) break;
    const allowed = new Set(values);
    choices = choices.filter((value) => allowed.has(value));
  }
  return choices;
}

export class ValidationCellControl {
  readonly element = document.createElement('div');
  private select = document.createElement('select');
  private checkbox = document.createElement('input');
  private current?: VisibleCell;
  private interaction?: { target: VisibleCell; choices: Choice[] };
  private options: Choice[] = [];
  private cached?: { stamp: string; sheetId: string; rules?: ValidationEntry[]; conflict?: number };
  private pending = false;

  constructor(
    private book: Workbook,
    private signal: AbortSignal,
    private schedule: () => void,
    private write: (target: ValidationCellTarget, value: Choice) => Promise<void>,
    private onError: (error: unknown) => void,
  ) {
    this.element.className = 'os-validation-cell-control';
    this.element.hidden = true;
    this.checkbox.type = 'checkbox';
    this.element.append(this.select, this.checkbox);
    const begin = () => {
      if (this.current) this.interaction = { target: this.current, choices: this.options };
    };
    this.element.addEventListener('focusin', begin, { signal });
    this.element.addEventListener('pointerdown', begin, { signal });
    this.element.addEventListener(
      'keydown',
      () => {
        if (!this.interaction) begin();
      },
      { signal },
    );
    for (const type of [
      'pointerdown',
      'dblclick',
      'contextmenu',
      'keydown',
      'copy',
      'cut',
      'paste',
    ])
      this.element.addEventListener(type, (event) => event.stopPropagation(), { signal });
    this.select.addEventListener(
      'change',
      () => {
        const value = (this.interaction?.choices ?? this.options)[this.select.selectedIndex - 1];
        this.choose(value);
      },
      { signal },
    );
    this.checkbox.addEventListener('change', () => this.choose(this.checkbox.checked), { signal });
  }

  private choose(value: Choice | undefined) {
    const target = this.interaction?.target ?? this.current;
    this.interaction = undefined;
    if (!target || !this.current || value === undefined || this.pending) return;
    this.pending = true;
    const focused = this.element.contains(document.activeElement);
    this.syncValue(this.current.value);
    void this.write(target, value)
      .catch((error) => {
        if (!this.signal.aborted) this.onError(error);
      })
      .finally(() => {
        this.pending = false;
        if (!this.signal.aborted) {
          if (
            focused &&
            document.activeElement === document.body &&
            this.current?.selectionVersion === target.selectionVersion
          )
            this.element.parentElement?.focus();
          this.schedule();
        }
      });
  }

  focus(): boolean {
    if (this.element.hidden || this.pending) return false;
    (this.checkbox.hidden ? this.select : this.checkbox).focus();
    return true;
  }

  private syncValue(value: CellValue) {
    const index = this.options.findIndex((option) => option === value) + 1;
    if (this.select.selectedIndex !== index) this.select.selectedIndex = index;
    this.checkbox.checked = value === true;
    this.checkbox.indeterminate = typeof value !== 'boolean';
    this.select.disabled = this.checkbox.disabled = this.pending;
  }

  private loadRules(target: VisibleCell) {
    const request: NonNullable<ValidationCellControl['cached']> = {
      stamp: target.stamp,
      sheetId: target.sheetId,
    };
    this.cached = request;
    void this.book.validationRules(target.sheetId).then(
      (rules) => {
        if (this.signal.aborted || this.cached !== request) return;
        request.rules = rules;
        this.schedule();
      },
      (error) => {
        if (this.signal.aborted || this.cached !== request) return;
        if (error instanceof OpenSheetError && error.code === 'REVISION_CONFLICT') {
          request.conflict = target.revision;
          this.schedule();
        }
      },
    );
  }

  private buildControl(target: VisibleCell, rules: ValidationEntry[]) {
    this.options = listChoices(rules, target.row, target.column);
    if (!this.options.length) return;
    const location = address(target.row, target.column);
    const boolean =
      this.options.length === 2 && this.options.every((value) => typeof value === 'boolean');
    this.checkbox.hidden = !boolean;
    this.select.hidden = boolean;
    this.checkbox.setAttribute('aria-label', `Toggle ${location}`);
    this.select.setAttribute('aria-label', `Choose a value for ${location}`);
    if (boolean) return;
    const placeholder = new Option('Choose value', '');
    placeholder.disabled = true;
    const labels = this.options.map((value) =>
      typeof value === 'boolean' ? String(value).toUpperCase() : String(value),
    );
    const counts = new Map<string, number>();
    for (const label of labels) counts.set(label, (counts.get(label) ?? 0) + 1);
    this.select.replaceChildren(
      placeholder,
      ...labels.map(
        (label, index) =>
          new Option(
            counts.get(label)! > 1 ? `${label} (${typeof this.options[index]})` : label,
            String(index),
          ),
      ),
    );
  }

  update(target?: VisibleCell) {
    if (!target) {
      this.element.hidden = true;
      this.current = undefined;
      return;
    }
    if (
      this.cached?.stamp !== target.stamp ||
      this.cached.sheetId !== target.sheetId ||
      (this.cached.conflict !== undefined && this.cached.conflict !== target.revision)
    )
      this.loadRules(target);
    const rules = this.cached?.rules;
    if (!rules) {
      this.update();
      return;
    }
    const previous = this.current;
    if (
      !previous ||
      previous.stamp !== target.stamp ||
      previous.sheetId !== target.sheetId ||
      previous.row !== target.row ||
      previous.column !== target.column
    )
      this.buildControl(target, rules);
    this.current = target;
    this.element.hidden = !this.options.length;
    if (!this.options.length) return;
    this.element.style.left = `${target.x}px`;
    this.element.style.top = `${target.y}px`;
    this.syncValue(target.value);
  }
}
