import type { Workbook } from '@opensheetjs/core';
import { Plus, type IconNode } from 'lucide';
import { button } from './button.js';
export interface TabActions {
  book(): Workbook;
  activeSheet(): string;
  setSheet(id: string): void;
  run(action: () => unknown): void;
  preserveFormulaFocus(): boolean;
  openMenu(id: string, trigger: HTMLElement, restoreFocus: () => void): void;
  replaceMenuTrigger(previous: HTMLElement, next?: HTMLElement): void;
}
export class SheetTabs {
  readonly element = document.createElement('div');
  private abort = new AbortController();
  private addButton?: HTMLButtonElement;
  private menuButtons = new Map<string, HTMLButtonElement>();
  constructor(private actions: TabActions) {
    this.element.className = 'os-tabs';
    this.element.setAttribute('role', 'tablist');
    this.element.setAttribute('aria-label', 'Sheets');
  }
  private button(label: string, action: () => void, title = label, icon?: IconNode) {
    return button(label, () => this.actions.run(action), title, icon, this.abort.signal);
  }
  private visibleSheets() {
    const book = this.actions.book();
    return book.getSheets().filter((sheet) => !book.sheetData(sheet.id).hidden);
  }
  private activate(id: string) {
    if (id === this.actions.activeSheet()) return;
    this.actions.setSheet(id);
    this.render();
  }
  private move(key: string) {
    const sheets = this.visibleSheets();
    if (!sheets.length) return;
    const index = sheets.findIndex((sheet) => sheet.id === this.actions.activeSheet());
    const last = sheets.length - 1;
    let next = (index + 1) % sheets.length;
    if (key === 'Home') next = 0;
    if (key === 'End') next = last;
    if (key === 'ArrowLeft') next = index > 0 ? index - 1 : last;
    this.activate(sheets[next].id);
  }
  private openMenu(id: string, trigger: HTMLElement) {
    this.actions.openMenu(id, trigger, () => {
      this.element.querySelector<HTMLButtonElement>('[role="tab"][tabindex="0"]')?.focus();
    });
  }
  render() {
    const focused = document.activeElement;
    const restoreTabFocus =
      focused?.getAttribute('role') === 'tab' && this.element.contains(focused);
    const restoreAddFocus = focused === this.addButton;
    const previousMenus = this.menuButtons;
    this.menuButtons = new Map();
    let focusedMenuId: string | undefined;
    this.abort.abort();
    this.abort = new AbortController();
    this.element.replaceChildren();
    const sheets = this.visibleSheets();
    const active = this.actions.activeSheet();
    const entry = sheets.find((sheet) => sheet.id === active) ?? sheets[0];
    let entryButton: HTMLButtonElement | undefined;
    for (const sheet of sheets) {
      const b = this.button(sheet.name, () => this.activate(sheet.id));
      b.setAttribute('role', 'tab');
      b.tabIndex = sheet === entry ? 0 : -1;
      if (sheet === entry) entryButton = b;
      b.addEventListener(
        'pointerdown',
        (event) => {
          if (event.button === 0 && this.actions.preserveFormulaFocus()) event.preventDefault();
        },
        { signal: this.abort.signal },
      );
      b.setAttribute('aria-selected', String(sheet.id === active));
      b.addEventListener(
        'keydown',
        (event) => {
          if (
            event.defaultPrevented ||
            event.isComposing ||
            event.keyCode === 229 ||
            event.altKey ||
            event.ctrlKey ||
            event.metaKey ||
            event.shiftKey ||
            !['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)
          )
            return;
          event.preventDefault();
          this.actions.run(() => this.move(event.key));
        },
        { signal: this.abort.signal },
      );
      const menu = this.button(
        '▾',
        () => this.openMenu(sheet.id, menu),
        `Options for ${sheet.name}`,
      );
      menu.setAttribute('aria-haspopup', 'menu');
      menu.setAttribute('aria-expanded', 'false');
      menu.tabIndex = sheet === entry ? 0 : -1;
      this.menuButtons.set(sheet.id, menu);
      b.addEventListener(
        'contextmenu',
        (event) => {
          if (this.actions.preserveFormulaFocus()) return;
          event.preventDefault();
          this.openMenu(sheet.id, menu);
        },
        { signal: this.abort.signal },
      );
      const group = document.createElement('div');
      group.setAttribute('role', 'presentation');
      group.className = 'os-tab-group';
      group.append(b, menu);
      this.element.append(group);
    }
    const add = this.button(
      '',
      async () => {
        const names = new Set(
          this.actions
            .book()
            .getSheets()
            .map((s) => s.name),
        );
        let i = 1;
        while (names.has(`Sheet${i}`)) i++;
        const sh = await this.actions.book().addSheet(`Sheet${i}`);
        this.actions.setSheet(sh.id);
        this.render();
      },
      'Add sheet',
      Plus,
    );
    add.tabIndex = 0;
    this.addButton = add;
    this.element.append(add);
    for (const [id, previous] of previousMenus) {
      if (focused === previous) focusedMenuId = id;
      if (previous.getAttribute('aria-expanded') === 'true')
        this.actions.replaceMenuTrigger(previous, this.menuButtons.get(id));
    }
    if (restoreTabFocus) entryButton?.focus();
    if (restoreAddFocus) add.focus();
    if (focusedMenuId !== undefined) (this.menuButtons.get(focusedMenuId) ?? entryButton)?.focus();
  }
  dispose() {
    this.abort.abort();
  }
}
