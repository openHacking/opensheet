import type { Workbook } from '@opensheetjs/core';
import { List, Plus, type IconNode } from 'lucide';
import { button } from './button.js';
export interface TabActions {
  book(): Workbook;
  activeSheet(): string;
  setSheet(id: string): void;
  run(action: () => unknown): void;
  preserveDraftFocus(): boolean;
  preserveFormulaFocus(): boolean;
  openMenu(id: string, trigger: HTMLElement, restoreFocus: () => void): void;
  openSwitcher(
    trigger: HTMLElement,
    activate: (id: string) => void,
    restoreFocus: () => void,
  ): void;
  replaceMenuTrigger(previous: HTMLElement, next?: HTMLElement): void;
}
export class SheetTabs {
  readonly element = document.createElement('div');
  private strip = document.createElement('div');
  private switcher: HTMLButtonElement;
  private lifetime = new AbortController();
  private abort = new AbortController();
  private previousSheet?: string;
  private previousTabs?: string;
  private addButton?: HTMLButtonElement;
  private menuButtons = new Map<string, HTMLButtonElement>();
  constructor(private actions: TabActions) {
    this.element.className = 'os-sheet-navigation';
    this.strip.className = 'os-tabs';
    // Firefox otherwise makes an overflowing strip a separate keyboard stop.
    this.strip.tabIndex = -1;
    this.strip.setAttribute('role', 'tablist');
    this.strip.setAttribute('aria-label', 'Sheets');
    this.switcher = button(
      '',
      () =>
        this.actions.openSwitcher(
          this.switcher,
          (id) => this.activate(id),
          () => this.focusTab(),
        ),
      'Switch sheet',
      List,
      this.lifetime.signal,
    );
    this.switcher.className = 'os-sheet-switcher';
    this.switcher.hidden = true;
    this.switcher.tabIndex = 0;
    this.switcher.setAttribute('aria-haspopup', 'menu');
    this.switcher.setAttribute('aria-expanded', 'false');
    this.switcher.addEventListener(
      'pointerdown',
      (event) => {
        if (event.button === 0 && this.actions.preserveDraftFocus()) event.preventDefault();
      },
      { signal: this.lifetime.signal },
    );
    this.element.append(this.switcher, this.strip);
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
    this.actions.openMenu(id, trigger, () => this.focusTab());
  }
  private focusTab() {
    this.strip.querySelector<HTMLButtonElement>('[role="tab"][tabindex="0"]')?.focus();
  }
  private reveal(group: HTMLElement) {
    const left = group.offsetLeft;
    const right = left + group.offsetWidth;
    const { scrollLeft, clientWidth } = this.strip;
    if (left < scrollLeft || group.offsetWidth > clientWidth) this.strip.scrollLeft = left;
    else if (right > scrollLeft + clientWidth) this.strip.scrollLeft = right - clientWidth;
  }
  render() {
    const focused = document.activeElement;
    const restoreTabFocus = focused?.getAttribute('role') === 'tab' && this.strip.contains(focused);
    const restoreAddFocus = focused === this.addButton;
    const previousMenus = this.menuButtons;
    this.menuButtons = new Map();
    let focusedMenuId: string | undefined;
    this.abort.abort();
    this.abort = new AbortController();
    this.strip.replaceChildren();
    const sheets = this.visibleSheets();
    const active = this.actions.activeSheet();
    const entry = sheets.find((sheet) => sheet.id === active) ?? sheets[0];
    const tabList = JSON.stringify(sheets.map(({ id, name }) => [id, name]));
    const changed = this.previousSheet !== active || this.previousTabs !== tabList;
    this.previousSheet = active;
    this.previousTabs = tabList;
    let entryButton: HTMLButtonElement | undefined;
    let entryGroup: HTMLElement | undefined;
    for (const sheet of sheets) {
      const b = this.button(sheet.name, () => this.activate(sheet.id));
      b.setAttribute('role', 'tab');
      const tabColor = sheet.getTabColor();
      if (tabColor) b.style.boxShadow = `inset 0 -3px ${tabColor}`;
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
      this.strip.append(group);
      if (sheet === entry) entryGroup = group;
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
    this.strip.append(add);
    this.switcher.hidden = sheets.length < 2;
    if (changed && entryGroup) this.reveal(entryGroup);
    if (changed && this.switcher.getAttribute('aria-expanded') === 'true')
      this.actions.replaceMenuTrigger(this.switcher);
    if (this.switcher.hidden && focused === this.switcher) entryButton?.focus();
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
    this.lifetime.abort();
  }
}
