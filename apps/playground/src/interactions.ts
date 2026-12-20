import {
  address,
  rangeAddress,
  type OpenSheet,
  type Rect,
  type Selection,
  type Workbook,
} from 'opensheet';
import { showReplaceDialog } from './replace-dialog.js';
import { createBindings } from './bindings.js';
import { $ } from './dom.js';
import type { Feedback } from './feedback.js';
import type { PlaygroundState } from './state.js';
import { showTableView } from './table-view.js';

function sameSelection(current: Selection | null, expected: Selection) {
  return (
    current !== null &&
    current.sheetId === expected.sheetId &&
    current.startRow === expected.startRow &&
    current.endRow === expected.endRow &&
    current.startColumn === expected.startColumn &&
    current.endColumn === expected.endColumn
  );
}

function isFindShortcut(event: KeyboardEvent) {
  return (
    !event.defaultPrevented &&
    !event.isComposing &&
    event.keyCode !== 229 &&
    !event.altKey &&
    !event.getModifierState('AltGraph') &&
    !event.shiftKey &&
    event.ctrlKey !== event.metaKey &&
    event.key.toLowerCase() === 'f'
  );
}

async function findAcrossSheets(
  book: Workbook,
  query: string,
  options: NonNullable<Parameters<Workbook['search']>[3]>,
  cursor?: { sheetId: string; position: number },
) {
  const sheets = book.getSheets().filter((sheet) => !book.sheetData(sheet.id).hidden);
  const reverse = options.direction === 'previous';
  if (reverse) sheets.reverse();
  const start = cursor ? sheets.findIndex((sheet) => sheet.id === cursor.sheetId) : -1;
  const ordered = start > 0 ? [...sheets.slice(start), ...sheets.slice(0, start)] : sheets;
  let count = 0;
  let next: { sheetId: string; row: number; column: number } | undefined;
  let wrapped: typeof next;
  for (const sheet of ordered) {
    if (options.signal?.aborted) return;
    const after = cursor?.sheetId === sheet.id ? cursor.position : -1;
    const result = await book.search(sheet.id, query, after, options);
    if (options.signal?.aborted) return;
    count += result.count;
    if (!result.match) continue;
    const match = { ...result.match, sheetId: sheet.id };
    const position = match.row * sheet.columnCount + match.column;
    // A wrap on the current sheet comes after all the other sheets.
    if (after >= 0 && (reverse ? position >= after : position <= after)) wrapped = match;
    else next ??= match;
  }
  return { count, match: next ?? wrapped };
}

export function createInteractions(
  app: OpenSheet,
  state: PlaygroundState,
  { notice, modal, textModal }: Pick<Feedback, 'notice' | 'modal' | 'textModal'>,
) {
  const bindings = createBindings();
  bindings.on($<HTMLInputElement>('read-only'), 'change', (e) =>
    app.setMode((e.target as HTMLInputElement).checked ? 'read' : 'edit'),
  );
  bindings.on($<HTMLSelectElement>('zoom'), 'change', (e) =>
    app.getGrid()?.setZoom(Number((e.target as HTMLSelectElement).value)),
  );
  let searchEpoch = 0;
  let activeSearch: AbortController | undefined;
  let searchOrigin: Selection | null = null;
  let searchScope:
    | {
        book: ReturnType<OpenSheet['getWorkbook']>;
        revision: number;
        sheetId: string;
        range: Rect;
      }
    | undefined;
  let previousSearch:
    | {
        book: ReturnType<OpenSheet['getWorkbook']>;
        revision: number;
        query: string;
        selection: Selection;
      }
    | undefined;
  const findInput = $<HTMLInputElement>('find');
  let composingSearch = false;
  const matching = {
    caseSensitive: false,
    wholeCell: false,
    includeHidden: false,
    formulasOnly: false,
    allSheets: false,
  };
  const scopeButton = $<HTMLButtonElement>('find-scope');
  const replaceButton = $<HTMLButtonElement>('replace-text');
  const filterButton = $<HTMLButtonElement>('filter-search');
  const searchRegion = findInput.parentElement!;
  const pendingMessage = 'Searching… Press Escape to cancel.';
  let searchTimer: ReturnType<typeof setTimeout> | undefined;
  let dismissPendingSearchNotice: (() => void) | undefined;
  let dismissSearchResult: (() => void) | undefined;
  const clearSearch = () => {
    clearTimeout(searchTimer);
    searchTimer = undefined;
    searchRegion.removeAttribute('aria-busy');
    dismissPendingSearchNotice?.();
    dismissPendingSearchNotice = undefined;
    activeSearch = undefined;
    searchOrigin = null;
  };
  const cancelStaleSearch = () => {
    if (!activeSearch) return;
    searchEpoch++;
    activeSearch.abort();
    clearSearch();
  };
  const clearSearchResult = () => {
    previousSearch = undefined;
    dismissSearchResult?.();
    dismissSearchResult = undefined;
  };
  const setSearchScope = (scope?: typeof searchScope) => {
    if (scope === searchScope) return;
    cancelStaleSearch();
    clearSearchResult();
    searchScope = scope;
    scopeButton.setAttribute('aria-pressed', String(!!scope));
    const label = scope ? rangeAddress(scope.range) : 'Selection';
    scopeButton.textContent = label;
    scopeButton.title = scope ? `Find within ${label}` : 'Find within selection';
  };
  const scopeIsCurrent = (book: Workbook, sheetId: string) =>
    searchScope?.book === book &&
    searchScope.revision === book.revision &&
    searchScope.sheetId === sheetId;
  const stopSelection = app.selection.onChange((selection) => {
    if (searchOrigin && !sameSelection(selection, searchOrigin)) cancelStaleSearch();
    if (previousSearch && !sameSelection(selection, previousSearch.selection))
      previousSearch = undefined;
    if (
      searchScope &&
      (selection.sheetId !== searchScope.sheetId || app.getWorkbook() !== searchScope.book)
    )
      setSearchScope();
  });
  const resetSearchContext = () => {
    if (searchScope) setSearchScope();
    else {
      cancelStaleSearch();
      clearSearchResult();
    }
  };
  const stopCommit = app.on('workbook:committed', resetSearchContext);
  let attachedGrid = app.getGrid();
  const stopPersistence = app.on('workbook:persistence', () => {
    const grid = app.getGrid();
    if (grid === attachedGrid) return;
    attachedGrid = grid;
    resetSearchContext();
  });
  async function find(direction: 'next' | 'previous') {
    const query = findInput.value;
    cancelStaleSearch();
    dismissSearchResult?.();
    dismissSearchResult = undefined;
    if (!query) return;
    const controller = new AbortController();
    let request = searchEpoch;
    let current = () => request === searchEpoch;
    try {
      const selection = app.selection.get();
      if (!selection) return;
      const book = app.getWorkbook();
      const grid = app.getGrid();
      const revision = book.revision;
      if (searchScope && !scopeIsCurrent(book, selection.sheetId)) setSearchScope();
      request = ++searchEpoch;
      activeSearch = controller;
      searchOrigin = selection;
      searchRegion.setAttribute('aria-busy', 'true');
      searchTimer = setTimeout(() => {
        if (activeSearch === controller) dismissPendingSearchNotice = notice(pendingMessage);
      }, 150);
      const continuation =
        previousSearch &&
        previousSearch.book === book &&
        previousSearch.revision === revision &&
        previousSearch.query === query &&
        sameSelection(selection, previousSearch.selection);
      current = () => {
        try {
          const now = app.selection.get();
          return (
            request === searchEpoch &&
            app.getWorkbook() === book &&
            app.getGrid() === grid &&
            book.revision === revision &&
            $<HTMLInputElement>('find').value === query &&
            sameSelection(now, selection)
          );
        } catch {
          return false;
        }
      };
      const options = {
        signal: controller.signal,
        direction,
        range: searchScope?.range,
        caseSensitive: matching.caseSensitive,
        wholeCell: matching.wholeCell,
        visibleOnly: !matching.includeHidden,
        formulasOnly: matching.formulasOnly,
      };
      const position = continuation ? state.foundIndex : -1;
      const result:
        | { count: number; match?: { sheetId?: string; row: number; column: number } }
        | undefined = matching.allSheets
        ? await findAcrossSheets(
            book,
            query,
            options,
            continuation ? { sheetId: selection.sheetId, position } : undefined,
          )
        : await book.search(selection.sheetId, query, position, options);
      if (!result || !current()) return;
      if (!result.match) {
        previousSearch = undefined;
        dismissSearchResult = notice('No matching cells');
        return;
      }
      const { sheetId = selection.sheetId, row, column } = result.match;
      const cursor = row * book.sheetData(sheetId).columnOrder.length + column;
      clearSearch();
      app.selection.set({
        sheetId,
        startRow: row,
        endRow: row + 1,
        startColumn: column,
        endColumn: column + 1,
      });
      const selected = app.selection.get();
      if (
        request === searchEpoch &&
        app.getGrid() === grid &&
        app.getWorkbook() === book &&
        book.revision === revision &&
        selected?.sheetId === sheetId &&
        selected.startRow === row &&
        selected.startColumn === column
      ) {
        state.foundIndex = cursor;
        previousSearch = { book, revision, query, selection: selected };
        dismissSearchResult = notice(`${result.count} matching cells`);
      }
    } catch (error) {
      if (current()) dismissSearchResult = notice(String(error));
    } finally {
      if (activeSearch === controller) clearSearch();
    }
  }
  const startFromButton = (direction: 'next' | 'previous') => {
    findInput.focus({ preventScroll: true });
    void find(direction);
  };
  const focusFind = (event: KeyboardEvent) => {
    event.preventDefault();
    findInput.focus();
    findInput.select();
  };
  bindings.on($('spreadsheet'), 'keydown', (event) => {
    if (event.target === app.getGrid()?.element && isFindShortcut(event)) focusFind(event);
  });
  bindings.on($('find-next'), 'click', () => startFromButton('next'));
  bindings.on($('find-previous'), 'click', () => startFromButton('previous'));
  for (const [id, option] of [
    ['find-match-case', 'caseSensitive'],
    ['find-whole-cell', 'wholeCell'],
    ['find-include-hidden', 'includeHidden'],
    ['find-formulas', 'formulasOnly'],
    ['find-workbook', 'allSheets'],
  ] as const) {
    const button = $<HTMLButtonElement>(id);
    bindings.on(button, 'click', () => {
      matching[option] = !matching[option];
      button.setAttribute('aria-pressed', String(matching[option]));
      if (option === 'formulasOnly' || option === 'allSheets') {
        if (matching.allSheets) setSearchScope();
        scopeButton.disabled = matching.allSheets;
        findInput.placeholder = matching.allSheets
          ? 'Find in workbook…'
          : matching.formulasOnly
            ? 'Find in formulas…'
            : 'Find in this sheet…';
        replaceButton.disabled = matching.formulasOnly;
        filterButton.disabled = matching.formulasOnly || matching.allSheets;
      }
      if (!activeSearch) searchEpoch++;
      cancelStaleSearch();
      clearSearchResult();
      state.foundIndex = -1;
    });
  }
  bindings.on(scopeButton, 'click', () => {
    if (searchScope) setSearchScope();
    else {
      const selection = app.selection.get();
      if (selection) {
        const book = app.getWorkbook();
        const { sheetId, ...range } = selection;
        setSearchScope({ sheetId, range, book, revision: book.revision });
      }
    }
  });
  bindings.on(findInput, 'compositionstart', () => {
    composingSearch = true;
    cancelStaleSearch();
  });
  bindings.on(findInput, 'compositionend', () => {
    composingSearch = false;
  });
  bindings.on(findInput, 'blur', () => {
    composingSearch = false;
  });
  bindings.on(findInput, 'keydown', (e) => {
    if (e.defaultPrevented || composingSearch || e.isComposing || e.keyCode === 229) return;
    if (isFindShortcut(e)) {
      focusFind(e);
      return;
    }
    if (e.altKey || e.ctrlKey || e.metaKey || e.getModifierState('AltGraph')) return;
    if (e.key === 'Escape' && !e.shiftKey) {
      const grid = app.getGrid();
      if (activeSearch) {
        e.preventDefault();
        cancelStaleSearch();
        notice('Search cancelled');
      } else if (grid) {
        e.preventDefault();
        grid.focus();
      }
      return;
    }
    if (e.key !== 'Enter') return;
    e.preventDefault();
    void find(e.shiftKey ? 'previous' : 'next');
  });
  bindings.on(findInput, 'input', () => {
    cancelStaleSearch();
    clearSearchResult();
    state.foundIndex = -1;
  });
  bindings.on(replaceButton, 'click', () => {
    const selection = app.selection.get();
    const grid = app.getGrid();
    if (!selection || !grid) return;
    const book = app.getWorkbook();
    const scope = searchScope;
    if (scope && !scopeIsCurrent(book, selection.sheetId)) {
      setSearchScope();
      notice('Search range changed. Select it again before replacing.');
      return;
    }
    showReplaceDialog(
      book,
      scope ? { sheetId: scope.sheetId, ...scope.range } : selection,
      findInput.value,
      {
        notice,
        modal,
        executeWithValidationReview: app.commands.executeWithValidationReview,
        isCurrent: () => {
          try {
            return app.getWorkbook() === book && app.getGrid() === grid;
          } catch {
            return false;
          }
        },
        watchWorkbook: (listener) => {
          const stopCommit = app.on('workbook:committed', listener);
          const stopPersistence = app.on('workbook:persistence', listener);
          return () => {
            stopCommit();
            stopPersistence();
          };
        },
      },
      {
        withinSelection: !!scope,
        acrossVisibleWorksheets: matching.allSheets,
        wholeCell: matching.wholeCell,
        caseSensitive: findInput.value ? matching.caseSensitive : true,
        visibleOnly: (matching.allSheets || !!findInput.value) && !matching.includeHidden,
      },
    );
  });
  bindings.on(filterButton, 'click', async () => {
    const selection = app.selection.get();
    if (!selection) return;
    try {
      const book = app.getWorkbook();
      if (book.persistenceState.pending) {
        notice('Wait for saving to finish, then retry the filter.');
        return;
      }
      await book.getSheetById(selection.sheetId)!.setFilter({
        column: selection.startColumn,
        query: findInput.value,
      });
    } catch (error) {
      notice(error instanceof Error ? error.message : String(error));
    }
  });
  let stopTableView: (() => void) | undefined;
  bindings.on($('accessible'), 'click', () => {
    const selection = app.selection.get();
    if (!selection) return;
    stopTableView?.();
    try {
      stopTableView = showTableView(app, selection, modal, () => {
        stopTableView = undefined;
      });
    } catch (error) {
      notice(error instanceof Error ? error.message : String(error));
    }
  });
  bindings.on($('help'), 'click', () =>
    textModal(
      'Keyboard shortcuts',
      'Enter / F2     Edit selected cell\nTab / Shift+Tab     Move focus forward / back\nWhile editing, Tab / Shift+Tab     Save and move right / left\nArrow keys     Move selection\nShift + arrows     Extend selection\nShift+F10 / Menu     Open context menu\nCtrl/Cmd + F     Find in sheet\nCtrl/Cmd + C / V     Copy / paste\nCtrl/Cmd + Z     Undo\nCtrl/Cmd + Shift + Z     Redo\nDelete / Backspace     Clear values\nEscape     Cancel editing\n\nPaste values starting with = as formulas. Use an apostrophe to enter literal formula text.\n\n† after a value indicates an imported formula cache that has not been recalculated.',
    ),
  );
  return {
    dispose() {
      stopTableView?.();
      resetSearchContext();
      stopSelection();
      stopCommit();
      stopPersistence();
      bindings.dispose();
    },
  };
}
