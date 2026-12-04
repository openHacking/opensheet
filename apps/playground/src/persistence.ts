import type { OpenSheet, PersistenceState } from 'opensheet';
import { $ } from './dom.js';
import type { PlaygroundState } from './state.js';

export function requiresWorkbookReopen(state: PersistenceState) {
  return state.state === 'failed' && !state.acknowledgeable;
}

export function storageCapacityMessage(error: unknown, operation: 'import' | 'restore') {
  const code = (error as { code?: unknown } | null)?.code;
  if (code === 'STORAGE_BUDGET')
    return `This ${operation} exceeds the OpenSheet storage limit. Try a smaller workbook.`;
  if (
    code === 'QuotaExceededError' ||
    (error instanceof DOMException && error.name === 'QuotaExceededError')
  )
    return `There is not enough browser storage for this ${operation}. Free up space or try a smaller workbook.`;
}

export function showPersistence(
  state: PersistenceState,
  playground: PlaygroundState,
  hasDraft = false,
  canRequestWriteLock = false,
) {
  const label = $('save-state');
  const reason =
    state.error?.code === 'STORAGE_BUDGET' || state.error?.code === 'QuotaExceededError'
      ? ' · Storage full'
      : '';
  label.textContent =
    state.error?.code === 'SYNC_UNAVAILABLE'
      ? 'Sync unavailable'
      : state.state === 'saving'
        ? 'Saving…'
        : state.state === 'failed'
          ? `Save unconfirmed${reason}`
          : hasDraft
            ? 'Editing…'
            : state.state === 'read-only'
              ? 'Read-only'
              : playground.importedWorkbook
                ? 'Imported locally · Saved'
                : 'Saved locally';
  label.title = state.error?.message ?? '';
  $<HTMLButtonElement>('save-dismiss').hidden = !state.acknowledgeable;
  $<HTMLButtonElement>('reopen-workbook').hidden = !requiresWorkbookReopen(state);
  $<HTMLButtonElement>('take-write-lock').hidden = !canRequestWriteLock;
}

export function refreshPersistence(app: OpenSheet, playground: PlaygroundState) {
  showPersistence(
    app.getWorkbook().persistenceState,
    playground,
    app.hasDraft,
    app.getWorkbook().canRequestWriteLock,
  );
}
