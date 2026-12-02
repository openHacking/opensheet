import { openWorkbook, OpenSheetError, Workbook, type OpenSheet } from 'opensheet';
import { reclaimAbandonedBackupCandidates, withBackupCandidate } from './backup-candidates.js';
import { createBindings } from './bindings.js';
import { sample } from './budget.js';
import { $ } from './dom.js';
import { createScene, scenes, type SceneId } from './scenes.js';
import type { PlaygroundState } from './state.js';
import { refreshPersistence } from './persistence.js';
import {
  compareSceneReference,
  CorruptSceneReferenceError,
  corruptSceneReference,
  forgetBackupCandidate,
  initializeSceneReference,
  readSceneReference,
  sameSceneReference,
  type SceneReference,
} from './scene-references.js';

function sceneReferenceFailure(error: unknown) {
  if (error instanceof DOMException) {
    if (error.name === 'SecurityError')
      return new OpenSheetError(
        'STORAGE_UNAVAILABLE',
        'Enable site storage in your browser to access the saved scene.',
        error,
      );
    if (error.name === 'QuotaExceededError')
      return new Error(
        'There is not enough browser storage for the saved scene reference. Free up space and try again.',
        { cause: error },
      );
  }
  return error;
}

function readLegacySceneReference(scene: SceneId) {
  return localStorage.getItem(`opensheet.scene.${scene}`);
}

async function readStoredSceneReference(scene: SceneId) {
  try {
    if (typeof globalThis.indexedDB?.open !== 'function')
      throw new OpenSheetError(
        'STORAGE_UNAVAILABLE',
        'IndexedDB is required to access the saved scene.',
      );
    return await readSceneReference(scene);
  } catch (error) {
    throw sceneReferenceFailure(error);
  }
}

async function loadSceneReference(scene: SceneId) {
  const reference = await readStoredSceneReference(scene);
  if (reference) return reference;
  try {
    return await initializeSceneReference(scene, () => readLegacySceneReference(scene));
  } catch (error) {
    throw sceneReferenceFailure(error);
  }
}

async function readRecoveryReference(scene: SceneId) {
  try {
    const record = await readStoredSceneReference(scene);
    return { record, value: record ? record.value : readLegacySceneReference(scene) };
  } catch (error) {
    if (error instanceof CorruptSceneReferenceError)
      return { record: corruptSceneReference, value: null } as const;
    throw sceneReferenceFailure(error);
  }
}

async function publishSceneReference(
  scene: SceneId,
  expected: SceneReference | null | typeof corruptSceneReference,
  candidateId: string,
  beforeWrite: () => undefined,
  options: { signal?: AbortSignal; publishBackupCandidate?: boolean } = {},
) {
  try {
    return await compareSceneReference(scene, expected, candidateId, { ...options, beforeWrite });
  } catch (error) {
    throw sceneReferenceFailure(error);
  }
}

export class RetainedBackupError extends Error {
  constructor(
    readonly workbookId: string,
    message: string,
    cause: unknown,
  ) {
    super(message, { cause });
    this.name = 'RetainedBackupError';
  }
}
export const topLevelRestoreMessage = 'Open the workbook directly to restore a backup.';

export function createRouting(
  app: OpenSheet,
  state: PlaygroundState,
  cancelImport: () => void,
  refresh: () => void,
  showPanel: (panel: 'code' | 'insights') => void,
  startPerformance: () => Promise<void>,
  resetPerformance: () => Promise<void>,
  performanceBusy: () => boolean,
  leavePerformance: () => Promise<void>,
  notice: (message: string) => void,
) {
  const bindings = createBindings();
  const crossOriginFrame = (() => {
    try {
      return window.top?.location.origin !== location.origin;
    } catch {
      return true;
    }
  })();
  const openedSceneReferences = new Map<SceneId, string>();
  type RecoveryReference = Awaited<ReturnType<typeof readRecoveryReference>>;
  function requiresTopLevelRestore(scene: SceneId, reference: RecoveryReference) {
    return (
      crossOriginFrame &&
      (reference.record === corruptSceneReference ||
        (reference.value !== null && openedSceneReferences.get(scene) !== reference.value))
    );
  }
  function checkRestoreAccess(scene: SceneId, reference: RecoveryReference) {
    if (requiresTopLevelRestore(scene, reference)) throw new Error(topLevelRestoreMessage);
  }
  function checkRecoveryReference(scene: SceneId, reference: RecoveryReference, conflict: string) {
    checkRestoreAccess(scene, reference);
    if (!reference.record && readLegacySceneReference(scene) !== reference.value)
      throw new Error(conflict);
  }
  function currentWorkbook() {
    try {
      return app.getWorkbook();
    } catch (error) {
      if ((error as { code?: string }).code === 'INVALID_ARGUMENT') return undefined;
      throw error;
    }
  }
  function checkCurrentWorkbook(
    previous: Workbook | undefined,
    revision: number | undefined,
    message: string,
  ): undefined {
    if (
      currentWorkbook() !== previous ||
      previous?.revision !== revision ||
      previous?.persistenceState.pending ||
      app.hasDraft
    )
      throw new Error(message);
  }
  function disposeCandidate(candidate: Workbook) {
    try {
      candidate.dispose();
    } catch {
      // Cleanup must not replace the original failure or the retained-workbook notice.
    }
  }
  async function closeCandidate(candidate: Workbook) {
    try {
      await candidate.close();
    } catch {
      disposeCandidate(candidate);
    }
  }
  async function discardCandidate(candidate: Workbook): Promise<boolean> {
    try {
      await candidate.deleteStorage();
      return true;
    } catch {
      // Deletion may have failed; release the local owner without masking the cause.
      disposeCandidate(candidate);
      return false;
    }
  }
  function cleanupFailure(error: unknown, candidate: Workbook): Error {
    const message = error instanceof Error ? error.message : String(error);
    const wrapped = new Error(
      `${message}. Temporary workbook ${candidate.id} may remain in local storage because cleanup failed.`,
      { cause: error },
    );
    if (error instanceof Error) wrapped.name = error.name;
    return wrapped;
  }
  function showPage(page: 'spreadsheet' | 'api' | 'plugins', focus = false) {
    for (const id of ['spreadsheet', 'api', 'plugins'] as const) {
      $(id === 'spreadsheet' ? 'spreadsheet-page' : `${id}-page`).hidden = id !== page;
      const button = $(id === 'spreadsheet' ? 'nav-sheet' : `nav-${id}`);
      button.classList.toggle('active', id === page);
      if (id === page) button.setAttribute('aria-current', 'page');
      else button.removeAttribute('aria-current');
    }
    const title =
      page === 'api' ? 'API quick start' : page === 'plugins' ? 'Plugin example' : 'Playground';
    $('page-name').textContent = title;
    document.title = `${page === 'spreadsheet' ? scenes[state.currentScene].title : title} · OpenSheet`;
    if (focus) {
      if (page === 'spreadsheet')
        document.querySelector<HTMLElement>('#spreadsheet .os-grid')?.focus();
      else $(`${page}-title`).focus();
    }
  }
  bindings.on($('nav-api'), 'click', () => {
    location.hash = 'api';
  });
  bindings.on($('nav-plugins'), 'click', () => {
    location.hash = 'plugins';
  });
  bindings.on($('nav-sheet'), 'click', () => {
    location.hash = state.currentScene;
  });
  for (const id of ['api-back', 'plugins-back'])
    bindings.on($(id), 'click', () => {
      location.hash = state.currentScene;
    });
  async function loadScene(id: SceneId, retryOnCreationConflict = true) {
    $<HTMLSelectElement>('scene-select').disabled = true;
    cancelImport();
    if (state.currentScene === 'performance' && id !== 'performance') await leavePerformance();
    state.currentScene = id;
    if (id === 'performance') await startPerformance();
    else {
      const previous = currentWorkbook();
      if (app.hasDraft || previous?.persistenceState.pending)
        throw new Error('Finish or cancel editing before changing scenes');
      const revision = previous?.revision;
      const reference = await loadSceneReference(id);
      const saved = reference.value;
      if (saved) {
        // A frame can see the saved reference while its workbook database is partitioned.
        if (crossOriginFrame && previous?.id !== saved) openedSceneReferences.delete(id);
        const candidate = previous && previous.id === saved ? previous : await openWorkbook(saved);
        try {
          const latest = await loadSceneReference(id);
          checkCurrentWorkbook(
            previous,
            revision,
            'Workbook changed while opening the saved scene; try again',
          );
          if (!sameSceneReference(latest, reference))
            throw new Error('Saved scene changed while opening; try again');
          if (crossOriginFrame) openedSceneReferences.set(id, saved);
          if (candidate === previous) await app.ready();
          else await app.attachWorkbook(candidate);
        } catch (error) {
          let attached = false;
          try {
            attached = currentWorkbook() === candidate;
          } catch {
            // The editor may already have been disposed.
          }
          if (candidate !== previous && !attached) {
            try {
              await candidate.close();
            } catch {
              try {
                candidate.dispose();
              } catch {
                // Preserve the original failure.
              }
            }
          }
          throw error;
        }
      } else {
        let candidate: Workbook | undefined;
        let published = false;
        try {
          const snapshot = id === 'budget' ? await sample() : await createScene(id);
          candidate = new Workbook({ ...snapshot, workbookId: `wb-${crypto.randomUUID()}` });
          await candidate.ready();
          const check = () =>
            checkCurrentWorkbook(
              previous,
              revision,
              'Workbook changed during scene creation; try again',
            );
          const result = await publishSceneReference(id, reference, candidate.id, check);
          if (!result.updated) {
            const conflict = new Error('Saved scene changed during creation; try again');
            if (previous || !retryOnCreationConflict || !result.current?.value) throw conflict;
            const discarded = candidate;
            candidate = undefined;
            if (!(await discardCandidate(discarded))) throw cleanupFailure(conflict, discarded);
            return loadScene(id, false);
          }
          published = true;
          if (crossOriginFrame) openedSceneReferences.set(id, candidate.id);
          check();
          await app.attachWorkbook(candidate);
        } catch (error) {
          if (candidate && !published) {
            if (!(await discardCandidate(candidate))) throw cleanupFailure(error, candidate);
          } else if (candidate && published) {
            try {
              if (currentWorkbook() !== candidate) await closeCandidate(candidate);
            } catch {
              disposeCandidate(candidate);
            }
            const message = error instanceof Error ? error.message : String(error);
            throw new Error(
              `${message}. Scene workbook ${candidate.id} was retained; reload to open the saved scene.`,
              { cause: error },
            );
          }
          throw error;
        }
      }
    }
    completeScene(id);
  }
  function completeScene(id: SceneId) {
    state.dirty = false;
    state.importedWorkbook = false;
    state.foundIndex = -1;
    $<HTMLInputElement>('read-only').checked = false;
    app.setMode('edit');
    $<HTMLInputElement>('document-name').value =
      id === 'budget' ? 'Launch budget' : scenes[id].title;
    refreshPersistence(app, state);
    $('scene-title').textContent = scenes[id].title;
    $('scene-label').textContent = scenes[id].label;
    $('scene-description').textContent = scenes[id].description;
    const page = location.hash.slice(1);
    document.title = `${page === 'api' ? 'API quick start' : page === 'plugins' ? 'Plugin example' : scenes[id].title} · OpenSheet`;
    $<HTMLSelectElement>('scene-select').value = id;
    showPanel(id === 'code' ? 'code' : 'insights');
    refresh();
    $<HTMLSelectElement>('scene-select').disabled = false;
  }
  bindings.on($<HTMLSelectElement>('scene-select'), 'change', (event) => {
    const next = (event.target as HTMLSelectElement).value as SceneId;
    if (next === state.currentScene) return;
    location.hash = next;
  });
  bindings.on($('reset-demo'), 'click', async () => {
    if (routeBusy) return;
    if (app.hasDraft) {
      notice('Finish or cancel editing before resetting the demo');
      return;
    }
    if (app.getWorkbook().persistenceState.pending) {
      notice('Wait for saving to finish');
      return;
    }
    if (state.dirty && !confirm('Reset this demo? Download JSON first to keep your changes.'))
      return;
    routeBusy = true;
    const scene = state.currentScene;
    const button = $<HTMLButtonElement>('reset-demo');
    button.disabled = true;
    let candidate: Workbook | undefined;
    let published = false;
    let performanceResetStarted = false;
    try {
      if (scene === 'performance') {
        performanceResetStarted = true;
        await resetPerformance();
        completeScene(scene);
      } else {
        const previous = app.getWorkbook();
        const revision = previous.revision;
        const reference = await loadSceneReference(scene);
        const snapshot = scene === 'budget' ? await sample() : await createScene(scene);
        candidate = new Workbook({ ...snapshot, workbookId: `wb-${crypto.randomUUID()}` });
        await candidate.ready();
        const check = () =>
          checkCurrentWorkbook(previous, revision, 'Workbook changed during reset; try again');
        const result = await publishSceneReference(scene, reference, candidate.id, check);
        if (!result.updated) throw new Error('Saved scene changed during reset; try again');
        published = true;
        if (crossOriginFrame) openedSceneReferences.set(scene, candidate.id);
        check();
        await app.attachWorkbook(candidate);
        completeScene(scene);
      }
    } catch (error) {
      let failure = error;
      if (candidate && !published) {
        if (!(await discardCandidate(candidate))) failure = cleanupFailure(error, candidate);
      } else if (candidate && published) {
        try {
          if (app.getWorkbook() !== candidate) await closeCandidate(candidate);
        } catch {
          disposeCandidate(candidate);
        }
      }
      $<HTMLSelectElement>('scene-select').disabled = false;
      const message = failure instanceof Error ? failure.message : String(failure);
      notice(
        published
          ? `${message}. Reset workbook ${candidate?.id} was retained; reload to open the saved scene.`
          : performanceResetStarted && (error as { code?: string })?.code !== 'READ_ONLY'
            ? `${message}. Reset may have completed; reopen the performance scene to check.`
            : message,
      );
    } finally {
      routeBusy = false;
      button.disabled = false;
    }
  });
  function requestedScene(): SceneId {
    const id = location.hash.slice(1);
    return Object.hasOwn(scenes, id) ? (id as SceneId) : 'budget';
  }
  let routeBusy = false;
  window.addEventListener(
    'hashchange',
    async () => {
      const page = location.hash.slice(1);
      if (page === 'api' || page === 'plugins') {
        showPage(page, true);
        return;
      }
      const next = requestedScene();
      if (routeBusy) {
        if (next !== state.currentScene) {
          history.replaceState(null, '', `#${state.currentScene}`);
          notice('Wait for the current scene operation to finish');
        }
        $<HTMLSelectElement>('scene-select').value = state.currentScene;
        showPage('spreadsheet', true);
        return;
      }
      if (next === state.currentScene) {
        $<HTMLSelectElement>('scene-select').value = state.currentScene;
        showPage('spreadsheet', true);
        return;
      }
      if (
        app.getWorkbook().persistenceState.pending &&
        !(state.currentScene === 'performance' && performanceBusy())
      ) {
        history.replaceState(null, '', `#${state.currentScene}`);
        $<HTMLSelectElement>('scene-select').value = state.currentScene;
        notice('Wait for saving to finish');
        return;
      }
      if (state.dirty && !confirm('Switch demos? Download JSON first to keep your changes.')) {
        history.replaceState(null, '', `#${state.currentScene}`);
        $<HTMLSelectElement>('scene-select').value = state.currentScene;
        return;
      }
      routeBusy = true;
      const previous = state.currentScene;
      try {
        await loadScene(next);
        const page = location.hash.slice(1);
        if (page === 'api' || page === 'plugins') showPage(page);
        else showPage('spreadsheet', true);
      } catch (error) {
        state.currentScene = previous;
        const page = location.hash.slice(1);
        if (page !== 'api' && page !== 'plugins') history.replaceState(null, '', `#${previous}`);
        $<HTMLSelectElement>('scene-select').value = previous;
        $<HTMLSelectElement>('scene-select').disabled = false;
        notice(error instanceof Error ? error.message : String(error));
      } finally {
        routeBusy = false;
      }
    },
    { signal: bindings.signal },
  );
  return {
    requiresTopLevelRestore: async () => {
      if (!crossOriginFrame) return false;
      const scene = requestedScene();
      try {
        const reference = await readRecoveryReference(scene);
        return requiresTopLevelRestore(scene, reference);
      } catch {
        // A frame with no access to the reference cannot safely replace it.
        return true;
      }
    },
    restoreBackup: async (file: File, signal: AbortSignal, onPublished: () => void) => {
      if (!/\.(opensheet|json)$/i.test(file.name))
        throw new Error('Choose a native or JSON backup');
      const scene = requestedScene();
      if (scene === 'performance') throw new Error('Open Budget Simulator to restore a backup');
      signal.throwIfAborted();
      const previous = currentWorkbook();
      if (app.hasDraft || previous?.persistenceState.pending)
        throw new Error('Finish or cancel editing before restoring a backup');
      const revision = previous?.revision;
      const reference = await readRecoveryReference(scene);
      signal.throwIfAborted();
      checkRestoreAccess(scene, reference);
      await withBackupCandidate(signal, async (candidate) => {
        let attached = false;
        let referenceWritten = false;
        try {
          signal.throwIfAborted();
          if (/\.json$/i.test(file.name)) await candidate.importJSON(file, { signal });
          else await candidate.importBinary(file, { signal });
          signal.throwIfAborted();
          const conflict = 'Workbook or saved scene changed during backup restore; try again';
          const check = (): undefined => {
            checkCurrentWorkbook(previous, revision, conflict);
            if (requestedScene() !== scene) throw new Error(conflict);
          };
          const result = await publishSceneReference(
            scene,
            reference.record,
            candidate.id,
            () => {
              check();
              checkRecoveryReference(scene, reference, conflict);
            },
            { signal, publishBackupCandidate: true },
          );
          if (!result.updated) throw new Error(conflict);
          referenceWritten = true;
          if (crossOriginFrame) openedSceneReferences.set(scene, candidate.id);
          // The saved reference is now visible to other tabs, so finish opening the candidate.
          onPublished();
          check();
          await app.attachWorkbook(candidate);
          attached = true;
          state.currentScene = scene;
          completeScene(scene);
          showPage('spreadsheet');
        } catch (error) {
          try {
            if (!attached && app.getWorkbook() === candidate) attached = true;
          } catch {
            /* No workbook is attached. */
          }
          if (attached || referenceWritten) {
            if (!attached) await closeCandidate(candidate);
            const message = error instanceof Error ? error.message : String(error);
            throw new RetainedBackupError(
              candidate.id,
              `Backup restored as workbook ${candidate.id}, but recovery could not finish: ${message}. The restored workbook was retained. Try again opens the currently saved scene, which may have changed in another tab.`,
              error,
            );
          }
          if (!(await discardCandidate(candidate))) throw cleanupFailure(error, candidate);
          await forgetBackupCandidate(candidate.id).catch(() => {
            // A failed journal deletion can be retried on the next startup.
          });
          throw error;
        }
      });
    },
    openRetainedBackup: async (id: string) => {
      const scene = requestedScene();
      if (scene === 'performance') throw new Error('Open Budget Simulator to restore a backup');
      const previous = currentWorkbook();
      if (app.hasDraft || previous?.persistenceState.pending)
        throw new Error('Finish or cancel editing before opening the retained backup');
      const revision = previous?.revision;
      const reference = await readRecoveryReference(scene);
      checkRestoreAccess(scene, reference);
      const candidate = previous?.id === id ? previous : await openWorkbook(id);
      let published = false;
      try {
        const conflict =
          'Workbook or saved scene changed while opening the retained backup; try again';
        const check = (): undefined => {
          checkCurrentWorkbook(previous, revision, conflict);
          if (requestedScene() !== scene) throw new Error(conflict);
        };
        const result = await publishSceneReference(scene, reference.record, id, () => {
          check();
          checkRecoveryReference(scene, reference, conflict);
        });
        if (!result.updated) throw new Error(conflict);
        published = true;
        if (crossOriginFrame) openedSceneReferences.set(scene, id);
        check();
        if (candidate !== previous) await app.attachWorkbook(candidate);
        else await app.ready();
        state.currentScene = scene;
        completeScene(scene);
        showPage('spreadsheet');
      } catch (error) {
        let attached = false;
        try {
          attached = currentWorkbook() === candidate;
        } catch {
          // A disposed editor cannot retain the candidate.
        }
        if (candidate !== previous && !attached) await closeCandidate(candidate);
        if (published) {
          const message = error instanceof Error ? error.message : String(error);
          throw new RetainedBackupError(
            id,
            `${message}. Backup workbook ${id} was retained; try again.`,
            error,
          );
        }
        throw error;
      }
    },
    start: async () => {
      routeBusy = true;
      try {
        await loadScene(requestedScene());
        const page = location.hash.slice(1);
        showPage(page === 'api' || page === 'plugins' ? page : 'spreadsheet');
      } finally {
        routeBusy = false;
        void reclaimAbandonedBackupCandidates().catch(() => {
          // An inaccessible journal must not block workbook startup or recovery.
        });
      }
    },
    dispose: bindings.dispose,
  };
}
