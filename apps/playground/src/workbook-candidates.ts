import { OpenSheetError, Workbook, type WorkbookFile } from 'opensheet';
import {
  forgetWorkbookCandidate,
  isPendingWorkbookCandidate,
  listWorkbookCandidates,
  recordWorkbookCandidate,
} from './scene-references.js';

const demoBaseline = 'opensheet.playgroundDemoBaseline';

export function isPristineDemo(book: Workbook) {
  return book.metadata.extensions[demoBaseline] === `${book.id}:${book.revision}`;
}

function leaseName(id: string) {
  // Older tabs use the same lease for their pending backup restores.
  return `opensheet-playground-backup:${id}`;
}

export async function withWorkbookCandidate<T>(
  file: WorkbookFile,
  run: (candidate: Workbook) => Promise<T>,
  { signal, demo = false }: { signal?: AbortSignal; demo?: boolean } = {},
): Promise<T> {
  if (typeof navigator.locks?.request !== 'function')
    throw new OpenSheetError(
      'WEB_LOCKS_UNAVAILABLE',
      'Use HTTPS or localhost to prepare a scene workbook.',
    );
  const id = `wb_candidate_${crypto.randomUUID().replaceAll('-', '')}`;
  const snapshot = { ...file, workbookId: id };
  if (demo) snapshot.extensions = { ...file.extensions, [demoBaseline]: `${id}:${file.revision}` };
  return navigator.locks.request(leaseName(id), { signal }, async () => {
    signal?.throwIfAborted();
    await recordWorkbookCandidate(id);
    signal?.throwIfAborted();
    return await run(new Workbook(snapshot));
  });
}

export function withDemoCandidate<T>(file: WorkbookFile, run: (candidate: Workbook) => Promise<T>) {
  return withWorkbookCandidate(file, run, { demo: true });
}

export async function deleteWorkbookCandidate(candidate: Workbook) {
  await candidate.deleteStorage();
  await forgetWorkbookCandidate(candidate.id).catch(() => {
    // A failed journal deletion can be retried on the next startup.
  });
}

export async function deleteStoredWorkbookCandidate(id: string) {
  await Workbook.deleteStorage(id);
  await forgetWorkbookCandidate(id).catch(() => {
    // A failed journal deletion can be retried on the next startup.
  });
}

export function buildWorkbookTemplate(
  file: WorkbookFile,
  build: (candidate: Workbook) => Promise<WorkbookFile>,
) {
  return withWorkbookCandidate(file, async (candidate) => {
    await candidate.ready();
    try {
      return await build(candidate);
    } finally {
      try {
        await deleteWorkbookCandidate(candidate);
      } finally {
        candidate.dispose();
      }
    }
  });
}

export async function reclaimAbandonedWorkbookCandidates() {
  if (typeof navigator.locks?.request !== 'function') return;
  for (const id of await listWorkbookCandidates()) {
    await navigator.locks
      .request(leaseName(id), { ifAvailable: true }, async (lock) => {
        if (!lock || !(await isPendingWorkbookCandidate(id))) return;
        // The candidate lease protects publication, and deletion also requires the workbook writer lock.
        await deleteStoredWorkbookCandidate(id);
      })
      .catch(() => {
        // Keep the journal entry for a later startup when storage is available.
      });
  }
}
