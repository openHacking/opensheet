import { createWorkbookFile, OpenSheetError, Workbook, type WorkbookFile } from 'opensheet';
import {
  forgetWorkbookCandidate,
  isPendingWorkbookCandidate,
  listWorkbookCandidates,
  recordWorkbookCandidate,
} from './scene-references.js';

function leaseName(id: string) {
  // Older tabs use the same lease for their pending backup restores.
  return `opensheet-playground-backup:${id}`;
}

function openCandidateForCleanup(id: string) {
  const file = createWorkbookFile();
  return new Workbook({ ...file, workbookId: id }, { preserveOrphans: false }).ready();
}

export async function withWorkbookCandidate<T>(
  file: WorkbookFile,
  run: (candidate: Workbook) => Promise<T>,
  signal?: AbortSignal,
): Promise<T> {
  if (typeof navigator.locks?.request !== 'function')
    throw new OpenSheetError(
      'WEB_LOCKS_UNAVAILABLE',
      'Use HTTPS or localhost to prepare a scene workbook.',
    );
  const id = `wb_candidate_${crypto.randomUUID().replaceAll('-', '')}`;
  return navigator.locks.request(leaseName(id), { signal }, async () => {
    signal?.throwIfAborted();
    await recordWorkbookCandidate(id);
    signal?.throwIfAborted();
    return await run(new Workbook({ ...file, workbookId: id }));
  });
}

export async function deleteWorkbookCandidate(candidate: Workbook) {
  await candidate.deleteStorage();
  await forgetWorkbookCandidate(candidate.id).catch(() => {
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
        // Only a tracked, unpublished ID can enter this path. The workbook Worker
        // also acquires its ordinary writer lock before touching its own stores.
        const candidate = await openCandidateForCleanup(id);
        try {
          if (candidate.isReadOnly) return;
          await deleteWorkbookCandidate(candidate);
        } finally {
          candidate.dispose();
        }
      })
      .catch(() => {
        // Keep the journal entry for a later startup when storage is available.
      });
  }
}
