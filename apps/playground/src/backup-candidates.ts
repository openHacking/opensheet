import { createWorkbookFile, OpenSheetError, Workbook } from 'opensheet';
import {
  forgetBackupCandidate,
  isPendingBackupCandidate,
  listBackupCandidates,
  recordBackupCandidate,
} from './scene-references.js';

function leaseName(id: string) {
  return `opensheet-playground-backup:${id}`;
}

function createBackupWorkbook(id: string, preserveOrphans: boolean) {
  const file = createWorkbookFile();
  return new Workbook({ ...file, workbookId: id }, { preserveOrphans }).ready();
}

export async function withBackupCandidate(
  signal: AbortSignal,
  restore: (candidate: Workbook) => Promise<void>,
) {
  if (typeof navigator.locks?.request !== 'function')
    throw new OpenSheetError(
      'WEB_LOCKS_UNAVAILABLE',
      'Use HTTPS or localhost to restore a backup.',
    );
  const id = `wb_restore_${crypto.randomUUID().replaceAll('-', '')}`;
  await navigator.locks.request(leaseName(id), { signal }, async () => {
    signal.throwIfAborted();
    await recordBackupCandidate(id);
    signal.throwIfAborted();
    await restore(await createBackupWorkbook(id, true));
  });
}

export async function reclaimAbandonedBackupCandidates() {
  if (typeof navigator.locks?.request !== 'function') return;
  for (const id of await listBackupCandidates()) {
    await navigator.locks
      .request(leaseName(id), { ifAvailable: true }, async (lock) => {
        if (!lock || !(await isPendingBackupCandidate(id))) return;
        // Only a tracked, unpublished ID can enter this path. The workbook Worker
        // also acquires its ordinary writer lock before touching its own stores.
        const candidate = await createBackupWorkbook(id, false);
        try {
          if (candidate.isReadOnly) return;
          await candidate.deleteStorage();
          await forgetBackupCandidate(id);
        } finally {
          candidate.dispose();
        }
      })
      .catch(() => {
        // Keep the journal entry for a later startup when storage is available.
      });
  }
}
