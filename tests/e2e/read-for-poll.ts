import type { Page } from '@playwright/test';

/** A read racing a commit is retried by expect.poll, while unrelated errors still fail. */
export function readForPoll(page: Page, address: string, sheetIndex = 0) {
  return page.evaluate(
    async ({ address, sheetIndex }) => {
      try {
        return await window.opensheet
          .getWorkbook()
          .getSheets()
          [sheetIndex].range(address)
          .getValues();
      } catch (error) {
        if ((error as { code?: string }).code === 'REVISION_CONFLICT') return 'retry';
        throw error;
      }
    },
    { address, sheetIndex },
  );
}
