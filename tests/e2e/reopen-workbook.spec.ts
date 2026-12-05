import { expect, test } from '@playwright/test';
import type { Workbook } from '@opensheetjs/core';

for (const scene of ['budget', 'performance'] as const) {
  test(`reopens the saved ${scene} workbook after a committed edit loses its acknowledgement`, async ({
    page,
  }) => {
    await page.goto(`/#${scene}`);
    await expect(page.locator('#scene-title')).toHaveText(
      scene === 'budget' ? 'Budget Simulator' : 'Performance Lab',
    );
    await expect(page.locator('#scene-select')).toBeEnabled();
    const reopen = page.getByRole('button', { name: 'Reopen workbook' });
    await expect(reopen).toBeHidden();
    const before = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const range = book.getSheets()[0].range('A1');
      await range.setValues([[41]]);
      const revision = book.revision;
      const worker = (book as unknown as { worker: Worker }).worker;
      const receive = worker.onmessage!;
      let savedRevision = 0;
      worker.onmessage = (event) => {
        if (!event.data.result?.commit) return receive.call(worker, event);
        savedRevision = event.data.result.commit.revision;
        worker.onerror?.call(
          worker,
          new ErrorEvent('error', { message: 'Injected lost acknowledgement' }),
        );
      };
      const error = await range.setValues([[42]]).then(
        () => 'unexpected success',
        (error: { code?: string }) => error.code,
      );
      Object.assign(window, { failedRecoverySession: book });
      return { id: book.id, revision, savedRevision, observed: book.revision, error };
    });
    expect(before.error).toBe('WORKER_FAILED');
    expect(before.savedRevision).toBe(before.revision + 1);
    expect(before.observed).toBe(before.revision);
    await expect(reopen).toBeVisible();

    await page.evaluate(() => {
      const NativeWorker = window.Worker;
      window.Worker = class extends NativeWorker {
        constructor(script: string | URL, options?: WorkerOptions) {
          if (String(script).includes('engine.worker.js')) {
            window.Worker = NativeWorker;
            throw new Error('Injected reopen failure');
          }
          super(script, options);
        }
      };
    });
    await reopen.click();
    await expect(page.locator('#notice')).toContainText('Injected reopen failure');
    await expect(reopen).toBeEnabled();
    expect(
      await page.evaluate(() => {
        const state = window as typeof window & { failedRecoverySession: Workbook };
        return state.opensheet.getWorkbook() === state.failedRecoverySession;
      }),
    ).toBe(true);
    await expect(page.getByRole('grid', { name: 'Spreadsheet' })).toBeVisible();

    if (scene === 'budget') {
      await page.evaluate(() => {
        const NativeWorker = window.Worker;
        window.Worker = class extends NativeWorker {
          constructor(script: string | URL, options?: WorkerOptions) {
            super(script, options);
            if (!String(script).includes('engine.worker.js')) return;
            window.Worker = NativeWorker;
            const send = this.postMessage.bind(this);
            this.postMessage = ((message: { method?: string }, ...args: unknown[]) => {
              const deliver = () => Reflect.apply(send, this, [message, ...args]);
              if (message.method === 'open') Object.assign(window, { releaseReopen: deliver });
              else deliver();
            }) as typeof this.postMessage;
          }
        };
      });
      await reopen.click();
      await expect(reopen).toBeDisabled();
      await page.waitForFunction(() => 'releaseReopen' in window);
      const formula = page.getByRole('combobox', { name: 'Formula bar' });
      await formula.fill('=9+9');
      await page.evaluate(() =>
        (window as typeof window & { releaseReopen: () => void }).releaseReopen(),
      );
      await expect(page.locator('#notice')).toContainText('dismiss the draft before reopening');
      await expect(formula).toHaveValue('=9+9');
      await formula.press('Escape');
    }

    await reopen.focus();
    await reopen.press('Enter');
    await expect(reopen).toBeHidden();
    await expect(page.getByRole('grid', { name: 'Spreadsheet' })).toBeFocused();
    await expect(page.locator('#notice')).toContainText('Workbook reopened from local storage');
    const after = await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const range = book.getSheets()[0].range('A1');
      const saved = await range.getValues();
      const revision = book.revision;
      await book.undo();
      const undone = await range.getValues();
      await book.redo();
      const redone = await range.getValues();
      await range.setValues([[43]]);
      return {
        id: book.id,
        revision,
        saved,
        undone,
        redone,
        edited: await range.getValues(),
        readOnly: book.isReadOnly,
      };
    });
    expect(after).toEqual({
      id: before.id,
      revision: before.savedRevision,
      saved: [[42]],
      undone: [[41]],
      redone: [[42]],
      edited: [[43]],
      readOnly: false,
    });
  });
}

test('Performance Lab controls stay disabled while the Worker reports progress during open', async ({
  page,
}) => {
  await page.addInitScript(() => {
    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(script: string | URL, options?: WorkerOptions) {
        super(script, options);
        if (!String(script).includes('engine.worker.js')) return;
        window.Worker = NativeWorker;
        const send = this.postMessage.bind(this);
        this.postMessage = ((message: { id: number; method: string }, ...args: unknown[]) => {
          const deliver = () => Reflect.apply(send, this, [message, ...args]);
          if (message.method !== 'open') return deliver();
          this.dispatchEvent(
            new MessageEvent('message', {
              data: {
                requestId: message.id,
                progress: { phase: 'Injected open progress', completed: 1, total: 2 },
              },
            }),
          );
          Object.assign(window, { releasePerformanceOpen: deliver });
        }) as typeof this.postMessage;
      }
    };
  });
  await page.goto('/#performance');
  const progress = page.locator('#perf-progress');
  await expect(progress).toContainText('Injected open progress');
  const chooseDemo = page.getByRole('combobox', { name: 'Choose demo' });
  const run = page.getByRole('button', { name: 'Test size' });
  const grid = page.getByRole('grid', { name: 'Spreadsheet' });
  await expect(chooseDemo).toBeDisabled();
  await expect(run).toBeDisabled();
  await expect(grid).toHaveCount(0);
  await page.evaluate(() =>
    (window as typeof window & { releasePerformanceOpen: () => void }).releasePerformanceOpen(),
  );
  await expect(page.locator('#scene-title')).toHaveText('Performance Lab');
  await expect(run).toBeEnabled();
  await expect(chooseDemo).toBeEnabled();
  await expect(grid).toBeVisible();
});
