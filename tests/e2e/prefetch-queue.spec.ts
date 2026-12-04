import { expect, test } from '@playwright/test';

test('reloads the displayed cells when a pending viewport read becomes stale', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const parkedRequests = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const sheet = await book.addSheet('Viewport race', { rows: 8, columns: 4 });
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1').bounds });
    await app.ready();
    const worker = (book as unknown as { worker: Worker }).worker;
    const send = worker.postMessage;
    const parked: unknown[] = [];
    let started!: () => void;
    const firstRequest = new Promise<void>((resolve) => (started = resolve));
    worker.postMessage = (message: any, ...args: any[]) => {
      if (message.method === 'read' && message.args[3] === 'viewport') {
        parked.push(message);
        started();
        return;
      }
      Reflect.apply(send, worker, [message, ...args]);
    };
    try {
      await sheet.range('A1').setInput('=1/1');
      await firstRequest;
      await sheet.range('A1').setInput('=1/0');
      await new Promise<void>((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
      );
      return parked.length;
    } finally {
      worker.postMessage = send;
      for (const message of parked) send.call(worker, message);
    }
  });
  expect(parkedRequests).toBe(1);
  await expect(page.getByRole('gridcell', { name: 'A1: #DIV/0!' })).toBeVisible();
  await expect(page.getByRole('combobox', { name: 'Formula bar' })).toHaveValue('=1/0');
  await expect(page.getByRole('button', { name: 'Explain formula error #DIV/0!' })).toBeVisible();
});

test('wide prefetch bounds its queue and stops issuing pages after a revision change', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (coreUrl) => {
    const core: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ coreUrl);
    const book = await core.createWorkbook({ sheets: [{ name: 'Pages', rows: 769, columns: 1 }] });
    const [sheet] = book.getSheets();
    const bounds = sheet.range('A1:A769').bounds;
    const worker = (book as unknown as { worker: Worker }).worker;
    const send = worker.postMessage.bind(worker);
    const parked: unknown[] = [];
    const sent: number[] = [];
    const staleReplies: number[] = [];
    let parking = true;
    worker.postMessage = (message: any, ...args: any[]) => {
      if (message.method === 'read' && message.args[3] === 'viewport') {
        sent.push(message.args[1].startRow);
        if (parking) {
          parked.push(message);
          return;
        }
      }
      Reflect.apply(send, worker, [message, ...args]);
    };
    worker.addEventListener('message', ({ data }) => {
      if (data.error?.code === 'REVISION_CONFLICT') staleReplies.push(data.id);
    });
    const release = () => {
      parking = false;
      for (const message of parked.splice(0)) send(message);
    };

    try {
      const rows = Array.from({ length: 13 }, (_, i) => i * 64);
      await sheet
        .range(bounds)
        .setValues(Array.from({ length: 769 }, (_, row) => [row % 64 === 0 ? row + 1 : null]));

      const requested = { ...bounds };
      const first = book.prefetch(sheet.id, requested);
      const firstQueued = sent.slice();
      const overlap = book.prefetch(sheet.id, { ...bounds, endRow: 512 });
      const overlapQueued = sent.slice();
      requested.endRow = 1;
      const readWhileParked = await book.value(sheet.id, 768, 0);
      release();
      await Promise.all([first, overlap]);
      const allSent = sent.splice(0);
      const cached = rows.map((row) => book.peekValue(sheet.id, row, 0));

      await sheet.range('A1').setValues([[90]]);
      parking = true;
      const stale = book.prefetch(sheet.id, bounds);
      const staleQueued = sent.slice();
      await sheet.deleteRows(64, 705);
      release();
      await stale;
      const staleSent = sent.splice(0);
      const staleCached = book.isLoaded(sheet.id, 0, 0);
      await book.prefetch(sheet.id, sheet.range('A1:A64').bounds);

      return {
        firstQueued,
        overlapQueued,
        readWhileParked,
        allSent,
        cached,
        staleQueued,
        staleSent,
        staleReplies: staleReplies.length,
        staleCached,
        retry: book.peekValue(sheet.id, 0, 0),
      };
    } finally {
      release();
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  const pages = Array.from({ length: 13 }, (_, i) => i * 64);
  const firstBatch = pages.slice(0, 8);
  expect(result).toEqual({
    firstQueued: firstBatch,
    overlapQueued: firstBatch,
    readWhileParked: 769,
    allSent: pages,
    cached: pages.map((row) => row + 1),
    staleQueued: firstBatch,
    staleSent: firstBatch,
    staleReplies: 8,
    staleCached: false,
    retry: 90,
  });
});
