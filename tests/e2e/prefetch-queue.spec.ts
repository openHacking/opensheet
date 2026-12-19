import { expect, test } from '@playwright/test';

test('viewport replies omit plain scalar output while ordinary reads retain it', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (coreUrl) => {
    const core: typeof import('@opensheetjs/core') = await import(/* @vite-ignore */ coreUrl);
    const book = await core.createWorkbook({
      sheets: [{ name: 'Viewport', rows: 8, columns: 10 }],
    });
    const [sheet] = book.getSheets();
    const worker = (book as unknown as { worker: Worker }).worker;
    const replies: import('@opensheetjs/core').RangeData[] = [];
    const receive = worker.onmessage;
    worker.onmessage = (event) => {
      if (event.data.result?.calculated) replies.push(event.data.result);
      receive?.call(worker, event);
    };
    try {
      await sheet.range('A1:E1').setValues([[0, -0, false, '', 'literal']]);
      await sheet.range('F1').setFormulas([['A1+2']]);
      await sheet.range('G1').setValues([[0.125]]);
      await sheet.range('G1').setStyle({ numberFormat: '0.00%' });
      await sheet.range('H1').setFormulas([['1/0']]);
      await sheet.range('I1').setNote('blank with note');
      const bounds = sheet.range('A1:J8').bounds;
      await book.prefetch(sheet.id, bounds);
      const viewport = replies[0];
      const values = Array.from({ length: 10 }, (_, i) => book.peekValue(sheet.id, 0, i));
      const displays = Array.from({ length: 10 }, (_, i) => book.peekDisplay(sheet.id, 0, i));
      const ordinary = await book.readRange(sheet.id, bounds);
      await sheet.range('A1').setValues([[42]]);
      const unloaded = book.peekValue(sheet.id, 0, 0);
      await book.prefetch(sheet.id, bounds);
      return {
        oldKeys: Object.keys(ordinary.calculated).length,
        viewportValues: Object.values(viewport.calculated),
        viewportText: Object.values(viewport.display),
        plain: values.slice(0, 5),
        negativeZero: Object.is(values[1], -0),
        blanks: values.slice(8),
        displays,
        note: book.peekCell(sheet.id, 0, 8)?.note,
        unloaded,
        edited: book.peekValue(sheet.id, 0, 0),
        recalculated: book.peekValue(sheet.id, 0, 5),
      };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result).toEqual({
    oldKeys: 80,
    viewportValues: [2, 0.125, { error: '#DIV/0!' }],
    viewportText: ['2', '12.50%', '#DIV/0!'],
    plain: [0, -0, false, '', 'literal'],
    negativeZero: true,
    blanks: [null, null],
    displays: ['0', '0', 'FALSE', '', 'literal', '2', '12.50%', '#DIV/0!', '', ''],
    note: 'blank with note',
    unloaded: { error: '#LOADING' },
    edited: 42,
    recalculated: 44,
  });
});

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
