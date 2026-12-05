import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import { headCrashWorker, holdHeadPublication } from './head-crash-worker.js';

const core = `/@fs${process.cwd()}/packages/core/src`;
const inspector = `/@fs${process.cwd()}/tests/e2e/history-byte-storage.ts`;
const limit = 32 * 1024 * 1024;

for (const phase of ['before-commit', 'head-committed', 'after-ack'] as const) {
  test(`a browser crash ${phase} of byte-budget history pruning recovers the minimal suffix`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(90_000);
    const page = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(page, core, 'execute', { pauseCompaction: true });
    await page.goto('/');
    const saved = await page.evaluate(
      async ({ core, inspector, workerPath, phase, limit }) => {
        const { BLOCK_COLUMNS, Workbook, createWorkbookFile }: typeof import('@opensheetjs/core') =
          await import(/* @vite-ignore */ `${core}/index.ts`);
        const { Database }: typeof import('../../packages/core/src/storage.js') = await import(
          /* @vite-ignore */ `${core}/storage.ts`
        );
        const { readHistoryBytes }: typeof import('./history-byte-storage.js') = await import(
          /* @vite-ignore */ inspector
        );
        const database = `history-byte-crash-${crypto.randomUUID()}`;
        const worker = new Worker(workerPath, { type: 'module' });
        const file = createWorkbookFile({ sheets: [{ name: 'History', rows: 32, columns: 2 }] });
        file.sheets[0].blocks.push({
          row: 0,
          column: 0,
          data: {
            strings: {
              positions: Array.from({ length: 32 }, (_, i) => i * BLOCK_COLUMNS),
              values: Array.from({ length: 32 }, (_, i) => `row-${i}:`.padEnd(12_000, 'x')),
            },
          },
        });
        const book = await new Workbook(file, { database, workerFactory: () => worker }).ready();
        const db = await Database.open(database);
        try {
          const marker = book.getSheets()[0].range('B1');
          const head = async () => {
            const state = await db.get<{ past: string[]; historyBytes: number }>('heads', book.id);
            if (!state) throw new Error('Missing saved head');
            return state;
          };
          await marker.setValues([[1]]);
          await marker.setValues([[2]]);
          // Replacing one numeric input in the same page gives equal-sized history entries.
          let next = 3;
          while (next < 100) {
            const current = await head();
            const newest = await db.get<{ bytes: number }>('records', current.past.at(-1)!);
            if (!newest) throw new Error('Missing history entry');
            if (current.historyBytes + newest.bytes > limit) break;
            await marker.setValues([[next++]]);
          }
          const prior = await readHistoryBytes(database, book.id);
          const revision = book.revision;
          if (next >= 100 || prior.state.past.length !== next - 1)
            throw new Error('The fixture did not reach the byte limit first');
          let acknowledged: typeof prior | undefined;
          if (phase === 'after-ack') {
            await marker.setValues([[next]]);
            acknowledged = await readHistoryBytes(database, book.id);
          } else {
            const boundary = new Promise<string>((resolve) => {
              worker.addEventListener('message', ({ data }) => {
                if (data.headCrashBoundary) resolve(data.headCrashBoundary);
              });
            });
            worker.postMessage({ headCrashPhase: phase, workbookId: book.id });
            const edit = marker.setValues([[next]]).then(() => 'acknowledged');
            if ((await Promise.race([edit, boundary])) !== phase)
              throw new Error('Edit acknowledged before the crash boundary');
          }
          return {
            database,
            id: book.id,
            next,
            revision,
            prior,
            acknowledged,
            observed: book.revision,
          };
        } finally {
          db.close();
        }
      },
      { core, inspector, workerPath: headCrashWorker, phase, limit },
    );
    expect(saved.observed).toBe(saved.revision + Number(phase === 'after-ack'));
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await holdHeadPublication(reopened, core, 'execute', { pauseCompaction: true });
    await reopened.goto('/');
    const { database, id } = saved;
    const recovered = await reopened.evaluate(
      async ({ core, inspector, workerPath, database, id }) => {
        const { openWorkbook }: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ `${core}/index.ts`
        );
        const { readHistoryBytes }: typeof import('./history-byte-storage.js') = await import(
          /* @vite-ignore */ inspector
        );
        const staged = await readHistoryBytes(database, id);
        const book = await openWorkbook(id, {
          database,
          workerFactory: () => new Worker(workerPath, { type: 'module' }),
        });
        try {
          const raw = await readHistoryBytes(database, id);
          const audit = await book.verifyHistory();
          const bytes = (await book.storageStats()).bytes;
          const [sheet] = book.getSheets();
          const marker = sheet.range('B1');
          const read = async () => (await marker.getValues())[0][0];
          const validText = async () => {
            const values = await sheet.range('A1:A32').getValues();
            return (
              values.length === 32 &&
              values.every(([value], i) => value === `row-${i}:`.padEnd(12_000, 'x'))
            );
          };
          const initial = await read();
          const undoValues = [];
          for (let i = 0; i < audit.undoEntries; i++) {
            if (!(await book.undo())) throw new Error(`Missing undo step ${i + 1}`);
            undoValues.push(await read());
          }
          const extraUndo = await book.undo();
          const oldestText = await validText();
          const redoValues = [];
          for (let i = 0; i < audit.undoEntries; i++) {
            if (!(await book.redo())) throw new Error(`Missing redo step ${i + 1}`);
            redoValues.push(await read());
          }
          return {
            staged,
            raw,
            audit,
            bytes,
            initial,
            undoValues,
            extraUndo,
            oldestText,
            redoValues,
            extraRedo: await book.redo(),
            latestText: await validText(),
            readOnly: book.isReadOnly,
          };
        } finally {
          await book.close();
        }
      },
      { core, inspector, workerPath: headCrashWorker, database, id },
    );

    const { prior, next } = saved;
    const { staged, raw } = recovered;
    const committed = phase !== 'before-commit';
    const candidate = Object.keys(staged.history).filter(
      (key) => !Object.hasOwn(prior.history, key),
    );
    expect(candidate).toHaveLength(1);
    const candidateCost = staged.history[candidate[0]].bytes;
    const priorCost = prior.state.past.reduce((sum, key) => sum + prior.history[key].bytes, 0);
    expect(prior.state.historyBytes).toBe(priorCost);
    expect(priorCost).toBeLessThanOrEqual(limit);
    expect(prior.state.past.length + 1).toBeLessThan(100);
    let bytes = priorCost + candidateCost;
    expect(bytes).toBeGreaterThan(limit);
    let removed = 0;
    while (bytes > limit) bytes -= prior.history[prior.state.past[removed++]].bytes;
    const expired = prior.state.past.slice(0, removed);
    const exclusivePages = expired.map((key) => prior.history[key].changes[0][1]?.id);
    expect(exclusivePages.every(Boolean)).toBe(true);
    const retained = prior.state.past.slice(removed).concat(candidate);
    const priorInventory = new Map(prior.entries.map((entry) => [entry[0], entry]));
    const stagedKeys = new Set(staged.entries.map(([key]) => key));
    const rawInventory = new Map(raw.entries.map((entry) => [entry[0], entry]));
    const newest = committed ? next : next - 1;
    const count = committed ? retained.length : prior.state.past.length;
    expect(recovered).toMatchObject({
      initial: newest,
      extraUndo: false,
      extraRedo: false,
      oldestText: true,
      latestText: true,
      readOnly: false,
      audit: { revision: saved.revision + Number(committed), undoEntries: count, redoEntries: 0 },
    });
    expect(recovered.undoValues).toEqual(
      Array.from({ length: count }, (_, i) => newest - i - 1 || null),
    );
    expect(recovered.redoValues).toEqual(
      Array.from({ length: count }, (_, i) => newest - count + i + 1),
    );
    expect(recovered.bytes).toBe(raw.charged);
    expect(raw.scratch).toEqual([]);
    if (committed) {
      expect(raw.state).toEqual({ past: retained, future: [], historyBytes: bytes });
      expect(raw.state.historyBytes + prior.history[expired.at(-1)!].bytes).toBeGreaterThan(limit);
      for (const key of retained.slice(0, -1))
        expect(rawInventory.get(key)).toEqual(priorInventory.get(key));
      for (const key of [...expired, ...exclusivePages]) {
        expect(rawInventory.has(key!)).toBe(false);
        if (phase === 'head-committed') expect(stagedKeys.has(key!)).toBe(true);
      }
      expect(raw.head).toBe(staged.head);
      if (phase === 'after-ack') expect(raw).toEqual(saved.acknowledged);
    } else {
      expect(staged.head).toBe(prior.head);
      expect(staged.entries).toHaveLength(prior.entries.length + 3);
      expect(raw).toEqual(prior);
    }
  });
}
