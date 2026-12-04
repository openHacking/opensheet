import { resolve } from 'node:path';
import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';

const csvExample = `/@fs/${resolve('examples/plugin-selection-csv.ts')}`;

test('the CSV example downloads bounded calculated values without editing the workbook', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const before = await page.evaluate(async (url) => {
    const { selectionCsv } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:C2').setValues([
      ['one, two', '=2+3', -12.5],
      [null, 'quoted" text', null],
    ]);
    await sheet.range('C2').setFormulas([['6*7']]);
    const create = URL.createObjectURL;
    const revoke = URL.revokeObjectURL;
    let csvUrl: string | undefined;
    URL.createObjectURL = (object) => {
      const url = create.call(URL, object);
      if (object instanceof Blob && object.type.startsWith('text/csv')) {
        csvUrl = url;
        document.body.dataset.csvFiles = String(Number(document.body.dataset.csvFiles ?? 0) + 1);
      }
      return url;
    };
    URL.revokeObjectURL = (url) => {
      if (url === csvUrl) document.body.dataset.csvReleased = 'true';
      revoke.call(URL, url);
    };
    app.use(selectionCsv);
    app.selection.set({ ...sheet.range('A1:C2').bounds, sheetId: sheet.id });
    app.setMode('read');
    return book.revision;
  }, csvExample);
  const action = page.getByRole('button', { name: 'Export selection as CSV', exact: true });
  const run = async () => {
    if (!(await action.isVisible())) await page.getByRole('button', { name: 'More tools' }).click();
    await action.click();
  };
  const pending = page.waitForEvent('download');
  await run();
  const download = await pending;
  expect(download.suggestedFilename()).toBe('selection.csv');
  expect(await readFile((await download.path())!, 'utf8')).toBe(
    `"one, two",'=2+3,-12.5\r\n,"quoted"" text",42`,
  );
  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('A1:J30').bounds });
  });
  await run();
  await expect(page.locator('.os-toast')).toHaveText('Select at most 256 cells to export.');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(before);
  const oversized = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    app.setMode('edit');
    const range = sheet.range('A1:A16');
    await range.setValues(Array.from({ length: 16 }, () => ['界'.repeat(24_000)]));
    app.selection.set({ ...range.bounds, sheetId: sheet.id });
    app.setMode('read');
    return book.revision;
  });
  await run();
  await expect(page.locator('.os-toast')).toHaveText('The selection exceeds the 1 MiB CSV limit.');
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(oversized);
  await expect(page.locator('body')).toHaveAttribute('data-csv-files', '1');
  await expect(page.locator('body')).toHaveAttribute('data-csv-released', 'true');
});

for (const lifecycle of ['remove', 'reopen', 'edit'] as const) {
  test(`the CSV example does not publish a read that settles after ${lifecycle}`, async ({
    page,
  }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    await page.evaluate(async (url) => {
      const { selectionCsv } = await import(/* @vite-ignore */ url);
      const app = window.opensheet;
      const book = app.getWorkbook();
      const [sheet] = book.getSheets();
      await sheet.range('A1:B1').setValues([[42, 'old']]);
      app.selection.set({ ...sheet.range('A1:B1').bounds, sheetId: sheet.id });
      app.use(selectionCsv);
      const read = book.readRange.bind(book);
      let release!: () => void;
      const gate = new Promise<void>((resolve) => {
        release = resolve;
      });
      Object.assign(window, { releaseCsvRead: release });
      book.readRange = async (...args) => {
        const result = await read(...args);
        if (args[1].endRow === 1 && args[1].endColumn === 2) {
          book.readRange = read;
          document.body.dataset.csvRead = 'held';
          await gate;
          setTimeout(() => {
            document.body.dataset.csvRead = 'released';
          }, 0);
        }
        return result;
      };
      const create = URL.createObjectURL;
      URL.createObjectURL = (object) => {
        if (object instanceof Blob && object.type.startsWith('text/csv'))
          document.body.dataset.csvUrl = 'created';
        return create.call(URL, object);
      };
    }, csvExample);
    const action = page.getByRole('button', { name: 'Export selection as CSV', exact: true });
    if (!(await action.isVisible())) await page.getByRole('button', { name: 'More tools' }).click();
    await action.click();
    await expect(page.locator('body')).toHaveAttribute('data-csv-read', 'held');
    await page.evaluate(async (operation) => {
      const app = window.opensheet;
      if (operation === 'reopen') await app.open(app.getWorkbook().id);
      else if (operation === 'remove') app.plugins.remove('example.selection-csv');
      else
        await app
          .getWorkbook()
          .getSheets()[0]
          .range('A1')
          .setValues([[17]]);
      (window as unknown as { releaseCsvRead(): void }).releaseCsvRead();
    }, lifecycle);
    await expect(page.locator('body')).toHaveAttribute('data-csv-read', 'released');
    await expect(page.locator('body')).not.toHaveAttribute('data-csv-url', 'created');
    await expect(page.locator('[data-action="example.selection-csv.download"]')).toHaveCount(
      lifecycle === 'remove' ? 0 : 1,
    );
    if (lifecycle === 'edit')
      await expect(page.locator('.os-toast')).toHaveText(
        'The workbook changed. Try exporting again.',
      );
  });
}

test('activity example observes real edits, restores and removes cleanly', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const moduleUrl = `/@fs/${resolve('examples/plugin-activity.ts')}`;
  await page.evaluate(async (url) => {
    const { activityCounter } = await import(/* @vite-ignore */ url);
    const app = window.opensheet;
    app.use(activityCounter);
    await app
      .getWorkbook()
      .getSheets()[0]
      .range('A1')
      .setValues([[42]]);
  }, moduleUrl);
  await page.getByRole('button', { name: 'More tools' }).click();
  await page.getByRole('button', { name: 'Changes', exact: true }).click();
  await expect(page.locator('.os-toast')).toHaveText('1 committed changes in this session');
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const old = app.plugins.get<{ getCount(): number }>('example.activity-counter')!;
    await app.open(app.getWorkbook().id);
    const fresh = app.plugins.get<{ getCount(): number }>('example.activity-counter')!;
    const initial = fresh.getCount();
    await app
      .getWorkbook()
      .getSheets()[0]
      .range('A2')
      .setValues([[17]]);
    const after = fresh.getCount();
    app.plugins.remove('example.activity-counter');
    await app
      .getWorkbook()
      .getSheets()[0]
      .range('A3')
      .setValues([[9]]);
    const removedCount = fresh.getCount();
    const values = await app.getWorkbook().getSheets()[0].range('A1:A3').getValues();
    return { old: old.getCount(), initial, after, removedCount, values };
  });
  expect(result).toEqual({
    old: 1,
    initial: 0,
    after: 1,
    removedCount: 1,
    values: [[42], [17], [9]],
  });
  await expect(page.locator('[data-action="example.activity-counter.show"]')).toHaveCount(0);
});

test('conformance helper removes actual workbook subscriptions', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async ({ sdk, example }) => {
      const { checkPluginConformance } = await import(/* @vite-ignore */ sdk);
      const { activityCounter } = await import(/* @vite-ignore */ example);
      const book = window.opensheet.getWorkbook();
      const original = book.onCommit;
      let subscriptions = 0,
        removals = 0,
        callbacks = 0;
      book.onCommit = (listener) => {
        subscriptions++;
        const remove = original.call(book, (commit) => {
          callbacks++;
          listener(commit);
        });
        return () => {
          removals++;
          remove();
        };
      };
      const report = checkPluginConformance(() => [activityCounter], {
        getWorkbook: () => book,
        getSelection: () => null,
        addToolbar: () => () => {},
        notify() {},
        onError() {},
      });
      await book
        .getSheets()[0]
        .range('A1')
        .setValues([[79]]);
      book.onCommit = original;
      return { report, subscriptions, removals, callbacks };
    },
    {
      sdk: `/@fs/${resolve('packages/plugin-sdk/src/index.ts')}`,
      example: `/@fs/${resolve('examples/plugin-activity.ts')}`,
    },
  );
  expect(result.report.passed).toBe(true);
  expect(result).toMatchObject({ subscriptions: 2, removals: 2, callbacks: 0 });
});
