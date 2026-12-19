import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { expect, test, type Page } from '@playwright/test';
import * as XLSX from 'xlsx';

const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const sourceName = 'interop-reader-2026-10-23-type-probe.authored.xlsx';
const sourceURL = new URL(`../../benchmarks/${sourceName}`, import.meta.url);
const engineWorkerRoute = /^https?:\/\/.*\/engine\.worker\.js(?:\?.*)?$/;

function currentWorkbook(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    return { id: book.id, revision: book.revision, file: await book.toJSON() };
  });
}

function holdConvertedCandidate(page: Page, cleanupFails = false) {
  return page.evaluate((cleanupFails) => {
    const { postMessage } = Worker.prototype;
    Worker.prototype.postMessage = function (message, options) {
      if (message?.method === 'open') {
        Worker.prototype.postMessage = postMessage;
        const handle = this.onmessage!;
        this.onmessage = (event) => {
          if (event.data.id !== message.id || event.data.error) {
            handle.call(this, event);
            return;
          }
          this.onmessage = handle;
          Object.assign(window, {
            preparedImport: { id: message.args[0], release: () => handle.call(this, event) },
          });
        };
        if (cleanupFails) message = { ...message, testRejectCandidateDelete: true };
      }
      return Reflect.apply(postMessage, this, [message, options]);
    };
  }, cleanupFails);
}

function storedCandidateCounts(page: Page, id: string) {
  return page.evaluate(async (id) => {
    const result = <T>(request: IDBRequest<T>) =>
      new Promise<T>((resolve, reject) => {
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
    const db = await result(indexedDB.open('opensheet'));
    const stores = ['heads', 'records', 'sizes', 'scratch'];
    try {
      const transaction = db.transaction(stores);
      return await Promise.all(
        stores.map((store) =>
          result(
            transaction
              .objectStore(store)
              .count(store === 'heads' ? id : IDBKeyRange.bound(`${id}/`, `${id}/\uffff`)),
          ),
        ),
      );
    } finally {
      db.close();
    }
  }, id);
}

function inspectFile(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [data, other] = book.getSheets();
    return {
      names: book.getSheets().map((sheet) => sheet.name),
      values: await data.range('A1:F2').getValues(),
      typeResult: await data.range('G1').getValues(),
      crossSheet: await other.range('A1').getValues(),
      formulas: [
        (await data.range('F1:G1').getFormulas())[0],
        (await other.range('A1').getFormulas())[0],
      ],
      merges: book.sheetData(data.id).merges,
      note: await data.range('C2').getNotes(),
      link: (await data.range('C2').getLinks())[0][0]?.target,
    };
  });
}

test('reviews a local XLSX before replacing the workbook and round-trips supported edits', async ({
  page,
}, testInfo) => {
  const source = await readFile(sourceURL);
  const sourceHash = '1799a73906b450ed6475e2e95a6b343189e725e416013a568e398b503836c65a';
  expect(createHash('sha256').update(source).digest('hex')).toBe(sourceHash);
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await currentWorkbook(page);
  const input = page.locator('#file');
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const confirmImport = report.getByRole('button', { name: 'Import converted workbook' });
  const inputSource = () => input.setInputFiles({ name: sourceName, mimeType, buffer: source });

  await inputSource();
  await expect(report).toContainText('Rich text flattened to plain text');
  await expect(report.locator('li', { hasText: 'Data: G1:' })).toContainText(
    'Calc may classify a referenced formula as type 8',
  );
  await expect(confirmImport).toBeVisible();
  expect(await currentWorkbook(page)).toEqual(before);
  await report.getByRole('button', { name: 'Close dialog' }).click();
  await expect(report).toBeHidden();
  expect(await currentWorkbook(page)).toEqual(before);

  await input.setInputFiles({ name: 'broken.xlsx', mimeType, buffer: Buffer.from([80, 75, 3, 4]) });
  await expect(page.locator('#notice')).toContainText('Invalid ZIP');
  expect(await currentWorkbook(page)).toEqual(before);

  await inputSource();
  await confirmImport.click();
  await expect(page.getByRole('tab', { name: 'Other', exact: true })).toBeVisible();
  const initial = {
    names: ['Data', 'Other'],
    values: [
      ['0001', 42, true, 45293, 0.125, 50],
      ['你好\nsecond line', 8, 'Source', null, null, null],
    ],
    typeResult: [[4]],
    crossSheet: [[84]],
    formulas: [['SUM(B1:B2)', 'TYPE(C1)'], ['Data!B1*2']],
    merges: [{ startRow: 2, endRow: 3, startColumn: 0, endColumn: 2 }],
    note: [['Public note']],
    link: 'https://example.com/source',
  };
  expect(await inspectFile(page)).toEqual(initial);
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  const address = page.getByRole('textbox', { name: 'Cell address' });
  await address.fill('B1');
  await address.press('Enter');
  const formulaBar = page.getByRole('combobox', { name: 'Formula bar' });
  await expect(formulaBar).toHaveValue('42');
  const initialRevision = (await currentWorkbook(page)).revision;
  await formulaBar.fill('43');
  await formulaBar.press('Enter');
  const edited = {
    ...initial,
    values: [['0001', 43, true, 45293, 0.125, 51], initial.values[1]],
    crossSheet: [[86]],
  };
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().revision))
    .toBeGreaterThan(initialRevision);
  expect(await inspectFile(page)).toEqual(edited);

  const savedImport = await currentWorkbook(page);
  const importedName = await page.locator('#document-name').inputValue();
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await currentWorkbook(page)).toEqual(savedImport);
  await expect(page.locator('#document-name')).toHaveValue(importedName);

  const downloads: string[] = [];
  page.on('download', (download) => downloads.push(download.suggestedFilename()));
  await page.locator('#export-xlsx').click();
  await expect(report).toContainText('Rich text flattened to plain text');
  expect(downloads).toEqual([]);
  const downloaded = page.waitForEvent('download');
  await report.getByRole('button', { name: 'Download converted XLSX' }).click();
  const download = await downloaded;
  const output = testInfo.outputPath('reviewed.xlsx');
  await download.saveAs(output);
  const bytes = await readFile(output);
  const {
    Sheets: { Data, Other },
  } = XLSX.read(bytes, { type: 'buffer', cellNF: true });
  expect(Data.A1).toMatchObject({ t: 's', v: '0001' });
  expect(Data.C1).toMatchObject({ t: 'b', v: true });
  expect(Data.D1).toMatchObject({ t: 'n', v: 45293 });
  expect(Data['!merges']).toEqual([{ s: { r: 2, c: 0 }, e: { r: 2, c: 1 } }]);
  expect(Data.F1.f).toBe('SUM(B1:B2)');
  expect(Data.G1.f).toBe('TYPE(C1)');
  expect(Other.A1.f).toBe('Data!B1*2');

  const editedId = (await currentWorkbook(page)).id;
  await input.setInputFiles({ name: 'reviewed.xlsx', mimeType, buffer: bytes });
  await expect(report.locator('li', { hasText: 'Data: G1:' })).toContainText(
    'Calc may classify a referenced formula as type 8',
  );
  await confirmImport.click();
  await expect
    .poll(() => page.evaluate(() => window.opensheet.getWorkbook().id))
    .not.toBe(editedId);
  await expect(page.getByRole('button', { name: 'Import file', exact: true })).toBeEnabled();
  expect(await inspectFile(page)).toEqual(edited);
  expect(
    createHash('sha256')
      .update(await readFile(sourceURL))
      .digest('hex'),
  ).toBe(sourceHash);
});

test('reviews and reopens the local XLSX saved by LibreOffice', async ({ page }) => {
  const directory = new URL(
    '../../benchmarks/local-file-review-reader-2026-12-03/',
    import.meta.url,
  );
  const name = 'calc-saved.xlsx';
  const [buffer, evidence] = await Promise.all([
    readFile(new URL(name, directory)),
    readFile(new URL('report.json', directory), 'utf8'),
  ]);
  expect(createHash('sha256').update(buffer).digest('hex')).toBe(
    JSON.parse(evidence).artifacts[name].sha256,
  );
  expect(XLSX.read(buffer).Sheets.Data.G1).toMatchObject({ f: 'TYPE(C1)', v: 8 });
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await currentWorkbook(page);
  await page.locator('#file').setInputFiles({ name, mimeType, buffer });
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  await expect(report.locator('li', { hasText: 'Data: G1:' })).toContainText(
    'Calc may classify a referenced formula as type 8',
  );
  expect(await currentWorkbook(page)).toEqual(before);
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');

  const inspectCalcSave = async () => ({
    ...(await inspectFile(page)),
    details: await page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      const [sheet] = book.getSheets();
      const { rows, rowOrder } = book.sheetData(sheet.id);
      return {
        booleanFormula: await sheet.range('C1').getFormulas(),
        typeDisplay: await sheet.range('G1').getDisplayValues(),
        titles: await sheet.range('A3:A4').getValues(),
        hiddenRow: rows[rowOrder[3]]?.hidden,
      };
    }),
  });
  const expected = {
    names: ['Data', 'Other'],
    values: [
      ['0001', 43, true, 45293, 0.125, 51],
      ['你好\nsecond line', 8, 'Source', null, null, null],
    ],
    typeResult: [[4]],
    crossSheet: [[86]],
    formulas: [['SUM(B1:B2)', 'TYPE(C1)'], ['Data!B1*2']],
    merges: [{ startRow: 2, endRow: 3, startColumn: 0, endColumn: 2 }],
    note: [['Public note']],
    link: 'https://example.com/source',
    details: {
      booleanFormula: [['TRUE()']],
      typeDisplay: [['4']],
      titles: [['Merged title'], ['Hidden row']],
      hiddenRow: true,
    },
  };
  expect(await inspectCalcSave()).toEqual(expected);
  const imported = await currentWorkbook(page);
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await currentWorkbook(page)).toEqual(imported);
  expect(await inspectCalcSave()).toEqual(expected);

  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[0]
      .range('B1')
      .setValues([[44]]);
  });
  const edited = await inspectCalcSave();
  expect(edited.values[0]).toEqual(['0001', 44, true, 45293, 0.125, 52]);
  expect(edited.crossSheet).toEqual([[88]]);
  expect(edited.details.typeDisplay).toEqual([['4']]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect(await inspectCalcSave()).toEqual(expected);

  const classifications = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [data, other] = book.getSheets();
    const errorType = other.range('A2');
    await errorType.setFormulas([['ERROR.TYPE(1/(Data!B1-44))']]);
    const before = await errorType.getValues();
    await data.range('B1').setValues([[44]]);
    const edited = await errorType.getValues();
    await book.undo();
    const undone = await errorType.getValues();
    await book.redo();
    const redone = await errorType.getValues();
    return { before, edited, undone, redone };
  });
  expect(classifications).toEqual({
    before: [[{ error: '#N/A' }]],
    edited: [[2]],
    undone: [[{ error: '#N/A' }]],
    redone: [[2]],
  });
});

test('cancels a pending XLSX read, ignores late results and can retry the same file', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await currentWorkbook(page);
  const cancel = page.getByRole('button', { name: 'Cancel import', exact: true });
  const open = page.getByRole('button', { name: 'Import file', exact: true });
  await expect(cancel).toBeHidden();
  await page.evaluate(() => {
    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(url: URL | string, options?: WorkerOptions) {
        super(url, options);
        if (!String(url).includes('file.worker')) return;
        window.Worker = NativeWorker;
        const terminate = this.terminate.bind(this);
        const post = this.postMessage.bind(this);
        this.postMessage = (
          message: unknown,
          options?: Transferable[] | StructuredSerializeOptions,
        ) => {
          const deliver = this.onmessage?.bind(this);
          if (!deliver) throw new Error('File Worker message handler was not installed');
          this.onmessage = null;
          const terminateCount = { value: 0 };
          this.terminate = () => {
            terminateCount.value++;
            terminate();
          };
          this.addEventListener(
            'message',
            (parsed) => {
              Object.assign(window, {
                deliverLateImport: () => deliver(parsed),
                heldImportConverted: !!parsed.data.file && !parsed.data.error,
                terminateCount,
              });
            },
            { once: true },
          );
          if (Array.isArray(options)) post(message, options);
          else post(message, options);
        };
      }
    };
  });
  const selectFile = () => page.locator('#file').setInputFiles(fileURLToPath(sourceURL));
  await selectFile();
  await expect(cancel).toBeVisible();
  await expect.poll(() => page.evaluate(() => 'deliverLateImport' in window)).toBe(true);
  expect(await page.evaluate(() => (window as any).heldImportConverted)).toBe(true);
  await cancel.focus();
  await cancel.press('Enter');
  await expect(cancel).toBeHidden();
  await expect(open).toBeFocused();
  await expect(page.locator('#notice')).toContainText('Import cancelled.');
  expect(await page.evaluate(() => (window as any).terminateCount.value)).toBe(1);
  await page.evaluate(() => (window as any).deliverLateImport());
  await expect(page.getByRole('dialog', { name: 'Compatibility report' })).toBeHidden();
  expect(await currentWorkbook(page)).toEqual(before);
  await expect(page.locator('#file')).toHaveValue('');
  await selectFile();
  await page.getByRole('button', { name: 'Import converted workbook' }).click();
  await expect(page.getByRole('tab', { name: 'Other', exact: true })).toBeVisible();
  await expect(cancel).toBeHidden();
});

for (const failure of ['startup', 'message'] as const) {
  test(`XLSX Worker ${failure} failure preserves the workbook and allows retry`, async ({
    page,
  }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const before = await currentWorkbook(page);
    const errors: Error[] = [];
    page.on('pageerror', (error) => errors.push(error));
    await page.evaluate((failure) => {
      const NativeWorker = window.Worker;
      window.Worker = class extends NativeWorker {
        constructor(url: URL | string, options?: WorkerOptions) {
          if (String(url).includes('file.worker')) {
            window.Worker = NativeWorker;
            if (failure === 'startup')
              throw new DOMException('File Worker denied', 'SecurityError');
          }
          super(url, options);
          if (!String(url).includes('file.worker')) return;
          const terminate = this.terminate.bind(this);
          this.terminate = () => {
            Object.assign(window, { failedImportWorkerTerminated: true });
            terminate();
          };
          this.postMessage = () => this.dispatchEvent(new MessageEvent('messageerror'));
        }
      };
    }, failure);
    const file = { name: sourceName, mimeType, buffer: await readFile(sourceURL) };
    const input = page.locator('#file');
    await input.setInputFiles(file);
    await expect(page.locator('#notice')).toHaveText(
      failure === 'startup'
        ? 'Could not start the file reader.'
        : 'Could not receive the converted file.',
    );
    await expect(page.getByRole('button', { name: 'Import file', exact: true })).toBeEnabled();
    await expect(page.getByRole('button', { name: 'Cancel import', exact: true })).toBeHidden();
    await expect(input).toHaveValue('');
    if (failure === 'message')
      expect(await page.evaluate(() => (window as any).failedImportWorkerTerminated)).toBe(true);
    expect(await currentWorkbook(page)).toEqual(before);
    expect(errors).toEqual([]);
    await input.setInputFiles(file);
    const report = page.getByRole('dialog', { name: 'Compatibility report' });
    await report.getByRole('button', { name: 'Import converted workbook' }).click();
    await expect(page.getByRole('tab', { name: 'Other', exact: true })).toBeVisible();
  });
}

for (const [format, cleanupFails, changeScene] of [
  ['XLSX', false, false],
  ['CSV', false, false],
  ['XLSX', true, false],
  ['XLSX', false, true],
  ['XLSX', true, true],
] as const) {
  const outcome = cleanupFails ? 'reports failed cleanup' : 'cleans up storage';
  const trigger = changeScene ? ' by changing scenes' : '';
  test(`cancels ${format} workbook preparation${trigger} and ${outcome}`, async ({ page }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const before = await currentWorkbook(page);
    if (cleanupFails) {
      await page.route(engineWorkerRoute, async (route) => {
        const response = await route.fetch();
        await route.fulfill({
          response,
          body:
            (await response.text()) +
            `
let rejectCandidateDelete = false;
const candidateMessage = self.onmessage;
self.onmessage = function (event) {
  if (event.data.method === 'open') rejectCandidateDelete = event.data.testRejectCandidateDelete === true;
  return candidateMessage.call(this, event);
};
const deleteImportRecord = IDBObjectStore.prototype.delete;
IDBObjectStore.prototype.delete = function (key) {
  if (rejectCandidateDelete && this.name === 'records' && this.transaction.objectStoreNames.contains('heads') &&
      this.transaction.objectStoreNames.contains('scratch') && key instanceof IDBKeyRange) {
    throw new DOMException('Injected candidate deletion failure', 'UnknownError');
  }
  return deleteImportRecord.call(this, key);
};`,
        });
      });
    }
    await holdConvertedCandidate(page, cleanupFails);
    const importFile = async () => {
      const input = page.locator('#file');
      if (format === 'XLSX') {
        await input.setInputFiles(fileURLToPath(sourceURL));
        await page.getByRole('button', { name: 'Import converted workbook' }).press('Enter');
      } else {
        await input.setInputFiles({
          name: 'example.csv',
          mimeType: 'text/csv',
          buffer: Buffer.from('Product,Quantity\nPens,2\n'),
        });
      }
    };
    await importFile();
    const prepared = await page.waitForFunction(
      () => (window as Window & { preparedImport?: { id: string } }).preparedImport?.id,
    );
    const candidateId = await prepared.jsonValue();
    if (!candidateId) throw new Error('Import candidate was not observed');
    const cancel = page.getByRole('button', { name: 'Cancel import', exact: true });
    const open = page.getByRole('button', { name: 'Import file', exact: true });
    await expect(cancel).toBeVisible();
    if (format === 'XLSX') await expect(cancel).toBeFocused();
    const preparedCounts = await storedCandidateCounts(page, candidateId);
    expect(preparedCounts[0]).toBe(1);
    expect(preparedCounts[1]).toBeGreaterThan(0);
    expect(await currentWorkbook(page)).toEqual(before);
    const scene = page.getByRole('combobox', { name: 'Choose demo' });
    if (changeScene) {
      await scene.selectOption('sales');
      await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
      await expect(scene).toBeEnabled();
      await expect(open).toBeEnabled();
      await scene.focus();
    } else {
      await cancel.press('Enter');
      await expect(page.getByRole('button', { name: 'Cancelling…' })).toBeDisabled();
    }
    const current = changeScene ? await currentWorkbook(page) : before;
    if (changeScene) expect(current.id).not.toBe(before.id);
    await page.evaluate(() => {
      (window as Window & { preparedImport?: { release: () => void } }).preparedImport?.release();
    });
    const notice = page.locator('#notice');
    if (cleanupFails)
      await expect(notice).toHaveText(
        `Import cancelled. Temporary workbook ${candidateId} may remain in local storage because cleanup failed.`,
      );
    else if (!changeScene) await expect(notice).toHaveText('Import cancelled.');
    await expect(cancel).toBeHidden();
    await expect(changeScene ? scene : open).toBeFocused();
    await expect
      .poll(() => storedCandidateCounts(page, candidateId))
      .toEqual(cleanupFails ? preparedCounts : [0, 0, 0, 0]);
    await expect
      .poll(() =>
        page.evaluate(
          async (id) =>
            (await navigator.locks.query()).held?.some(
              (lock) => lock.name === `opensheet:opensheet:${id}`,
            ),
          candidateId,
        ),
      )
      .toBe(false);
    if (changeScene && !cleanupFails) await expect(notice).toBeHidden();
    expect(
      await page.evaluate(async (id) => {
        const path = '/src/scene-references.ts';
        const { isPendingWorkbookCandidate } = await import(/* @vite-ignore */ path);
        return isPendingWorkbookCandidate(id);
      }, candidateId),
    ).toBe(cleanupFails);
    expect(await currentWorkbook(page)).toEqual(current);
    await page.evaluate((id) => window.opensheet.open(id), current.id);
    expect(await currentWorkbook(page)).toEqual(current);
    await importFile();
    await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');
    await expect(open).toBeEnabled();
    expect((await currentWorkbook(page)).id).not.toBe(current.id);
  });
}

test('a published converted workbook remains saved while attachment finishes', async ({
  page,
  context,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await currentWorkbook(page);
  await page.evaluate(() => {
    const app = window.opensheet;
    const attach = app.attachWorkbook.bind(app);
    app.attachWorkbook = async (...args) => {
      await attach(...args);
      await new Promise<void>((resolve) =>
        Object.assign(window, { finishConvertedImport: resolve }),
      );
    };
  });
  await page.locator('#file').setInputFiles(fileURLToPath(sourceURL));
  await page.getByRole('button', { name: 'Import converted workbook' }).click();
  await page.waitForFunction(() => 'finishConvertedImport' in window);
  const imported = await currentWorkbook(page);
  expect(imported.id).not.toBe(before.id);
  await expect(page.getByRole('button', { name: 'Cancel import', exact: true })).toBeHidden();
  await expect(page.locator('#import')).toBeDisabled();
  const reader = await context.newPage();
  await reader.goto('/#budget');
  await expect(reader.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await currentWorkbook(reader)).toEqual(imported);
  await reader.close();
  await page.bringToFront();
  await page.evaluate(() => {
    (window as Window & { finishConvertedImport?: () => void }).finishConvertedImport?.();
  });
  await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');
  await expect(page.getByRole('button', { name: 'Import file', exact: true })).toBeFocused();
  expect(await currentWorkbook(page)).toEqual(imported);
  await expect(page.locator('#notice')).not.toHaveText('Import cancelled.');
});

const csvInput = {
  name: 'example.csv',
  mimeType: 'text/csv',
  buffer: Buffer.from('Product,Quantity\nPens,2\n'),
};

test('a converted import cannot overwrite a newer scene reference', async ({ page, context }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await currentWorkbook(page);
  await holdConvertedCandidate(page);
  await page.locator('#file').setInputFiles(csvInput);
  const prepared = await page.waitForFunction(
    () => (window as Window & { preparedImport?: { id: string } }).preparedImport?.id,
  );
  const candidateId = await prepared.jsonValue();
  if (!candidateId) throw new Error('Import candidate was not observed');

  const other = await context.newPage();
  await other.goto('/#budget');
  await expect(other.locator('#take-write-lock')).toBeVisible();
  other.once('dialog', (dialog) => dialog.accept());
  const reset = other.getByRole('button', { name: 'Reset demo' });
  await reset.click();
  await expect(reset).toBeEnabled();
  const replacement = await currentWorkbook(other);
  expect(replacement.id).not.toBe(before.id);

  await page.evaluate(() => {
    (window as Window & { preparedImport?: { release: () => void } }).preparedImport?.release();
  });
  await expect(page.locator('#notice')).toContainText('Saved scene changed during import', {
    ignoreCase: true,
  });
  expect(await currentWorkbook(page)).toEqual(before);
  expect(await storedCandidateCounts(page, candidateId)).toEqual([0, 0, 0, 0]);
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await currentWorkbook(page)).toEqual(replacement);
});

test('a read-only scene cannot replace the writer’s workbook with a converted file', async ({
  page,
  context,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const before = await currentWorkbook(page);
  const reader = await context.newPage();
  await reader.goto('/#budget');
  await expect(reader.locator('#take-write-lock')).toBeVisible();
  await reader.locator('#file').setInputFiles(csvInput);
  await expect(reader.locator('#notice')).toContainText('Workbook is read only');
  await reader.reload();
  await expect(reader.locator('#scene-title')).toHaveText('Budget Simulator');
  expect(await currentWorkbook(reader)).toEqual(before);
  expect(await currentWorkbook(page)).toEqual(before);
});

test('a converted file stays in the dedicated Performance Lab workbook after reload', async ({
  page,
}) => {
  await page.goto('/#performance');
  await expect(page.locator('#scene-title')).toHaveText('Performance Lab');
  const before = await currentWorkbook(page);
  await page.locator('#file').setInputFiles(csvInput);
  await expect(page.locator('#save-state')).toHaveText('Imported locally · Saved');
  const imported = await currentWorkbook(page);
  expect(imported.id).toBe(before.id);
  expect(imported.revision).toBe(before.revision + 1);
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Performance Lab');
  expect(await currentWorkbook(page)).toEqual(imported);
  await expect(page.locator('#document-name')).toHaveValue('example');
});

for (const boundary of ['browser quota', 'OpenSheet limit'] as const) {
  test(`an XLSX import at the ${boundary} retains the previous workbook and offers a retry`, async ({
    page,
  }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    await page.evaluate(async () => {
      await window.opensheet
        .getWorkbook()
        .getSheets()[0]
        .range('A1')
        .setValues([['Keep this edit']]);
    });
    const before = await currentWorkbook(page);
    await page.route(engineWorkerRoute, async (route) => {
      const response = await route.fetch();
      const inject = `
let rejectImportWrites = false;
const putForImport = IDBObjectStore.prototype.put;
IDBObjectStore.prototype.put = function (...args) {
  if (rejectImportWrites && this.name === 'heads') {
    throw new DOMException('Injected disk quota', 'QuotaExceededError');
  }
  return putForImport.apply(this, args);
};
const openForImport = self.onmessage;
self.onmessage = function (event) {
  const { method, args, importFault } = event.data;
  if (method === 'open') {
    if (importFault === 'OpenSheet limit') args[2].budgetBytes = 256;
    rejectImportWrites = importFault === 'browser quota';
  }
  return openForImport.call(this, event);
};`;
      await route.fulfill({ response, body: (await response.text()) + inject });
    });
    await page.evaluate((importFault) => {
      const { postMessage } = Worker.prototype;
      Worker.prototype.postMessage = function (message, options) {
        if (message?.method === 'open') {
          Worker.prototype.postMessage = postMessage;
          Object.assign(window, { failedImportId: message.args[0] });
          message = { ...message, importFault };
        }
        return Reflect.apply(postMessage, this, [message, options]);
      };
    }, boundary);
    const importSource = async () => {
      await page.locator('#file').setInputFiles(fileURLToPath(sourceURL));
      await page.getByRole('button', { name: 'Import converted workbook' }).click();
    };
    await importSource();
    await expect(page.locator('#notice')).toContainText(
      boundary === 'browser quota'
        ? 'There is not enough browser storage for this import. Free up space or try a smaller workbook.'
        : 'This import exceeds the OpenSheet storage limit. Try a smaller workbook.',
    );
    await expect(page.getByRole('button', { name: 'Import file', exact: true })).toBeEnabled();
    expect(await currentWorkbook(page)).toEqual(before);
    const candidateId = await page.evaluate(
      () => (window as Window & { failedImportId?: string }).failedImportId,
    );
    if (!candidateId) throw new Error('Import candidate was not observed');
    expect(await storedCandidateCounts(page, candidateId)).toEqual([0, 0, 0, 0]);
    await page.evaluate((id) => window.opensheet.open(id), before.id);
    expect(await currentWorkbook(page)).toEqual(before);
    await importSource();
    await expect(page.getByRole('tab', { name: 'Other', exact: true })).toBeVisible();
  });
}

test('reports only the formatted text runs in a mixed inline-text XLSX', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const source = new URL(
    '../../benchmarks/xlsx-text-runs-reader-2026-12-03/source.xlsx',
    import.meta.url,
  );
  await page.locator('#file').setInputFiles(fileURLToPath(source));
  const report = page.getByRole('dialog', { name: 'Compatibility report' });
  const warning = report.locator('li', { hasText: 'Rich text flattened to plain text' });
  await expect(warning).toHaveCount(1);
  await expect(warning).toContainText('Text: A3:');
  await report.getByRole('button', { name: 'Import converted workbook' }).click();
  const text = page.getByRole('tab', { name: 'Text', exact: true });
  await expect(text).toBeVisible();
  await page.reload();
  await expect(text).toBeVisible();
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:A5').getValues(),
    ),
  ).toEqual([
    ['ordinary <r> & text'],
    [' leading\ntrailing '],
    ['plain bold'],
    ['italic and text'],
    ['display <span> not markup'],
  ]);
});
