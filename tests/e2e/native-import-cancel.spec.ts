import { expect, test, type Page } from '@playwright/test';

function workbookState(page: Page) {
  return page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.getSheets()[0];
    return {
      id: book.id,
      revision: book.revision,
      name: sheet.name,
      value: await sheet.range('A1').getValues(),
    };
  });
}

for (const format of ['json', 'binary'] as const) {
  for (const boundary of ['reading', 'committed'] as const) {
    test(`native ${format} cancellation resolves according to the ${boundary} import`, async ({
      page,
    }) => {
      const stalledType = 'application/x-opensheet-stalled-import';
      if (boundary === 'reading') {
        await page.route(/^https?:\/\/.*\/engine\.worker\.js(?:\?.*)?$/, async (route) => {
          const response = await route.fetch();
          await route.fulfill({
            response,
            body:
              (await response.text()) +
              `
const originalBlobStream = Blob.prototype.stream;
Blob.prototype.stream = function () {
  if (this.type !== ${JSON.stringify(stalledType)}) return originalBlobStream.call(this);
  return new ReadableStream({
    pull() { postMessage({ testImportReading: true }); return new Promise(() => {}); }
  });
};`,
          });
        });
      }
      await page.goto('/#budget');
      await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
      const bytes = await page.evaluate(
        async ({ format, boundary }) => {
          const book = window.opensheet.getWorkbook();
          const sheet = book.getSheets()[0];
          await book.renameSheet(sheet.id, 'Imported data');
          await sheet.range('A1').setValues([['Imported value']]);
          const chunks: BlobPart[] = [];
          if (format === 'json') chunks.push(JSON.stringify(await book.toJSON()));
          else for await (const chunk of book.streamBinary()) chunks.push(Uint8Array.from(chunk));
          await book.renameSheet(sheet.id, 'Original data');
          await sheet.range('A1').setValues([['Original value']]);
          const worker = (book as unknown as { worker: Worker }).worker;
          if (boundary === 'reading') {
            worker.addEventListener('message', (event) => {
              if (event.data.testImportReading) Object.assign(window, { importBoundary: true });
            });
          } else {
            const handler = worker.onmessage!;
            const postMessage = worker.postMessage;
            const method = format === 'json' ? 'importJSON' : 'importBinary';
            let requestId: number | undefined;
            worker.postMessage = function (message, options) {
              if (message?.method === method) requestId = message.id;
              return Reflect.apply(postMessage, this, [message, options]);
            };
            worker.onmessage = (event) => {
              if (requestId !== undefined && event.data.id === requestId && !event.data.error) {
                worker.onmessage = handler;
                worker.postMessage = postMessage;
                Object.assign(window, {
                  importBoundary: true,
                  deliverImport: () => handler.call(worker, event),
                });
              } else handler.call(worker, event);
            };
          }
          return Array.from(new Uint8Array(await new Blob(chunks).arrayBuffer()));
        },
        { format, boundary },
      );
      const before = await workbookState(page);
      const name = format === 'json' ? 'backup.opensheet.json' : 'backup.opensheet';
      const upload = (mimeType: string) =>
        page.locator('#file').setInputFiles({ name, mimeType, buffer: Buffer.from(bytes) });
      const cancel = page.getByRole('button', { name: 'Cancel import', exact: true });
      const open = page.getByRole('button', { name: 'Import file', exact: true });
      const saveState = page.locator('#save-state');
      await upload(boundary === 'reading' ? stalledType : 'application/octet-stream');
      await expect(cancel).toBeVisible();
      await page.waitForFunction(() => 'importBoundary' in window);
      await cancel.press('Enter');
      if (boundary === 'reading') {
        await expect(page.locator('#notice')).toHaveText('Import cancelled.');
        await expect(saveState).toHaveText('Saved locally');
        await expect(open).toBeFocused();
        expect(await workbookState(page)).toEqual(before);
        await upload('application/octet-stream');
      } else {
        await expect(page.getByRole('button', { name: 'Cancelling…' })).toBeDisabled();
        await page.evaluate(() =>
          (window as unknown as { deliverImport: () => void }).deliverImport(),
        );
      }
      await expect(saveState).toHaveText('Imported locally · Saved');
      await expect(cancel).toBeHidden();
      await expect(open).toBeEnabled();
      await expect(page.getByRole('grid', { name: 'Spreadsheet' })).toHaveAttribute(
        'aria-readonly',
        'false',
      );
      await expect(page.getByRole('tab', { name: 'Imported data', exact: true })).toBeVisible();
      expect(await workbookState(page)).toEqual({
        id: before.id,
        revision: before.revision + 1,
        name: 'Imported data',
        value: [['Imported value']],
      });
    });
  }
}
