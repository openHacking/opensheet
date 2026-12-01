import { expect, type Frame, type Page } from '@playwright/test';
import { test as base } from './scene-reference-fixture.js';
import { once } from 'node:events';
import { createServer } from 'node:http';

const test = base.extend<{ hostURL: string }>({
  hostURL: async ({ baseURL }, use) => {
    const workbookURL = new URL('/#budget', baseURL);
    const server = createServer((_request, response) => {
      response.writeHead(200, { 'content-type': 'text/html; charset=utf-8' });
      response.end(
        `<!doctype html><iframe name="embedded-workbook" title="Workbook" width="1000" height="700" src="${workbookURL.href}"></iframe>`,
      );
    });
    server.listen(0, 'localhost');
    await once(server, 'listening');
    const address = server.address();
    if (!address || typeof address === 'string') throw new Error('Missing local fixture address');
    try {
      await use(`http://localhost:${address.port}/`);
    } finally {
      server.close();
      server.closeAllConnections();
    }
  },
});

test.describe.configure({ timeout: 180_000 });

test.use({
  launchOptions: async ({ browserName }, use) => {
    if (browserName === 'chromium') {
      // Playwright's Chromium defaults disable storage partitioning in automation.
      await use({
        args: [
          '--disable-features=PaintHolding',
          '--enable-features=ThirdPartyStoragePartitioning',
        ],
      });
    } else if (browserName === 'firefox') {
      // nsICookieService.BEHAVIOR_PARTITION_FOREIGN.
      await use({ firefoxUserPrefs: { 'network.cookie.cookieBehavior': 5 } });
    } else await use({});
  },
});

for (const legacy of [false, true]) {
  test(`cross-site embedding preserves direct workbook storage with ${legacy ? 'a legacy reference' : 'an IndexedDB reference'}`, async ({
    page,
    context,
    baseURL,
    hostURL,
    browserName,
  }) => {
    const workbookURL = new URL('/#budget', baseURL);
    const read = (surface: Page | Frame) =>
      surface.evaluate(async () => {
        const book = window.opensheet.getWorkbook();
        return {
          id: book.id,
          revision: book.revision,
          reference: await window.sceneReferences.read('budget'),
          writable: !book.isReadOnly,
          values: await book.getSheets()[0].range('L40').getValues(),
        };
      });
    const write = (surface: Page | Frame, value: string) =>
      surface.evaluate(async (text) => {
        await window.opensheet
          .getWorkbook()
          .getSheets()[0]
          .range('L40')
          .setValues([[text]]);
      }, value);

    await page.goto(workbookURL.href, { waitUntil: 'commit' });
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 60_000 });
    await write(page, 'direct workbook');
    const direct = await read(page);
    expect(direct).toMatchObject({
      reference: direct.id,
      writable: true,
      values: [['direct workbook']],
    });
    if (legacy) {
      await page.evaluate((id) => localStorage.setItem('opensheet.scene.budget', id), direct.id);
    }

    const host = await context.newPage();
    await host.goto(hostURL, { waitUntil: 'commit' });
    const pane = host.frameLocator('iframe');
    const embeddedTitle = pane.locator('#scene-title').filter({ hasText: 'Budget Simulator' });
    const embeddedError = pane.getByRole('heading', { name: 'Unable to open workbook' });
    await expect(embeddedTitle.or(embeddedError)).toBeVisible({ timeout: 30_000 });
    const embeddedFrame = host.frame('embedded-workbook')!;
    const embedding = await embeddedFrame.evaluate(() => ({
      ownOrigin: location.origin,
      referrerOrigin: new URL(document.referrer).origin,
      framed: window !== window.top,
    }));
    expect(embedding).toEqual({
      ownOrigin: workbookURL.origin,
      referrerOrigin: new URL(hostURL).origin,
      framed: true,
    });
    if (await embeddedError.isVisible()) {
      // Some WebKit builds expose the legacy key in a separate IndexedDB partition.
      expect(browserName).toBe('webkit');
      expect(legacy).toBe(true);
      await expect(pane.locator('#startup-recovery-message')).toContainText(
        'Workbook does not exist or is locked',
      );
      expect(await embeddedFrame.evaluate(() => window.sceneReferences.read('budget'))).toBe(
        direct.id,
      );
      const payload = Buffer.from(
        await page.evaluate(async () =>
          JSON.stringify(await window.opensheet.getWorkbook().toJSON()),
        ),
      );
      const backup = {
        name: 'saved.opensheet.json',
        mimeType: 'application/json',
        buffer: payload,
      };
      await pane.locator('#restore-backup-file').setInputFiles(backup);
      await expect(pane.locator('#startup-recovery-message')).toHaveText(
        'Open the workbook directly to restore a backup.',
      );
      await expect(pane.getByRole('button', { name: 'Restore backup' })).toBeHidden();
      await expect(pane.getByRole('button', { name: 'Verify backup' })).toBeEnabled();
      await pane.locator('#verify-backup-file').setInputFiles(backup);
      await expect(pane.locator('#verify-backup-status')).toContainText('Structure verified', {
        timeout: 20_000,
      });
      const link = pane.getByRole('link', { name: 'Open workbook directly' });
      await expect(link).toHaveAttribute('href', workbookURL.href);
      const opened = context.waitForEvent('page');
      await link.click();
      const directPage = await opened;
      await expect(directPage.locator('#scene-title')).toHaveText('Budget Simulator', {
        timeout: 25_000,
      });
      expect(await read(directPage)).toEqual({ ...direct, writable: false });
      expect(await directPage.evaluate(() => window.opener)).toBeNull();
      expect(await read(page)).toEqual(direct);
      return;
    }

    const blank = await read(embeddedFrame);
    expect(blank.id).not.toBe(direct.id);
    expect(blank).toMatchObject({ reference: blank.id, writable: true, values: [[null]] });
    await write(embeddedFrame, 'embedded workbook');
    const embedded = await read(embeddedFrame);
    expect(embedded).toEqual({
      ...blank,
      revision: blank.revision + 1,
      values: [['embedded workbook']],
    });
    expect(await read(page)).toEqual(direct);

    await host.reload({ waitUntil: 'commit' });
    await expect(embeddedTitle).toBeVisible({ timeout: 25_000 });
    expect(await read(host.frame('embedded-workbook')!)).toEqual(embedded);
    await page.reload({ waitUntil: 'commit' });
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 30_000 });
    expect(await read(page)).toEqual(direct);
  });
}
