import { chromium, expect, firefox, test, type BrowserContext, type Page } from '@playwright/test';
import { copyFile, mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

test('private browsing keeps edits through reload and discards them at session end', async ({
  browserName,
  baseURL,
}, testInfo) => {
  test.skip(browserName === 'webkit', 'Requires a browser with a private-window startup flag');
  test.setTimeout(90_000);
  const backupPath = testInfo.outputPath('private-workbook.opensheet.json');
  const downloadsPath = testInfo.outputPath('downloads');
  const profile = await mkdtemp(join(tmpdir(), `opensheet-${browserName}-profile-`));
  const cell = 'L40';
  const regularValue = 'regular session';
  const privateValue = 'private session';
  const open = async (privateBrowsing: boolean) => {
    const context =
      browserName === 'chromium'
        ? await chromium.launchPersistentContext(profile, {
            baseURL,
            channel: 'chromium',
            downloadsPath,
            args: privateBrowsing ? ['--incognito'] : [],
          })
        : await firefox.launchPersistentContext(profile, {
            baseURL,
            ...(privateBrowsing && {
              args: ['-private-window', 'about:privatebrowsing'],
              ignoreDefaultArgs: ['about:blank'],
            }),
          });
    try {
      const page = context.pages()[0] ?? (await context.newPage());
      if (privateBrowsing && browserName === 'firefox')
        await expect(page).toHaveURL('about:privatebrowsing');
      await page.goto('/#budget');
      await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
      return { context, page };
    } catch (error) {
      await context.close();
      throw error;
    }
  };
  const read = (page: Page) =>
    page.evaluate(async (address) => {
      const book = window.opensheet.getWorkbook();
      const [[value]] = await book.getSheets()[0].range(address).getValues();
      return { id: book.id, value };
    }, cell);
  const write = (page: Page, value: string) =>
    page.evaluate(
      ({ address, value }) =>
        window.opensheet
          .getWorkbook()
          .getSheets()[0]
          .range(address)
          .setValues([[value]]),
      { address: cell, value },
    );
  let context: BrowserContext | undefined;
  try {
    const regular = await open(false);
    context = regular.context;
    await write(regular.page, regularValue);
    const savedRegular = await read(regular.page);
    expect(savedRegular.value).toBe(regularValue);
    await context.close();

    const privateSession = await open(true);
    context = privateSession.context;
    expect((await read(privateSession.page)).id).not.toBe(savedRegular.id);
    expect((await read(privateSession.page)).value).toBeNull();
    await write(privateSession.page, privateValue);
    const savedPrivate = await read(privateSession.page);
    expect(savedPrivate.value).toBe(privateValue);
    await privateSession.page.reload();
    await expect(privateSession.page.locator('#scene-title')).toHaveText('Budget Simulator');
    expect(await read(privateSession.page)).toEqual(savedPrivate);
    if (browserName === 'chromium') {
      // Target the incognito window rather than Playwright's default download context.
      const session = await context.newCDPSession(privateSession.page);
      try {
        await session.send('Page.setDownloadBehavior', {
          behavior: 'allow',
          downloadPath: downloadsPath,
        });
      } finally {
        await session.detach();
      }
    }
    const download = privateSession.page.waitForEvent('download');
    await privateSession.page.getByRole('button', { name: 'Export JSON' }).click();
    const backup = await download;
    if (browserName === 'chromium') {
      expect(await backup.failure()).toBeNull();
      await copyFile(join(downloadsPath, backup.suggestedFilename()), backupPath);
    } else await backup.saveAs(backupPath);
    await context.close();

    const nextPrivate = await open(true);
    context = nextPrivate.context;
    const blank = await read(nextPrivate.page);
    expect(blank.id).not.toBe(savedPrivate.id);
    expect(blank.value).toBeNull();
    await nextPrivate.page.locator('#file').setInputFiles(backupPath);
    await expect(nextPrivate.page.locator('#save-state')).toHaveText('Imported locally · Saved');
    expect(await read(nextPrivate.page)).toEqual({ id: blank.id, value: privateValue });
    await context.close();

    const nextRegular = await open(false);
    context = nextRegular.context;
    expect(await read(nextRegular.page)).toEqual(savedRegular);
  } finally {
    await context?.close();
    await rm(profile, { recursive: true, force: true });
  }
});
