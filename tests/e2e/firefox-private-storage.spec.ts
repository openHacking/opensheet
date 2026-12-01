import { expect, firefox, test, type BrowserContext, type Page } from '@playwright/test';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

test('Firefox private browsing keeps edits through reload and discards them at session end', async ({
  browserName,
  baseURL,
}, testInfo) => {
  test.skip(browserName !== 'firefox', 'Uses the Firefox private window startup flag');
  test.setTimeout(90_000);
  const profile = await mkdtemp(join(tmpdir(), 'opensheet-firefox-profile-'));
  const backupPath = testInfo.outputPath('private-workbook.opensheet.json');
  const cell = 'L40';
  const regularValue = 'regular session';
  const privateValue = 'private session';
  const open = async (privateBrowsing: boolean) => {
    const context = await firefox.launchPersistentContext(profile, {
      baseURL,
      ...(privateBrowsing && {
        args: ['-private-window', 'about:privatebrowsing'],
        ignoreDefaultArgs: ['about:blank'],
      }),
    });
    try {
      const page = context.pages()[0] ?? (await context.newPage());
      if (privateBrowsing) await expect(page).toHaveURL('about:privatebrowsing');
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
    const download = privateSession.page.waitForEvent('download');
    await privateSession.page.getByRole('button', { name: 'Export JSON' }).click();
    await (await download).saveAs(backupPath);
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
