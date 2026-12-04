import { workbookTool } from './workbook-tools.js';
import { test, expect } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { readForPoll } from './read-for-poll.js';

test('all features is discoverable and its sample remains editable, persistent and resettable', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.getByRole('link', { name: 'Try all features' }).click();
  await expect(page).toHaveURL(/#features$/);
  await expect(page.getByRole('heading', { name: 'All Features' })).toBeVisible();
  await expect(page.getByRole('combobox', { name: 'Choose demo' })).toHaveValue('features');
  await expect(page.getByRole('tab', { name: 'Try features' })).toHaveAttribute(
    'aria-selected',
    'true',
  );

  await page.getByRole('button', { name: 'Rates!B2', exact: true }).click();
  await expect(page.getByRole('tab', { name: 'Rates', exact: true })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  await expect(page.getByRole('textbox', { name: 'Cell address' })).toHaveValue('B2');
  await expect.poll(() => readForPoll(page, 'E2')).toEqual([[91.8]]);
  const formula = page.getByRole('combobox', { name: 'Formula bar' });
  await formula.fill('0');
  await formula.press('Enter');
  await expect.poll(() => readForPoll(page, 'E2')).toEqual([[102]]);

  await page.reload();
  await expect(page.getByRole('heading', { name: 'All Features' })).toBeVisible();
  await page.getByRole('button', { name: 'Rates!B2', exact: true }).click();
  await expect.poll(() => readForPoll(page, 'E2')).toEqual([[102]]);
  await page.getByText('Format, merge and annotate', { exact: true }).click();
  await page.getByRole('button', { name: 'Orders!A2', exact: true }).click();
  await workbookTool(page, 'annotation');
  await expect(page.getByRole('dialog')).toContainText('Note and link');
  await expect(page.getByRole('textbox', { name: 'Cell note', exact: true })).toHaveValue(
    'Bulk discount applies to this order. Change it on Rates.',
  );
  await page.getByRole('button', { name: 'Close dialog' }).click();

  await page.getByRole('tab', { name: 'Code export' }).click();
  await page.getByRole('tab', { name: 'CSV', exact: true }).click();
  await expect(page.locator('#source')).toContainText('Notebook');
  let confirmation: string | undefined;
  page.once('dialog', async (dialog) => {
    confirmation = dialog.message();
    await dialog.accept();
  });
  await page.getByRole('button', { name: 'Reset demo' }).click();
  expect(confirmation).toContain('Download JSON first');
  await expect(page.getByRole('tab', { name: 'Try features' })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  await page.getByRole('button', { name: 'Rates!B2', exact: true }).click();
  await expect.poll(() => readForPoll(page, 'E2')).toEqual([[91.8]]);
});

for (const failure of [false, true]) {
  test(`developer page stays selected when a scene load ${failure ? 'fails' : 'finishes'}`, async ({
    page,
  }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    await page.evaluate((shouldFail) => {
      const app = window.opensheet;
      const attach = app.attachWorkbook.bind(app);
      app.attachWorkbook = async (...args) => {
        await new Promise<void>((resolve) => ((window as any).releaseSceneLoad = resolve));
        if (shouldFail) throw new Error('Injected scene failure');
        return attach(...args);
      };
    }, failure);
    await page.locator('#scene-select').selectOption('sales');
    await expect
      .poll(() => page.evaluate(() => Boolean((window as any).releaseSceneLoad)))
      .toBe(true);
    await expect(page.getByRole('button', { name: 'Reset demo' })).toBeDisabled();
    await page.locator('#nav-api').click();
    await expect(page.locator('#api-page')).toBeVisible();
    await page.evaluate(() => (window as any).releaseSceneLoad());
    if (failure) await expect(page.locator('#notice')).toContainText('Injected scene failure');
    else await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
    await expect(page.locator('#scene-select')).toBeEnabled();
    await expect(page.locator('#reset-demo')).toBeEnabled();
    await expect(page.locator('#api-page')).toBeVisible();
    await expect(page.locator('#spreadsheet-page')).toBeHidden();
    await expect(page).toHaveTitle('API quick start · OpenSheet');
    expect(new URL(page.url()).hash).toBe('#api');
    await page.locator('#api-back').click();
    await expect(page.locator('#scene-title')).toHaveText(
      failure ? 'Budget Simulator' : 'Sales Dashboard',
    );
  });
}

test('reset completion preserves a developer page title and address', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(() => {
    const original = window.opensheet.getWorkbook();
    const prototype = Object.getPrototypeOf(original);
    const ready = prototype.ready;
    prototype.ready = async function () {
      const result = await ready.call(this);
      if (this !== original) {
        prototype.ready = ready;
        await new Promise<void>((resolve) => ((window as any).releaseReset = resolve));
      }
      return result;
    };
  });
  await page.getByRole('button', { name: 'Reset demo' }).click();
  await expect.poll(() => page.evaluate(() => Boolean((window as any).releaseReset))).toBe(true);
  await page.locator('#nav-plugins').click();
  await expect(page.locator('#plugins-page')).toBeVisible();
  await page.evaluate(() => (window as any).releaseReset());
  await expect(page.locator('#reset-demo')).toBeEnabled();
  await expect(page.locator('#plugins-page')).toBeVisible();
  await expect(page).toHaveTitle('Plugin example · OpenSheet');
  expect(new URL(page.url()).hash).toBe('#plugins');
});
test('budget indicators reflect edits and undo', async ({ page }) => {
  await page.goto('/#budget');
  await page.waitForFunction(
    () =>
      !!window.opensheet?.selection.get() && !!document.querySelector('#scene-title')?.textContent,
  );
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await expect(page.locator('.metric strong').first()).toHaveText('$13,097');
  await page.evaluate(
    async () =>
      await window.opensheet
        .getWorkbook()
        .getSheets()[0]
        .range('D2')
        .setValues([[2]]),
  );
  await expect(page.locator('.metric strong').first()).toHaveText('$15,497');
  await page.evaluate(async () => await window.opensheet.getWorkbook().undo());
  await expect(page.locator('.metric strong').first()).toHaveText('$13,097');
});
test('sales chart follows workbook data and resets', async ({ page }) => {
  await page.goto('/#sales');
  await page.waitForFunction(
    () =>
      !!window.opensheet?.selection.get() && !!document.querySelector('#scene-title')?.textContent,
  );
  await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
  await expect(page.locator('.metric strong').first()).toHaveText('$179,400');
  await page.evaluate(
    async () =>
      await window.opensheet
        .getWorkbook()
        .getSheets()[0]
        .range('B2')
        .setValues([[36000]]),
  );
  await expect(page.locator('.metric strong').first()).toHaveText('$197,400');
  await expect(page.locator('.revenue-bar').first()).toHaveAttribute('title', '$36,000');
  page.once('dialog', (dialog) => dialog.accept());
  await page.getByRole('button', { name: 'Reset demo' }).click();
  await expect(page.locator('.metric strong').first()).toHaveText('$179,400');
  await expect(
    page.getByRole('button', { name: 'Σ Sum', exact: true, includeHidden: true }),
  ).toHaveCount(1);
});
test('planner timeline follows dates and completion', async ({ page }) => {
  await page.goto('/#planner');
  await page.waitForFunction(
    () =>
      !!window.opensheet?.selection.get() && !!document.querySelector('#scene-title')?.textContent,
  );
  await expect(page.locator('.timeline-row')).toHaveCount(6);
  await page.evaluate(
    async () =>
      await window.opensheet
        .getWorkbook()
        .getSheets()[0]
        .range('C2:E2')
        .setValues([['2026-10-05', 7, 0.5]]),
  );
  await expect(page.locator('.timeline-row').first()).toContainText('50%');
  await page.evaluate(
    async () =>
      await window.opensheet
        .getWorkbook()
        .getSheets()[0]
        .range('C2')
        .setValues([['invalid']]),
  );
  await expect(page.locator('.timeline-row').first()).toContainText('Enter a valid start date');
});
test('table code updates and downloads a complete export', async ({ page }) => {
  await page.goto('/#code');
  await page.waitForFunction(
    () =>
      !!window.opensheet?.selection.get() && !!document.querySelector('#scene-title')?.textContent,
  );
  await expect(page.getByRole('tab', { name: 'Code export' })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  await expect(page.locator('#source')).toContainText('Baseline');
  await expect(page.locator('#source')).toContainText('\\begin{tabular}{llll}');
  await page.evaluate(
    async () =>
      await window.opensheet
        .getWorkbook()
        .getSheets()[0]
        .range('A2')
        .setValues([['Updated model']]),
  );
  await page.getByRole('tab', { name: 'Markdown', exact: true }).click();
  await expect(page.locator('#source')).toContainText('Updated model');
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Download', exact: false }).last().click();
  const downloaded = await downloading;
  expect(downloaded.suggestedFilename()).toMatch(/^Table[ _]to[ _]Code\.md$/);
  expect(await readFile((await downloaded.path())!, 'utf8')).toContain('Updated model');
});
test('demo selector, history and reload preserve the chosen scene', async ({ page }) => {
  await page.goto('/#sales');
  await page.waitForFunction(
    () =>
      !!window.opensheet?.selection.get() && !!document.querySelector('#scene-title')?.textContent,
  );
  await page.getByRole('combobox', { name: 'Choose demo' }).selectOption('planner');
  await expect(page.locator('#scene-title')).toHaveText('Project Planner');
  await page.goBack();
  await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
  await expect(page.getByRole('combobox', { name: 'Choose demo' })).toHaveValue('sales');
  await page.reload();
  await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
});
test('switching a modified workbook requires an explicit discard', async ({ page }) => {
  await page.goto('/#budget');
  await page.waitForFunction(
    () =>
      !!window.opensheet?.selection.get() && !!document.querySelector('#scene-title')?.textContent,
  );
  await page.evaluate(
    async () =>
      await window.opensheet
        .getWorkbook()
        .getSheets()[0]
        .range('A2')
        .setValues([['Unsaved change']]),
  );
  page.once('dialog', (dialog) => dialog.dismiss());
  await page.getByRole('combobox', { name: 'Choose demo' }).selectOption('sales');
  await expect(page).toHaveURL(/#budget$/);
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await expect(page.getByRole('combobox', { name: 'Choose demo' })).toHaveValue('budget');
  page.once('dialog', (dialog) => dialog.accept());
  await page.getByRole('combobox', { name: 'Choose demo' }).selectOption('sales');
  await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
});
test('desktop workbench fits the viewport and resizes both panes', async ({ page }) => {
  const scenePicker = page.getByRole('combobox', { name: 'Choose demo' });
  for (const viewport of [
    { width: 1280, height: 800 },
    { width: 1440, height: 900 },
  ]) {
    await page.setViewportSize(viewport);
    for (const scene of ['budget', 'sales', 'planner', 'code']) {
      await page.goto(`/#${scene}`);
      // Hash navigation can leave the previous sheet visible while the next scene loads.
      await expect(scenePicker).toHaveValue(scene);
      await expect(scenePicker).toBeEnabled();
      await expect(page.locator('#spreadsheet .os-grid')).toBeVisible();
      await expect(page.locator('.side-panel')).toBeVisible();
      const dimensions = await page.evaluate(() => ({
        width: document.documentElement.scrollWidth,
        height: document.documentElement.scrollHeight,
      }));
      expect(dimensions.width).toBeLessThanOrEqual(viewport.width);
      expect(dimensions.height).toBeLessThanOrEqual(viewport.height);
      for (const selector of ['.workbench', '.document', '.side-panel']) {
        const bounds = await page.locator(selector).boundingBox();
        expect(bounds!.y + bounds!.height).toBeCloseTo(viewport.height, 0);
      }
    }
  }
  const splitter = page.getByRole('separator', { name: 'Resize spreadsheet and results' });
  const before = await page.locator('.document').boundingBox();
  const handle = await splitter.boundingBox();
  await page.mouse.move(handle!.x + handle!.width / 2, handle!.y + handle!.height / 2);
  await page.mouse.down();
  await page.mouse.move(handle!.x - 60, handle!.y + handle!.height / 2, { steps: 4 });
  await page.mouse.up();
  const dragged = await page.locator('.document').boundingBox();
  expect(dragged!.width).toBeLessThan(before!.width);
  await splitter.focus();
  await splitter.press('ArrowRight');
  await expect
    .poll(async () => (await page.locator('.document').boundingBox())!.width)
    .toBeGreaterThan(dragged!.width);
  await splitter.dblclick();
  await expect(splitter).toHaveAttribute('aria-valuenow', '67');
});
test('result tabs expose the code preview', async ({ page }) => {
  await page.goto('/#budget');
  await page.waitForFunction(
    () =>
      !!window.opensheet?.selection.get() && !!document.querySelector('#scene-title')?.textContent,
  );
  await page.getByRole('tab', { name: 'Code export', exact: true }).click();
  await expect(page.getByRole('tab', { name: 'Code export' })).toHaveAttribute(
    'aria-selected',
    'true',
  );
  await expect(page.locator('#source')).toBeVisible();
  await page.getByRole('tab', { name: 'Data view' }).click();
  await expect(page.locator('.metric strong').first()).toBeVisible();
});
test('developer pages use main content and preserve workbook edits when returning', async ({
  page,
}) => {
  await page.goto('/#sales');
  await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('B2')
      .setValues([[36000]]);
  });
  await expect(page.locator('.metric strong').first()).toHaveText('$197,400');
  await expect(page.getByRole('button', { name: 'Table generator' })).toHaveCount(0);
  await page.getByRole('button', { name: 'API quick start', exact: true }).click();
  await expect(page.getByRole('heading', { name: 'API quick start' })).toBeVisible();
  await expect(page.locator('#api-example')).toContainText('createOpenSheet');
  await expect(page.locator('#nav-api')).toHaveAttribute('aria-current', 'page');
  await expect(page.locator('#workbench')).toBeHidden();
  await expect(page.getByRole('dialog')).toBeHidden();
  await page.getByRole('button', { name: 'Plugin example', exact: true }).click();
  await expect(page.getByRole('heading', { name: 'Plugin example' })).toBeVisible();
  await expect(page.locator('#plugin-example')).toContainText('definePlugin');
  await page.goBack();
  await expect(page.getByRole('heading', { name: 'API quick start' })).toBeVisible();
  await page.getByRole('button', { name: /Spreadsheet/ }).click();
  await expect(page.locator('#workbench')).toBeVisible();
  await expect(page.locator('#scene-title')).toHaveText('Sales Dashboard');
  await expect(page.locator('.metric strong').first()).toHaveText('$197,400');
});
test('developer pages can be opened directly and reloaded', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/#plugins');
  await expect(page.getByRole('heading', { name: 'Plugin example' })).toBeVisible();
  await page.reload();
  await expect(page.getByRole('heading', { name: 'Plugin example' })).toBeVisible();
  await page.getByRole('button', { name: 'Back to spreadsheet', exact: false }).click();
  await expect(page.locator('#workbench')).toBeVisible();
});
