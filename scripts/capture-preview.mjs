import { copyFile, readFile, writeFile } from 'node:fs/promises';
import { chromium, expect } from '@playwright/test';

const base = new URL(process.argv[2] ?? 'http://127.0.0.1:5173/');
const docs = new URL('../docs/assets/', import.meta.url);
const publicAssets = new URL('../apps/playground/public/assets/', import.meta.url);
const file = (name) => new URL(name, docs);
const dataUrl = (mime, data) => `data:${mime};base64,${data.toString('base64')}`;

const browser = await chromium.launch();
try {
  async function openDemo(id, heading) {
    const page = await browser.newPage({
      viewport: { width: 1680, height: 744 },
      colorScheme: 'light',
      reducedMotion: 'reduce',
      locale: 'en-US',
    });
    await page.goto(new URL(`#${id}`, base).href);
    await expect(page.getByRole('heading', { name: heading, exact: true })).toBeVisible();
    await expect(page.locator('#save-state')).toHaveText('Saved locally');
    return page;
  }

  const sales = await openDemo('sales', 'Sales Dashboard');
  await expect(sales.locator('.metric strong').first()).toHaveText('$179,400');
  const address = sales.getByRole('textbox', { name: 'Cell address' });
  await address.fill('B8');
  await address.press('Enter');
  await expect(sales.getByRole('combobox', { name: 'Formula bar' })).toHaveValue('=SUM(B2:B7)');
  await sales.mouse.move(0, 0);
  const salesImage = await sales.locator('#workbench').screenshot({ animations: 'disabled' });

  const code = await openDemo('code', 'Table to Code');
  await code.getByRole('tab', { name: 'Markdown', exact: true }).click();
  await expect(code.locator('#source')).toContainText('| Model | Accuracy');
  await code.mouse.move(0, 0);
  const codeImage = await code.locator('#workbench').screenshot({ animations: 'disabled' });

  const logo = dataUrl('image/svg+xml', await readFile(file('icon.svg')));
  const card = await browser.newPage({ viewport: { width: 1280, height: 640 } });
  await card.setContent(`<!doctype html>
<html lang="en"><meta charset="utf-8">
<style>
  * { box-sizing: border-box; }
  body {
    margin: 0;
    width: 1280px;
    height: 640px;
    overflow: hidden;
    color: #f3fff8;
    font-family: Arial, Helvetica, sans-serif;
    background: radial-gradient(ellipse at 83% 58%, #164c38, #0b241c 56%, #081a15 100%);
  }
  .grid {
    position: absolute;
    inset: 0;
    background-image:
      linear-gradient(#98ecc917 1px, transparent 1px),
      linear-gradient(90deg, #98ecc917 1px, transparent 1px);
    background-size: 40px 40px;
    mask-image: linear-gradient(115deg, transparent 30%, #000 87%);
  }
  .copy { position: absolute; top: 103px; left: 64px; }
  .brand { display: flex; align-items: center; gap: 12px; font-size: 31px; font-weight: 700; letter-spacing: -1.2px; }
  .brand img { width: 46px; height: 46px; }
  h1 { margin: 40px 0 22px; font-size: 56px; letter-spacing: -2.9px; line-height: 1.02; }
  h1 span { color: #70e6b1; }
  p { margin: 0; color: #c3d9cb; max-width: 320px; font-size: 23px; line-height: 1.4; }
  .rule { margin-top: 35px; width: 48px; height: 4px; border-radius: 4px; background: #70e6b1; }
  .preview {
    position: absolute;
    top: 137px;
    left: 470px;
    width: 754px;
    margin: 0;
    border: 1px solid #7dceaa85;
    border-radius: 16px;
    background: #1a392e;
    box-shadow: 0 24px 62px #0008, 0 0 0 8px #a5ffd50d;
    overflow: hidden;
  }
  .frame { height: 28px; display: flex; align-items: center; gap: 6px; padding-left: 13px; }
  .frame i { width: 6px; height: 6px; border-radius: 50%; background: #8ab1a0; }
  .frame i:first-child { background: #70e6b1; }
  .preview img { display: block; width: 100%; }
</style>
<div class="grid"></div>
<div class="copy">
  <div class="brand"><img src="${logo}" alt="">OpenSheet</div>
  <h1>An open<br>spreadsheet.<br><span>A simple API.</span></h1>
  <p>Embed an editable spreadsheet in your app.</p>
  <div class="rule"></div>
</div>
<figure class="preview">
  <div class="frame"><i></i><i></i><i></i></div>
  <img alt="OpenSheet Sales Dashboard" src="${dataUrl('image/png', salesImage)}">
</figure>
</html>`);
  await card.evaluate(() => Promise.all(Array.from(document.images, (image) => image.decode())));
  const preview = await card.screenshot();

  // Keep the repository download and deployed Open Graph image byte-for-byte identical.
  await Promise.all([
    writeFile(file('sales-dashboard.png'), salesImage),
    writeFile(file('table-to-code.png'), codeImage),
    writeFile(file('social-preview.png'), preview),
  ]);
  await copyFile(file('social-preview.png'), new URL('social-preview.png', publicAssets));
} finally {
  await browser.close();
}
