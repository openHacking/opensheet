import { chromium, expect, firefox, test, webkit, type BrowserContext } from '@playwright/test';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  holdPerformanceImport,
  observePerformancePublication,
  readPerformanceStorage,
  readPerformanceWorkbook,
  replayPerformanceHistory,
  seedPerformanceHistory,
} from './performance-storage.js';

async function crashBrowser(context: BrowserContext, pidFile: string) {
  const pid = Number(await readFile(pidFile, 'utf8'));
  expect(Number.isSafeInteger(pid) && pid > 1).toBe(true);
  const closed = new Promise<void>((resolve) => context.once('close', () => resolve()));
  // Playwright launches the browser as leader of a new process group on POSIX.
  expect(process.kill(-pid, 'SIGKILL')).toBe(true);
  await closed;
  await expect
    .poll(() => {
      try {
        process.kill(pid, 0);
        return true;
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code === 'ESRCH') return false;
        throw error;
      }
    })
    .toBe(false);
}

for (const phase of ['before-commit', 'after-commit'] as const) {
  test(`browser process crash ${phase} recovers a complete Performance Lab revision`, async ({
    browserName,
    baseURL,
  }) => {
    test.skip(
      !['linux', 'darwin'].includes(process.platform),
      'Uses POSIX process-group termination',
    );
    test.setTimeout(45000);
    const url = new URL('/#performance', baseURL).href;
    const browser = { chromium, firefox, webkit }[browserName];
    const directory = await mkdtemp(join(tmpdir(), 'opensheet-browser-crash-'));
    const profile = join(directory, 'profile');
    const launcher = join(directory, 'launch-browser');
    const pidFile = join(directory, 'browser.pid');
    // The wrapper records the process Playwright starts, then replaces itself with the browser.
    const launch = () =>
      browser.launchPersistentContext(profile, {
        executablePath: launcher,
        headless: true,
        timeout: 10000,
        env: {
          ...process.env,
          OPENSHEET_TEST_BROWSER: browser.executablePath(),
          OPENSHEET_TEST_BROWSER_PID: pidFile,
        },
      });
    let context: BrowserContext | undefined;
    try {
      await writeFile(
        launcher,
        '#!/bin/sh\nprintf "%s\\n" "$$" > "$OPENSHEET_TEST_BROWSER_PID"\nexec "$OPENSHEET_TEST_BROWSER" "$@"\n',
        { mode: 0o700 },
      );
      context = await launch();
      const page = context.pages()[0];
      await holdPerformanceImport(page, phase);
      await page.goto(url, { timeout: 10000 });
      await expect(page.locator('#scene-title')).toHaveText('Performance Lab');
      const prior = await seedPerformanceHistory(page);
      const priorStorage = await readPerformanceStorage(page);
      await observePerformancePublication(page);
      await page.locator('#perf-clear').click();
      await expect(page.locator('body')).toHaveAttribute('data-performance-boundary', 'true');
      expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(
        prior.revision,
      );
      await crashBrowser(context, pidFile);

      context = await launch();
      const reopened = context.pages()[0];
      await reopened.goto(url, { timeout: 10000 });
      await expect(reopened.locator('#scene-title')).toHaveText('Performance Lab');
      const recovered = await readPerformanceWorkbook(reopened);
      const storage = await readPerformanceStorage(reopened);
      expect(recovered.id).toBe(prior.id);
      expect(recovered.readOnly).toBe(false);
      expect(recovered.bytes).toBe(storage.bytes);
      expect(storage.sizes).toEqual(storage.records);
      expect(storage.scratch).toEqual([]);
      if (phase === 'before-commit') {
        expect(recovered).toMatchObject({
          revision: prior.revision,
          sheetId: prior.sheetId,
          values: [421, 842],
          canUndo: true,
          canRedo: true,
        });
        expect(storage.head).toEqual(priorStorage.head);
        expect(storage.records).toEqual(priorStorage.records);
        const replay = await replayPerformanceHistory(reopened);
        expect(replay).toEqual({
          undo: true,
          formulaUndone: [[null]],
          redo: true,
          formulaRedone: [[842]],
          redoSecond: true,
          distantValue: [[23]],
        });
      } else {
        expect(recovered).toMatchObject({
          revision: prior.revision + 1,
          values: [null, null],
          canUndo: false,
          canRedo: false,
        });
        expect(recovered.sheetId).not.toBe(prior.sheetId);
        expect(storage.records).toHaveLength(1);
        expect(priorStorage.records).not.toContain(storage.records[0]);
      }
    } finally {
      try {
        await context?.close();
      } finally {
        await rm(directory, { recursive: true, force: true, maxRetries: 3 });
      }
    }
  });
}
