import { chromium, expect, firefox, test as base, webkit } from '@playwright/test';
import type { BrowserContext } from '@playwright/test';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

export const test = base.extend<{
  crashableBrowser: {
    launch(options?: { timeout?: number }): Promise<BrowserContext>;
    crash(): Promise<void>;
  };
}>({
  crashableBrowser: async ({ browserName, baseURL }, use) => {
    base.skip(
      !['linux', 'darwin'].includes(process.platform),
      'Uses POSIX process-group termination',
    );
    const browser = { chromium, firefox, webkit }[browserName];
    const directory = await mkdtemp(join(tmpdir(), 'opensheet-browser-crash-'));
    const profile = join(directory, 'profile');
    const launcher = join(directory, 'launch-browser');
    const pidFile = join(directory, 'browser.pid');
    let context: BrowserContext | undefined;
    try {
      // Playwright launches the wrapper as leader of a new process group on POSIX.
      await writeFile(
        launcher,
        '#!/bin/sh\nprintf "%s\\n" "$$" > "$OPENSHEET_TEST_BROWSER_PID"\nexec "$OPENSHEET_TEST_BROWSER" "$@"\n',
        { mode: 0o700 },
      );
      await use({
        async launch({ timeout = 10_000 } = {}) {
          await rm(pidFile, { force: true });
          context = await browser.launchPersistentContext(profile, {
            baseURL,
            executablePath: launcher,
            headless: true,
            timeout,
            env: {
              ...process.env,
              OPENSHEET_TEST_BROWSER: browser.executablePath(),
              OPENSHEET_TEST_BROWSER_PID: pidFile,
            },
          });
          return context;
        },
        async crash() {
          const running = context;
          if (!running) throw new Error('Launch the browser before terminating it');
          const pid = Number(await readFile(pidFile, 'utf8'));
          expect(Number.isSafeInteger(pid) && pid > 1 && pid !== process.pid).toBe(true);
          const closed = new Promise<void>((resolve) => running.once('close', () => resolve()));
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
          context = undefined;
        },
      });
    } finally {
      try {
        await context?.close();
      } finally {
        await rm(directory, { recursive: true, force: true, maxRetries: 3 });
      }
    }
  },
});
