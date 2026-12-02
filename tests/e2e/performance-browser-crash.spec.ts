import { expect } from '@playwright/test';
import { test } from './browser-crash-fixture.js';
import {
  holdPerformanceImport,
  observePerformancePublication,
  readPerformanceStorage,
  readPerformanceWorkbook,
  replayPerformanceHistory,
  seedPerformanceHistory,
} from './performance-storage.js';

for (const phase of ['before-commit', 'after-commit'] as const) {
  test(`browser process crash ${phase} recovers a complete Performance Lab revision`, async ({
    crashableBrowser,
  }) => {
    test.setTimeout(45000);
    const context = await crashableBrowser.launch();
    const page = context.pages()[0];
    await holdPerformanceImport(page, phase);
    await page.goto('/#performance', { timeout: 10000 });
    await expect(page.locator('#scene-title')).toHaveText('Performance Lab');
    const prior = await seedPerformanceHistory(page);
    const priorStorage = await readPerformanceStorage(page);
    await observePerformancePublication(page);
    await page.locator('#perf-clear').click();
    await expect(page.locator('body')).toHaveAttribute('data-performance-boundary', 'true');
    expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(prior.revision);
    await crashableBrowser.crash();

    const reopened = (await crashableBrowser.launch()).pages()[0];
    await reopened.goto('/#performance', { timeout: 10000 });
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
  });
}
