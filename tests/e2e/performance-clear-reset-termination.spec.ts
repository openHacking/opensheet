import { expect, test, type Page } from '@playwright/test';

import {
  holdPerformanceImport,
  observePerformancePublication,
  readPerformanceStorage,
  readPerformanceWorkbook,
  replayPerformanceHistory,
  seedPerformanceHistory,
} from './performance-storage.js';

for (const action of ['clear', 'reset'] as const) {
  for (const phase of ['before-commit', 'after-commit'] as const) {
    test(`closing Performance Lab ${action} ${phase} recovers the correct revision`, async ({
      context,
      page,
    }) => {
      await holdPerformanceImport(page, phase);
      await page.goto('/#performance');
      await expect(page.locator('#scene-title')).toHaveText('Performance Lab');
      const prior = await seedPerformanceHistory(page);
      await observePerformancePublication(page);
      const priorStorage = await readPerformanceStorage(page);
      const control = (tab: Page) =>
        action === 'clear'
          ? tab.locator('#perf-clear')
          : tab.getByRole('button', { name: 'Reset demo' });
      await control(page).click();
      await expect(page.locator('body')).toHaveAttribute('data-performance-boundary', 'true', {
        timeout: 15_000,
      });
      expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(
        prior.revision,
      );
      await page.close();

      const reopened = await context.newPage();
      await reopened.goto('/#performance');
      await expect(reopened.locator('#scene-title')).toHaveText('Performance Lab');
      const recovered = await readPerformanceWorkbook(reopened);
      const recoveredStorage = await readPerformanceStorage(reopened);
      expect(recovered.id).toBe(prior.id);
      expect(recovered.readOnly).toBe(false);
      expect(recovered.bytes).toBe(recoveredStorage.bytes);
      expect(recoveredStorage.sizes).toEqual(recoveredStorage.records);
      expect(recoveredStorage.scratch).toEqual([]);
      if (phase === 'before-commit') {
        expect(recovered).toMatchObject({
          revision: prior.revision,
          sheetId: prior.sheetId,
          canUndo: true,
          canRedo: true,
          values: [421, 842],
        });
        expect(recoveredStorage.head).toEqual(priorStorage.head);
        expect(recoveredStorage.records).toEqual(priorStorage.records);
        const replay = await replayPerformanceHistory(reopened);
        expect(replay).toEqual({
          undo: true,
          formulaUndone: [[null]],
          redo: true,
          formulaRedone: [[842]],
          redoSecond: true,
          distantValue: [[23]],
        });
        await control(reopened).click();
        await expect(reopened.locator('#perf-progress')).toHaveText(
          action === 'clear' ? 'Test data cleared.' : 'Test data reset.',
        );
      } else {
        expect(recovered.revision).toBe(prior.revision + 1);
        expect(recoveredStorage.records).toHaveLength(1);
        expect(priorStorage.records).not.toContain(recoveredStorage.records[0]);
      }
      const empty = await readPerformanceWorkbook(reopened);
      expect(empty).toMatchObject({
        id: prior.id,
        sheetName: 'Performance',
        canUndo: false,
        canRedo: false,
        values: [null, null],
      });
      expect(empty.sheetId).not.toBe(prior.sheetId);
    });
  }
}
