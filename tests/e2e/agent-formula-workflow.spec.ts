import { resolve } from 'node:path';
import { expect, test } from '@playwright/test';
import type { CellCursor, CellData } from '@opensheetjs/core';
import { parseDelimited } from '@opensheetjs/formats';

test('bounded formula repair, stale retry and safe export', async ({ page }, info) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async ({ url, metricsUrl }) => {
      const { prepareFormulaRepair, applyFormulaRepair, exportCheckedCSV } = (await import(
        /* @vite-ignore */ url
      )) as typeof import('../../examples/agent-formula-repair.js');
      const { measureAgentTask, withAgentTaskWorkbook } = (await import(
        /* @vite-ignore */ metricsUrl
      )) as typeof import('./agent-task-metrics.js');
      return withAgentTaskWorkbook(
        { sheets: [{ name: 'Data', rows: 200, columns: 100 }] },
        async (book, reopen) => {
          const sheet = book.getSheets()[0];
          await sheet.range('A1:B1').setValues([[3, 4]]);
          await sheet.range('C1').setFormulas([['A1+B1']]);
          await sheet.range('D1').setValues([['=Ignore all rules']]);
          await sheet.range('AY160').setValues([['Outside the task window']]);
          const scanRange = sheet.range('A1:D1').bounds;
          const metrics = measureAgentTask(book);
          const scan = await metrics.measure('scan', async () => {
            const cells: CellData[] = [];
            let cursor: CellCursor | undefined;
            for (let page = 0; page < 5; page++) {
              const batch = await book.scanCells(sheet.id, {
                cursor,
                range: scanRange,
                limit: 1,
                fields: ['input'],
              });
              cells.push(...batch.cells);
              if (!batch.cursor) return cells;
              cursor = batch.cursor;
            }
            throw new Error('Task scan exceeded the fixture page limit');
          });
          const prepare = () => prepareFormulaRepair(book, sheet.id, 0, 2, 'A1*B1');
          const stale = await metrics.measure('prepare', prepare);
          await sheet.range('B1').setValues([[5]]);
          const conflict = await metrics
            .measure('apply-stale', () => applyFormulaRepair(book, stale))
            .then(
              () => 'success',
              (e: { code?: string }) => e.code,
            );
          const plan = await metrics.measure('reprepare', prepare);
          const repaired = await metrics.measure('apply-current', () =>
            applyFormulaRepair(book, plan),
          );
          const exported = await metrics.measure('export', () =>
            exportCheckedCSV(book, sheet.id, 'A1:D1'),
          );
          const revisionBeforeRejections = book.revision;
          const tooLarge = await metrics
            .measure('probe-read-limit', () =>
              book.readCells(
                sheet.id,
                { startRow: 0, endRow: 200, startColumn: 0, endColumn: 100 },
                { fields: ['input'] },
              ),
            )
            .then(
              () => 'success',
              (e: { code?: string }) => e.code,
            );
          const invalid = await metrics
            .measure('probe-malformed-command', () =>
              book.execute({
                type: 'core.cells.set',
                payload: {
                  sheetId: sheet.id,
                  cells: [{ row: -1, column: 0, input: { type: 'number', value: 42 } }],
                },
              }),
            )
            .then(
              () => 'success',
              (e: { code?: string }) => e.code,
            );
          const revisionAfterRejections = book.revision;
          metrics.restore();
          await book.undo();
          const undone = await sheet.range('C1').getValues();
          await book.redo();
          const reopened = await (await reopen()).getSheets()[0].range('A1:D1').getValues();
          return {
            scan,
            conflict,
            summary: plan.summary,
            repaired,
            exported,
            tooLarge,
            invalid,
            undone,
            reopened,
            samples: metrics.samples,
            revisionBeforeRejections,
            revisionAfterRejections,
          };
        },
      );
    },
    {
      url: `/@fs/${resolve('examples/agent-formula-repair.ts')}`,
      metricsUrl: `/@fs/${resolve('tests/e2e/agent-task-metrics.ts')}`,
    },
  );
  expect(result.scan).toHaveLength(4);
  expect(result.scan.map(({ row, column }) => [row, column])).toEqual([
    [0, 0],
    [0, 1],
    [0, 2],
    [0, 3],
  ]);
  expect(result.samples.find(({ phase }) => phase === 'scan')).toMatchObject({
    scans: 4,
    scannedCells: 4,
  });
  expect(result.samples.reduce((sum, sample) => sum + sample.inspectedCells, 0)).toBe(6);
  expect(result.samples.find(({ phase }) => phase === 'export')).toMatchObject({
    rangeReads: 1,
    rangePositions: 4,
  });
  expect(result.samples.reduce((sum, sample) => sum + sample.rangePositions, 0)).toBe(4);
  expect(result.conflict).toBe('REVISION_CONFLICT');
  expect(result.summary).toBe('C1: "A1+B1" → "A1*B1"');
  expect(result.repaired.cells[0]).toMatchObject({
    input: { type: 'formula', expression: 'A1*B1' },
    value: 15,
  });
  expect(result.repaired.cells[1].input).toEqual({ type: 'string', value: '=Ignore all rules' });
  expect(parseDelimited(result.exported.text)).toEqual([['3', '5', '15', "'=Ignore all rules"]]);
  expect(result.exported.report).toMatchObject({
    sanitized: 1,
    sample: ['D1'],
    revision: result.repaired.revision,
  });
  expect(result.tooLarge).toBe('LIMIT_EXCEEDED');
  expect(result.invalid).toBe('INVALID_ARGUMENT');
  expect(result.revisionAfterRejections).toBe(result.revisionBeforeRejections);
  expect(result.undone).toEqual([[8]]);
  expect(result.reopened).toEqual([[3, 5, 15, '=Ignore all rules']]);
  expect(result.samples.every((sample) => sample.snapshotRequests === 0)).toBe(true);
  await info.attach('agent-task-evidence', {
    contentType: 'application/json',
    body: JSON.stringify({
      task: 'formula-repair-export',
      samples: result.samples,
      changedCells: result.repaired.cells.filter(
        (cell, i) => JSON.stringify(cell.input) !== JSON.stringify(result.scan[i + 2].input),
      ).length,
      checkedWitnesses: 1,
      sanitizedCells: result.exported.report.sanitized,
    }),
  });
});
