import { expect, test, type Page } from '@playwright/test';
import { createWorkbookFile, type ConditionalRule } from '@opensheetjs/core';

async function setup(page: Page) {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  await page.evaluate(
    (file) => window.opensheet.load(JSON.parse(file)),
    JSON.stringify(
      createWorkbookFile({
        sheets: [{ name: 'Data', rows: 300, columns: 26 }, { name: 'Rates' }],
      }),
    ),
  );
}

function pixel(page: Page, x: number, y: number) {
  return page.locator('.os-canvas').evaluate(
    (element, { x, y }) => {
      const ctx = (element as HTMLCanvasElement).getContext('2d')!;
      return Array.from(
        ctx.getImageData(Math.round(x * devicePixelRatio), Math.round(y * devicePixelRatio), 1, 1)
          .data,
      ).slice(0, 3);
    },
    { x, y },
  );
}

test('paints only the current conditional style when a dependency changes during a read', async ({
  page,
}) => {
  await setup(page);
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [data, rates] = book.getSheets();
    await data.range('A1').setValues([[10]]);
    await data.range('A1').setStyle({ background: '#1450bc' });
    await rates.range('A1').setValues([[1]]);
    app.selection.set({ sheetId: data.id, ...data.range('B2').bounds });
    await app.getGrid()!.ready();
  });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([20, 80, 188]);
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [data] = book.getSheets();
    const canvas = app.getGrid()!.element.querySelector('canvas')!;
    const context = canvas.getContext('2d')!;
    const fill = context.fillRect.bind(context);
    canvas.dataset.oldStylePaints = '0';
    context.fillRect = (...args) => {
      if (context.fillStyle === '#d01020')
        canvas.dataset.oldStylePaints = String(Number(canvas.dataset.oldStylePaints) + 1);
      fill(...args);
    };
    const read = book.readViewportConditionalStyles.bind(book);
    book.readViewportConditionalStyles = async (...args) => {
      book.readViewportConditionalStyles = read;
      const held = await read(...args);
      await new Promise<void>((resolve) =>
        Object.assign(window, { releaseConditionalPaint: resolve }),
      );
      return held;
    };
    await data.setConditionalFormats([
      {
        id: 'warn',
        range: data.range('A1').bounds,
        condition: { kind: 'formula', expression: 'Rates!A1=1' },
        style: { background: '#d01020' },
        stopIfTrue: true,
      },
      {
        id: 'other',
        range: data.range('A1').bounds,
        condition: { kind: 'number', operator: 'gt', first: 0 },
        style: { background: '#157a32' },
        stopIfTrue: false,
      },
    ]);
  });
  await page.waitForFunction(() => 'releaseConditionalPaint' in window);
  await expect.poll(() => pixel(page, 58, 39)).toEqual([20, 80, 188]);
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[1]
      .range('A1')
      .setValues([[2]]);
    const release = (window as unknown as { releaseConditionalPaint: () => void })
      .releaseConditionalPaint;
    release();
  });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([21, 122, 50]);
  await expect(page.locator('.os-canvas')).toHaveAttribute('data-old-style-paints', '0');
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  await expect.poll(() => pixel(page, 58, 39)).toEqual([208, 16, 32]);
  await page.getByRole('tab', { name: 'Rates', exact: true }).click();
  await page.evaluate(() => {
    const app = window.opensheet;
    const [, rates] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: rates.id, ...rates.range('B2').bounds });
  });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([255, 255, 255]);
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.evaluate(() => {
    const app = window.opensheet;
    const [sheet] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: sheet.id, ...sheet.range('B2').bounds });
  });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([208, 16, 32]);
  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.open(app.getWorkbook().id);
    const [data] = app.getWorkbook().getSheets();
    app.selection.set({ sheetId: data.id, ...data.range('B2').bounds });
  });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([208, 16, 32]);
  const base = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [data] = book.getSheets();
    const style = (await book.readCells(data.id, data.range('A1').bounds, { fields: ['style'] }))
      .cells[0].style;
    await data.setConditionalFormats([]);
    return style;
  });
  expect(base).toEqual({ background: '#1450bc' });
  await expect.poll(() => pixel(page, 58, 39)).toEqual([20, 80, 188]);
});

test('keeps frozen formatting and visible merge anchors while omitting hidden and offscreen rows', async ({
  page,
}) => {
  await setup(page);
  await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [data] = book.getSheets();
    await data.range('A1').setValues([[10]]);
    await data.range('A3:A210').merge();
    await data.setRowsHidden(5, 55, true);
    await data.setFreeze(1, 1);
    app.selection.set({ sheetId: data.id, ...data.range('B2').bounds });
    await data.setConditionalFormats([
      {
        id: 'frozen',
        range: data.range('A1').bounds,
        condition: { kind: 'number', operator: 'eq', first: 10 },
        style: { background: '#a50016' },
        stopIfTrue: false,
      },
      {
        id: 'merged',
        range: data.range('A3').bounds,
        condition: { kind: 'formula', expression: 'TRUE()' },
        style: { background: '#663bbc' },
        stopIfTrue: false,
      },
    ]);
    await app.getGrid()!.ready();
    const read = book.readViewportConditionalStyles.bind(book);
    book.readViewportConditionalStyles = async (...args) => {
      Object.assign(window, { requestedConditionalPositions: args[1] });
      return read(...args);
    };
    app.getGrid()!.scroller.scrollTop = 1200;
  });
  await page.waitForFunction(() => 'requestedConditionalPositions' in window);
  await expect.poll(() => pixel(page, 58, 39)).toEqual([165, 0, 22]);
  await expect.poll(() => pixel(page, 58, 70)).toEqual([102, 59, 188]);
  const asked = await page.evaluate(
    () =>
      (
        window as unknown as {
          requestedConditionalPositions: { row: number; column: number }[];
        }
      ).requestedConditionalPositions,
  );
  expect(asked).toContainEqual({ row: 0, column: 0 });
  expect(asked).toContainEqual({ row: 2, column: 0 });
  expect(asked.some(({ row }) => row >= 5 && row < 60)).toBe(false);
  expect(asked.some(({ row }) => row === 4 || row >= 150)).toBe(false);
  expect(new Set(asked.map(({ row, column }) => `${row}:${column}`)).size).toBe(asked.length);
});

test('ignores rules inside sparse viewport gaps before charging the evaluation budget', async ({
  page,
}) => {
  await setup(page);
  const result = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const [sheet] = book.getSheets();
    const anchor = sheet.range('A1');
    const visible = sheet.range('C151');
    await anchor.setValues([[10]]);
    const positions = [
      { row: 0, column: 0 },
      ...Array.from({ length: 1000 }, (_, index) => ({
        row: 150 + Math.floor(index / 20),
        column: 2 + (index % 20),
      })),
    ];
    const offscreen: ConditionalRule[] = Array.from({ length: 1022 }, (_, index) => ({
      id: `gap-${index}`,
      range: sheet.range(index % 2 === 0 ? 'A11:V140' : 'C1:D1').bounds,
      condition: { kind: 'formula', expression: 'TRUE()' },
      style: { underline: true },
      stopIfTrue: false,
    }));
    const formatted: ConditionalRule[] = [
      {
        id: 'anchor',
        range: anchor.bounds,
        condition: { kind: 'number', operator: 'gt', first: 0 },
        style: { bold: true },
        stopIfTrue: false,
      },
      {
        id: 'visible',
        range: visible.bounds,
        condition: { kind: 'formula', expression: 'TRUE()' },
        style: { background: '#663bbc' },
        stopIfTrue: false,
      },
    ];
    const signal = new AbortController().signal;
    const read = (cells = positions) =>
      book.readViewportConditionalStyles(sheet.id, cells, book.revision, signal);
    await sheet.setConditionalFormats([...offscreen, ...formatted]);
    await window.opensheet.getGrid()!.ready();
    const sparse = await read();
    await sheet.setConditionalFormats([
      ...offscreen.map((rule) => ({ ...rule, range: sheet.range('C151:V200').bounds })),
      ...formatted,
    ]);
    await window.opensheet.getGrid()!.ready();
    const overflow = await read().then(
      () => 'accepted',
      (error: { code: string }) => error.code,
    );
    return { sparse, overflow, retry: await read(positions.slice(0, 1)) };
  });
  expect(result).toEqual({
    sparse: [
      { row: 0, column: 0, style: { bold: true } },
      { row: 150, column: 2, style: { background: '#663bbc' } },
    ],
    overflow: 'LIMIT_EXCEEDED',
    retry: [{ row: 0, column: 0, style: { bold: true } }],
  });
});

test('charges conditional work and predicate text only where a rule covers a cell', async ({
  page,
}) => {
  await setup(page);
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    const text = 'x'.repeat(900);
    const positions = Array.from({ length: 1024 }, (_, index) => ({
      row: Math.floor(index / 16),
      column: index % 16,
    }));
    const rules: ConditionalRule[] = positions.map(({ row, column }, index) => ({
      id: `coverage-${index}`,
      range: { startRow: row, endRow: row + 1, startColumn: column, endColumn: column + 1 },
      condition: { kind: 'text', operator: 'equals', value: text, caseSensitive: true },
      style: index % 2 === 0 ? { bold: true } : { underline: true },
      stopIfTrue: false,
    }));
    await sheet.range('A1:P64').setValues(Array.from({ length: 64 }, () => Array(16).fill(text)));
    await sheet.range('Q1').setStyle({ italic: true });
    await sheet.setConditionalFormats(rules);
    const compact = await sheet.getConditionalStyles('A1:Q8');
    await app.ready();
    const order = positions.slice().reverse();
    order.push({ row: 0, column: 16 }, positions[0]);
    const viewport = await book.readViewportConditionalStyles(
      sheet.id,
      order,
      book.revision,
      new AbortController().signal,
    );
    await sheet.setConditionalFormats(
      rules.slice(0, 128).map((rule) => ({
        ...rule,
        range: sheet.range('A1:P8').bounds,
      })),
    );
    const overlap = await sheet.getConditionalStyles('A1:P8').then(
      () => 'accepted',
      (error: { message: string }) => error.message,
    );
    return { compact, viewport, overlap };
  });
  expect(result.compact).toEqual(
    Array.from({ length: 8 * 17 }, (_, index) => {
      const column = index % 17;
      if (column === 16) return index === 16 ? { italic: true } : {};
      return column % 2 === 0 ? { bold: true } : { underline: true };
    }),
  );
  expect(result.viewport).toEqual([
    ...Array.from({ length: 1024 }, (_, index) => ({
      row: Math.floor((1023 - index) / 16),
      column: (1023 - index) % 16,
      style: index % 2 === 0 ? { underline: true } : { bold: true },
    })),
    { row: 0, column: 0, style: { bold: true } },
  ]);
  expect(result.overlap).toBe('Conditional formatting viewport exceeds text work budget');
});
