import { test, expect } from '@playwright/test';
import {
  formulaCorpus,
  date1904Corpus,
  formulaLookupInputs,
  horizontalLookupInputs,
  orderedLookupInputs,
} from '../fixtures/formula-corpus.js';
import { createWorkbookFile } from '@opensheetjs/core';

test('COUNTBLANK tracks an edited cross-sheet range and its defined name through row insertion', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async (fileJSON) => {
      const app = window.opensheet;
      await app.load(JSON.parse(fileJSON));
      const book = app.getWorkbook();
      const [summary, data] = book.getSheets();
      const inputs = data.range('A62:A67');
      await inputs.setValues([[null], [null], [0], [false], [' '], [null]]);
      await data.range('A63').setFormulas([['IF(B63=0,"",7)']]);
      await data.range('A67').setFormulas([['1/0']]);
      await book.setNamedRanges([
        {
          id: 'blank-inputs',
          name: 'InputRows',
          scopeSheetId: null,
          target: { sheetId: data.id, range: inputs.bounds },
        },
      ]);
      await summary
        .range('A1:A3')
        .setFormulas([
          ['COUNTBLANK(Data!A62:A67)'],
          ['COUNTBLANK(InputRows)'],
          ['IFERROR(COUNTBLANK(A3),99)'],
        ]);
      const read = () => summary.range('A1:A3').getValues();
      const before = await read();
      await data.range('B63').setValues([[1]]);
      const edited = await read();
      await data.insertRows(63);
      const inserted = await read();
      await book.undo();
      const undone = await read();
      await book.redo();
      await app.open(book.id);
      const reopened = await app.getWorkbook().getSheets()[0].range('A1:A3').getValues();
      return { before, edited, inserted, undone, reopened };
    },
    JSON.stringify(
      createWorkbookFile({ sheets: [{ name: 'Summary' }, { name: 'Data', rows: 100 }] }),
    ),
  );
  const expected = (count: number) => [[count], [count], [{ error: '#CYCLE!' }]];
  expect(result).toEqual({
    before: expected(2),
    edited: expected(1),
    inserted: expected(2),
    undone: expected(1),
    reopened: expected(2),
  });
});

test('NUMBERVALUE recalculates currency and percentage text through history and reopen', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (fileJSON) => {
    const app = window.opensheet;
    await app.load(JSON.parse(fileJSON));
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A2').setValues([['2.500,27'], ['3.5%']]);
    await sheet
      .range('B1:B3')
      .setFormulas([['NUMBERVALUE(A1,",",".")'], ['NUMBERVALUE(A2)'], ['IFERROR(B1*B2,0)']]);
    const read = () => sheet.range('B1:B3').getValues();
    const initial = await read();
    await sheet.range('A1').setValues([['2,50.27']]);
    const changed = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    const reopened = await app.getWorkbook().getSheets()[0].range('B1:B3').getValues();
    return { initial, changed, undone, reopened };
  }, JSON.stringify(createWorkbookFile()));
  const original = [[2500.27], [0.035], [2500.27 * 0.035]];
  const changed = [[{ error: '#VALUE!' }], [0.035], [0]];
  expect(result).toEqual({ initial: original, changed, undone: original, reopened: changed });
});

test('XOR recalculates mixed ranges through edits, undo, redo and reopen', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (fileJSON) => {
    const app = window.opensheet;
    await app.load(JSON.parse(fileJSON));
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:A6').setValues([[true], [null], ['TRUE'], [0], [-2], [true]]);
    await sheet.range('B1:B2').setFormulas([['XOR(A1:A6)'], ['IFERROR(XOR(A1:A6),FALSE)']]);
    const read = () => sheet.range('B1:B2').getValues();
    const initial = await read();
    await sheet.range('A5').setFormulas([['1/0']]);
    const changed = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    const reopened = await app.getWorkbook().getSheets()[0].range('B1:B2').getValues();
    return { initial, changed, undone, reopened };
  }, JSON.stringify(createWorkbookFile()));
  const original = [[true], [true]];
  const edited = [[{ error: '#DIV/0!' }], [false]];
  expect(result).toEqual({
    initial: original,
    changed: edited,
    undone: original,
    reopened: edited,
  });
});

test('scalar predicates guard validation, formatting and formulas through reopen', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (fileJSON) => {
    const app = window.opensheet;
    await app.load(JSON.parse(fileJSON));
    const book = app.getWorkbook();
    let [sheet] = book.getSheets();
    await sheet.range('A1:B1').setValues([[7, '7']]);
    await sheet.range('C1').setFormulas([['1/0']]);
    await sheet.range('D1:F1').setFormulas([['ISNUMBER(A1)', 'ISTEXT(B1)', 'ISERROR(C1)']]);
    await sheet.setValidationRules([
      {
        id: 'number',
        range: sheet.range('A1').bounds,
        rule: { kind: 'formula', expression: 'ISNUMBER(A1)', allowBlank: false, policy: 'reject' },
      },
    ]);
    await sheet.setConditionalFormats([
      {
        id: 'text',
        range: sheet.range('B1').bounds,
        condition: { kind: 'formula', expression: 'ISTEXT(B1)' },
        style: { bold: true },
        stopIfTrue: false,
      },
    ]);
    const inspect = async () => ({
      values: await sheet.range('D1:F1').getValues(),
      bold: (await sheet.getConditionalStyles('B1'))[0]?.bold ?? false,
    });
    const initial = await inspect();
    const revision = book.revision;
    const invalid = await sheet
      .range('A1')
      .setValues([['7']])
      .then(
        () => 'accepted',
        (error: { code: string }) => error.code,
      );
    const preserved = book.revision === revision;
    await sheet.range('B1:C1').setValues([[7, 8]]);
    const changed = await inspect();
    await book.undo();
    const undone = await inspect();
    await book.redo();
    await app.open(book.id);
    [sheet] = app.getWorkbook().getSheets();
    return { initial, invalid, preserved, changed, undone, reopened: await inspect() };
  }, JSON.stringify(createWorkbookFile()));
  expect(result).toEqual({
    initial: { values: [[true, true, true]], bold: true },
    invalid: 'VALIDATION_REJECTED',
    preserved: true,
    changed: { values: [[true, false, false]], bold: false },
    undone: { values: [[true, true, true]], bold: true },
    reopened: { values: [[true, false, false]], bold: false },
  });
});

test('delimiter functions follow edited inputs and evaluate the fallback only on a miss', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (fileJSON) => {
    const app = window.opensheet;
    await app.load(JSON.parse(fileJSON));
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:B1').setValues([['左💡center💡right', '💡']]);
    await sheet.range('C1').setFormulas([['1/0']]);
    await sheet
      .range('D1:E1')
      .setFormulas([['TEXTBEFORE(A1,B1,-1,,,C1)', 'TEXTAFTER(A1,B1,-1,,,C1)']]);
    const read = () => sheet.range('D1:E1').getValues();
    const before = await read();
    await sheet.range('B1').setValues([['/']]);
    const missed = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    const [reopened] = app.getWorkbook().getSheets();
    return { before, missed, undone, reopened: await reopened.range('D1:E1').getValues() };
  }, JSON.stringify(createWorkbookFile()));
  expect(result.before).toEqual([['左💡center', 'right']]);
  expect(result.missed).toEqual([[{ error: '#DIV/0!' }, { error: '#DIV/0!' }]]);
  expect(result.undone).toEqual(result.before);
  expect(result.reopened).toEqual(result.missed);
});

test('XMATCH returns a position and drives INDEX through edits, undo and reopen', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (fileJSON) => {
    const app = window.opensheet;
    await app.load(JSON.parse(fileJSON));
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('D1:E4').setValues([
      ['alpha', 10],
      ['beta', 20],
      ['ALPHA', 30],
      ['delta', 40],
    ]);
    await sheet.range('A1').setValues([['alpha']]);
    await sheet
      .range('B1:C1')
      .setFormulas([['XMATCH(A1,D1:D4,,-1)', 'INDEX(E1:E4,XMATCH(A1,D1:D4))']]);
    const read = () => sheet.range('B1:C1').getValues();
    const initial = await read();
    await book.transaction({}, async (tx) => {
      const [staged] = tx.getSheets();
      await staged.range('D1').setValues([['gamma']]);
      await staged.range('D4').setValues([['alpha']]);
    });
    const changed = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    const [reopened] = app.getWorkbook().getSheets();
    return { initial, changed, undone, reopened: await reopened.range('B1:C1').getValues() };
  }, JSON.stringify(createWorkbookFile()));
  expect(result.initial).toEqual([[3, 10]]);
  expect(result.changed).toEqual([[4, 30]]);
  expect(result.undone).toEqual(result.initial);
  expect(result.reopened).toEqual(result.changed);
});

test('HLOOKUP follows cross-sheet header and result edits through history and reopen', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [summary] = book.getSheets();
    const prices = await book.addSheet('Price bands');
    await prices.range('A1:D2').setValues([
      [10, 20, 20, 40],
      [100, 200, 210, 400],
    ]);
    await summary
      .range('A1:B1')
      .setFormulas([
        ["HLOOKUP(20,'Price bands'!A1:D2,2,FALSE)", "HLOOKUP(25,'Price bands'!A1:D2,2)"],
      ]);
    const read = () => summary.range('A1:B1').getValues();
    const initial = await read();
    await book.transaction({}, async (tx) => {
      const table = tx.getSheetById(prices.id)!;
      await table.range('B1').setValues([[15]]);
      await table.range('C2').setValues([[215]]);
    });
    const changed = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await prices.insertColumns(0);
    const shifted = await read();
    await app.open(book.id);
    const [reopened] = app.getWorkbook().getSheets();
    return {
      initial,
      changed,
      undone,
      shifted,
      reopened: await reopened.range('A1:B1').getValues(),
    };
  });
  expect(result.initial).toEqual([[200, 210]]);
  expect(result.changed).toEqual([[215, 215]]);
  expect(result.undone).toEqual(result.initial);
  expect(result.shifted).toEqual(result.changed);
  expect(result.reopened).toEqual(result.changed);
});

test('conditional extrema follow cross-sheet criteria and value edits through history and reopen', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    await app.ready();
    const book = app.getWorkbook();
    const [summary] = book.getSheets();
    const orders = await book.addSheet('Extrema data');
    await orders.range('A1:C5').setValues([
      [-8, 'North', 4],
      [-3, 'north', 8],
      [-11, 'North', 2],
      [9, 'South', 9],
      ['text', 'North', 9],
    ]);
    const argumentsText = `'Extrema data'!A1:A5,'Extrema data'!B1:B5,"n*",'Extrema data'!C1:C5,">=4"`;
    await summary
      .range('A1:B1')
      .setFormulas([[`MINIFS(${argumentsText})`, `MAXIFS(${argumentsText})`]]);
    const read = () => summary.range('A1:B1').getValues();
    const baseline = await read();
    const warm = await read();
    await book.transaction({}, async (tx) => {
      const staged = tx.getSheetById(orders.id)!;
      await staged.range('B4').setValues([['North']]);
      await staged.range('A1').setValues([[-80]]);
    });
    const changed = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    const [restored] = app.getWorkbook().getSheets();
    return { baseline, warm, changed, undone, reopened: await restored.range('A1:B1').getValues() };
  });
  expect(result.baseline).toEqual([[-8, -3]]);
  expect(result.warm).toEqual(result.baseline);
  expect(result.changed).toEqual([[-80, 9]]);
  expect(result.undone).toEqual(result.baseline);
  expect(result.reopened).toEqual(result.changed);
});

test('UTC clock formulas refresh without a workbook revision and bypass cached search matches', async ({
  page,
}) => {
  // Give the actual calculation Worker a deterministic clock independently of the page.
  await page.route(/\/engine\.worker\.[jt]s\?.*worker_file/, async (route) => {
    const response = await route.fetch();
    const setup = `
      let time = Date.UTC(2024, 1, 29, 12);
      Date.now = () => time;
      self.addEventListener('message', (event) => {
        if (typeof event.data?.testClock === 'number') {
          event.stopImmediatePropagation();
          time = event.data.testClock;
        }
      }, true);
    `;
    await route.fulfill({ response, body: setup + (await response.text()) });
  });
  await page.addInitScript(() => {
    const OriginalWorker = window.Worker;
    const workers = new Set<Worker>();
    let instant = Date.UTC(2024, 1, 29, 12);
    window.Worker = class extends OriginalWorker {
      constructor(url: string | URL, options?: WorkerOptions) {
        super(url, options);
        workers.add(this);
        this.postMessage({ testClock: instant });
      }
    };
    Object.assign(window, {
      setTestClock: (time: number) => {
        instant = time;
        for (const worker of workers) worker.postMessage({ testClock: time });
      },
    });
  });
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    await app.ready();
    const book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('A1:D1').setFormulas([['TODAY()', 'NOW()', 'B1-A1', 'DAY(A1)']]);
    const before = await sheet.range('A1:D1').getValues();
    const firstSearch = await book.search(sheet.id, '29');
    const revision = book.revision;
    (window as Window & { setTestClock?: (time: number) => void }).setTestClock!(
      Date.UTC(2024, 2, 1),
    );
    const after = await sheet.range('A1:D1').getValues();
    const secondSearch = await book.search(sheet.id, '29');
    const unchanged = book.revision === revision;
    await app.open(book.id);
    const reopened = await app.getWorkbook().getSheets()[0].range('A1:D1').getValues();
    return { before, after, reopened, firstSearch, secondSearch, unchanged };
  });
  expect(result.before).toEqual([[45351, 45351.5, 0.5, 29]]);
  expect(result.firstSearch.count).toBe(1);
  expect(result.after).toEqual([[45352, 45352, 0, 1]]);
  expect(result.secondSearch.count).toBe(0);
  expect(result.unchanged).toBe(true);
  expect(result.reopened).toEqual(result.after);
});

test('text searches share a Worker budget through edits, history and reopen', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (url) => {
    const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ url);
    let book = await createWorkbook(
      { sheets: [{ name: 'Search', rows: 2, columns: 5 }] },
      { cacheBytes: 0 },
    );
    try {
      let sheet = book.getSheets()[0];
      await sheet.range('A1:B1').setValues([['a'.repeat(620) + 'z', 'a'.repeat(600) + 'z']]);
      await sheet
        .range('C1:E1')
        .setFormulas([
          ['SEARCH(B1,A1)', 'IFERROR(SEARCH(B1,A1)+FIND(B1,A1),9)', 'SEARCH("?中","a🙂中")'],
        ]);
      const read = () => sheet.range('C1:E1').getValues();
      const initial = await read();
      await sheet.range('A1').setValues([['a'.repeat(1600) + 'z']]);
      const changed = await read();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, { cacheBytes: 0 });
      sheet = book.getSheets()[0];
      const reopened = await read();
      await book.undo();
      const undone = await read();
      await book.redo();
      return { initial, changed, reopened, undone, redone: await read() };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.initial).toEqual([[21, 42, 2]]);
  expect(result.changed).toEqual([[1001, { error: '#LIMIT!' }, 2]]);
  expect(result.reopened).toEqual(result.changed);
  expect(result.undone).toEqual(result.initial);
  expect(result.redone).toEqual(result.changed);
});

test('multiple rounding updates negative mode and preserves exact decimal multiples across reopen', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    await app.ready();
    let book = app.getWorkbook();
    let sheet = book.getSheets()[0];
    await sheet.range('A1:C2').setValues([
      [0.29, 0.01, 0],
      [-5.5, 2, 0],
    ]);
    await sheet.range('D1:E2').setFormulas([
      ['CEILING.MATH(A1,B1,C1)', 'FLOOR.MATH(A1,B1,C1)'],
      ['CEILING.MATH(A2,B2,C2)', 'FLOOR.MATH(A2,B2,C2)'],
    ]);
    const read = () => sheet.range('D1:E2').getValues();
    const initial = await read();
    await sheet.range('C1:C2').setValues([[1], [-1]]);
    const changed = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    book = app.getWorkbook();
    sheet = book.getSheets()[0];
    return { initial, changed, undone, reopened: await read() };
  });
  expect(result.initial).toEqual([
    [0.29, 0.29],
    [-4, -6],
  ]);
  expect(result.changed).toEqual([
    [0.29, 0.29],
    [-6, -4],
  ]);
  expect(result.undone).toEqual(result.initial);
  expect(result.reopened).toEqual(result.changed);
});

test('truncation, nearest multiples and parity follow input edits across reopen', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    await app.ready();
    const book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('A1:B1').setValues([[6.05, 0.1]]);
    await sheet
      .range('C1:F1')
      .setFormulas([['TRUNC(A1,1)', 'MROUND(A1,B1)', 'EVEN(A1)', 'ODD(A1)']]);
    const read = () => sheet.range('C1:F1').getValues();
    const before = await read();
    await sheet.range('A1:B1').setValues([[-8.29, 0.2]]);
    const changed = await read();
    await book.undo();
    const undone = await read();
    await book.redo();
    await app.open(book.id);
    const reopened = await app.getWorkbook().getSheets()[0].range('C1:F1').getValues();
    return { before, changed, undone, reopened };
  });
  expect(result.before).toEqual([[6, 6.1, 8, 7]]);
  expect(result.changed).toEqual([[-8.2, { error: '#NUM!' }, -10, -9]]);
  expect(result.undone).toEqual(result.before);
  expect(result.reopened).toEqual(result.changed);
});

test('text cleanup and substitution bounds survive edits and Worker reopen', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (url) => {
    const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ url);
    let book = await createWorkbook(
      { sheets: [{ name: 'Text', rows: 2, columns: 4 }] },
      { cacheBytes: 0 },
    );
    try {
      let sheet = book.getSheets()[0];
      await sheet.range('A1').setValues([['a'.repeat(16383) + 'b']]);
      await sheet
        .range('B1:D1')
        .setFormulas([['LEN(SUBSTITUTE(A1,"a","aa"))', 'IFERROR(B1,"too long")', 'CLEAN(A2)']]);
      await sheet.range('A2').setValues([['中\t🙂\n\r\u0085']]);
      const baseline = await sheet.range('B1:D1').getValues();
      await sheet.range('A1').setValues([['a'.repeat(16384)]]);
      const overflow = await sheet.range('B1:D1').getValues();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, { cacheBytes: 0 });
      sheet = book.getSheets()[0];
      const reopened = await sheet.range('B1:D1').getValues();
      await book.undo();
      const undone = await sheet.range('B1:D1').getValues();
      await book.redo();
      return {
        baseline,
        overflow,
        reopened,
        undone,
        redone: await sheet.range('B1:D1').getValues(),
      };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.baseline).toEqual([[32767, 32767, '中🙂\u0085']]);
  expect(result.overflow).toEqual([[{ error: '#VALUE!' }, 'too long', '中🙂\u0085']]);
  expect(result.reopened).toEqual(result.overflow);
  expect(result.undone).toEqual(result.baseline);
  expect(result.redone).toEqual(result.overflow);
});

test('positional replacement and repetition preserve Unicode and history after reopen', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async (url) => {
    const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ url);
    let book = await createWorkbook(
      { sheets: [{ name: 'Text', rows: 2, columns: 5 }] },
      { cacheBytes: 0 },
    );
    try {
      let sheet = book.getSheets()[0];
      await sheet.range('A1:B1').setValues([['A🙂中', 16383]]);
      await sheet
        .range('C1:E1')
        .setFormulas([['REPLACE(A1,2,1,"X")', 'LEN(REPT("🙂",B1))', 'IFERROR(D1,"too long")']]);
      const read = () => sheet.range('C1:E1').getValues();
      const initial = await read();
      await sheet.range('A1:B1').setValues([['🙂A中', 16384]]);
      const changed = await read();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, { cacheBytes: 0 });
      sheet = book.getSheets()[0];
      const reopened = await read();
      await book.undo();
      const undone = await read();
      await book.redo();
      return { initial, changed, reopened, undone, redone: await read() };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.initial).toEqual([['AX中', 16383, 16383]]);
  expect(result.changed).toEqual([['🙂X中', { error: '#VALUE!' }, 'too long']]);
  expect(result.reopened).toEqual(result.changed);
  expect(result.undone).toEqual(result.initial);
  expect(result.redone).toEqual(result.changed);
});

test('character codes and exact text recalculate after edits and reopen', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (url) => {
    const { createWorkbook, openWorkbook } = await import(/* @vite-ignore */ url);
    let book = await createWorkbook(
      { sheets: [{ name: 'Characters', rows: 2, columns: 5 }] },
      { cacheBytes: 0 },
    );
    try {
      let sheet = book.getSheets()[0];
      await sheet.range('A1:B1').setValues([['🙂rest', 128578]]);
      await sheet
        .range('C1:E1')
        .setFormulas([['UNICODE(A1)', 'UNICHAR(B1)', 'EXACT(LEFT(A1),D1)']]);
      const read = () => sheet.range('C1:E1').getValues();
      const initial = await read();
      await sheet.range('A1:B1').setValues([['a', 65]]);
      const changed = await read();
      await sheet.range('B1').setValues([[55296]]);
      const invalid = await read();
      const id = book.id;
      await book.close();
      book = await openWorkbook(id, { cacheBytes: 0 });
      sheet = book.getSheets()[0];
      const reopened = await read();
      await book.undo();
      const undone = await read();
      await book.redo();
      return { initial, changed, invalid, reopened, undone, redone: await read() };
    } finally {
      await book.deleteStorage();
    }
  }, `/@fs${process.cwd()}/packages/core/src/index.ts`);
  expect(result.initial).toEqual([[128578, '🙂', true]]);
  expect(result.changed).toEqual([[97, 'A', false]]);
  expect(result.invalid).toEqual([[97, { error: '#N/A' }, { error: '#N/A' }]]);
  expect(result.reopened).toEqual(result.invalid);
  expect(result.undone).toEqual(result.changed);
  expect(result.redone).toEqual(result.invalid);
});

test('decimal rounding survives real Worker calculation, edit and reopen', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('A1').setValues([[1.005]]);
    await sheet.range('B1:C1').setFormulas([['ROUND(A1,2)', 'ROUND(1,101)']]);
    const first = await sheet.range('B1:C1').getValues();
    await sheet.range('A1').setValues([[-1.475]]);
    const changed = await sheet.range('B1:C1').getValues();
    const id = book.id;
    await app.open(id);
    book = app.getWorkbook();
    return { first, changed, reopened: await book.getSheets()[0].range('B1:C1').getValues() };
  });
  expect(result).toEqual({ first: [[1.01, 1]], changed: [[-1.48, 1]], reopened: [[-1.48, 1]] });
});

test('formula-key external sorting preserves stable rows and persistent history', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(
    async (fileJSON) => {
      const app = window.opensheet;
      await app.load(JSON.parse(fileJSON));
      const book = app.getWorkbook(),
        sheet = book.getSheets()[0];
      await sheet.range('A1:A600').setValues(Array.from({ length: 600 }, (_, i) => [i]));
      await sheet
        .range('B1:B600')
        .setFormulas(Array.from({ length: 600 }, (_, i) => [`MOD(A${i + 1}+7,20)`]));
      const start = performance.now();
      await sheet.sort('A1:B600', 1);
      const sortMs = performance.now() - start;
      const values = await sheet.range('A1:B600').getValues();
      await book.undo();
      const undone = await sheet.range('A1:A3').getValues();
      await book.redo();
      await app.open(book.id);
      const restored = await app.getWorkbook().getSheets()[0].range('A1:B600').getValues();
      const reopenedSheet = app.getWorkbook().getSheets()[0];
      const multiStart = performance.now();
      await reopenedSheet.sort('A1:B600', [
        { column: 1, direction: 'asc' },
        { column: 0, direction: 'desc' },
      ]);
      const multiSortMs = performance.now() - multiStart;
      const multi = await reopenedSheet.range('A1:B600').getValues();
      await app.getWorkbook().undo();
      const multiUndone = await reopenedSheet.range('A1:B600').getValues();
      return { values, undone, restored, sortMs, multi, multiSortMs, multiUndone };
    },
    JSON.stringify(createWorkbookFile({ sheets: [{ name: 'Sort', rows: 600 }] })),
  );
  const expected = Array.from({ length: 600 }, (_, i) => [i, (i + 7) % 20]).sort(
    (a, b) => a[1] - b[1] || a[0] - b[0],
  );
  expect(result.values).toEqual(expected);
  expect(result.restored).toEqual(expected);
  expect(result.undone).toEqual([[0], [1], [2]]);
  expect(result.multi).toEqual([...expected].sort((a, b) => a[1] - b[1] || b[0] - a[0]));
  expect(result.multiUndone).toEqual(expected);
  console.log(`600-row multi-key formula sort: ${result.multiSortMs.toFixed(1)} ms`);
  console.log(`600-row formula sort: ${result.sortMs.toFixed(1)} ms`);
});

for (const dateSystem of ['1900', '1904'] as const) {
  test(`time components match seconds display after edit, history and reopen in ${dateSystem} mode`, async ({
    page,
  }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async (fileJSON) => {
        const app = window.opensheet;
        await app.load(JSON.parse(fileJSON));
        let book = app.getWorkbook();
        let sheet = book.getSheets()[0];
        await sheet.range('A1').setValues([['06:45:30.500']]);
        await sheet
          .range('B1:E1')
          .setFormulas([['DATE(2024,2,29)+TIMEVALUE(A1)', 'HOUR(B1)', 'MINUTE(B1)', 'SECOND(B1)']]);
        await sheet.range('B1').setStyle({ numberFormat: 'hh:mm:ss' });
        const read = () => sheet.range('B1:E1').getDisplayValues();
        const initial = await read();
        await sheet.range('A1').setValues([['23:59:59.500']]);
        const midnight = await read();
        await sheet.range('A1').setValues([['24:00']]);
        const rejected = await read();
        await book.undo();
        const undone = await read();
        await book.redo();
        await app.open(book.id);
        book = app.getWorkbook();
        sheet = book.getSheets()[0];
        return { initial, midnight, rejected, undone, reopened: await read() };
      },
      JSON.stringify({ ...createWorkbookFile(), dateSystem }),
    );
    expect(result.initial).toEqual([['06:45:31', '6', '45', '31']]);
    expect(result.midnight).toEqual([['00:00:00', '0', '0', '0']]);
    expect(result.rejected).toEqual([['#VALUE!', '#VALUE!', '#VALUE!', '#VALUE!']]);
    expect(result.undone).toEqual(result.midnight);
    expect(result.reopened).toEqual(result.rejected);
  });

  test(`working calendar follows holiday edits and reopen in ${dateSystem} mode`, async ({
    page,
  }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async (fileJSON) => {
        const app = window.opensheet;
        await app.load(JSON.parse(fileJSON));
        let book = app.getWorkbook();
        let sheet = book.getSheets()[0];
        await sheet.range('A1:B1').setFormulas([['DATE(2024,1,5)', 'DATE(2024,1,9)']]);
        await sheet
          .range('A2:C2')
          .setFormulas([['DATE(2024,1,8)', 'DATE(2024,1,8)', 'DATE(2024,1,7)']]);
        await sheet
          .range('D1:E1')
          .setFormulas([['WORKDAY(A1,1,A2:C2)', 'NETWORKDAYS(A1,B1,A2:C2)']]);
        await sheet.range('D1').setStyle({ numberFormat: 'yyyy-mm-dd' });
        const read = () => sheet.range('D1:E1').getDisplayValues();
        const before = await read();
        await sheet.range('B2').setFormulas([['DATE(2024,1,9)']]);
        const changed = await read();
        await book.undo();
        const undone = await read();
        await book.redo();
        await app.open(book.id);
        book = app.getWorkbook();
        sheet = book.getSheets()[0];
        return { before, changed, undone, reopened: await read() };
      },
      JSON.stringify({ ...createWorkbookFile(), dateSystem }),
    );
    expect(result.before).toEqual([['2024-01-09', '2']]);
    expect(result.changed).toEqual([['2024-01-10', '1']]);
    expect(result.undone).toEqual(result.before);
    expect(result.reopened).toEqual(result.changed);
  });

  test(`custom weekend and holiday edits recalculate in ${dateSystem} mode`, async ({ page }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async (fileJSON) => {
        const app = window.opensheet;
        await app.load(JSON.parse(fileJSON));
        const book = app.getWorkbook();
        const [sheet] = book.getSheets();
        await sheet.range('A1:C1').setValues([['2024-01-05', '2024-01-09', 7]]);
        await sheet.range('A2:B2').setValues([['2024-01-08', '2024-01-08']]);
        await sheet
          .range('D1:F1')
          .setFormulas([
            [
              'WORKDAY.INTL(A1,1,C1,A2:B2)',
              'NETWORKDAYS.INTL(A1,B1,C1,A2:B2)',
              'WORKDAY.INTL(A1,1,,A2:B2)',
            ],
          ]);
        await sheet.range('D1').setStyle({ numberFormat: 'yyyy-mm-dd' });
        await sheet.range('F1').setStyle({ numberFormat: 'yyyy-mm-dd' });
        const read = () => sheet.range('D1:F1').getDisplayValues();
        const before = await read();
        await sheet.range('C1').setValues([['0000001']]);
        const custom = await read();
        await sheet.range('B2').setValues([['2024-01-06']]);
        const holiday = await read();
        await book.undo();
        const undone = await read();
        await book.redo();
        await app.open(book.id);
        const [reopened] = app.getWorkbook().getSheets();
        return {
          before,
          custom,
          holiday,
          undone,
          reopened: await reopened.range('D1:F1').getDisplayValues(),
        };
      },
      JSON.stringify({ ...createWorkbookFile(), dateSystem }),
    );
    expect(result.before).toEqual([['2024-01-07', '2', '2024-01-09']]);
    expect(result.custom).toEqual([['2024-01-06', '3', '2024-01-09']]);
    expect(result.holiday).toEqual([['2024-01-09', '2', '2024-01-09']]);
    expect(result.undone).toEqual(result.custom);
    expect(result.reopened).toEqual(result.holiday);
  });

  test(`month formulas follow a changed input and reopen in ${dateSystem} mode`, async ({
    page,
  }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async (fileJSON) => {
        const app = window.opensheet;
        await app.load(JSON.parse(fileJSON));
        let book = app.getWorkbook();
        let sheet = book.getSheets()[0];
        await sheet.range('A1:B1').setValues([['2024-01-30', 1]]);
        await sheet.range('C1:D1').setFormulas([['EDATE(A1,B1)', 'EOMONTH(A1,B1)']]);
        await sheet.range('C1:D1').setStyle({ numberFormat: 'yyyy-mm-dd' });
        const before = await sheet.range('C1:D1').getDisplayValues();
        await sheet.range('B1').setValues([[-1]]);
        const changed = await sheet.range('C1:D1').getDisplayValues();
        await book.undo();
        const undone = await sheet.range('C1:D1').getDisplayValues();
        await book.redo();
        await app.open(book.id);
        book = app.getWorkbook();
        sheet = book.getSheets()[0];
        return { before, changed, undone, reopened: await sheet.range('C1:D1').getDisplayValues() };
      },
      JSON.stringify({ ...createWorkbookFile(), dateSystem }),
    );
    expect(result.before).toEqual([['2024-02-29', '2024-02-29']]);
    expect(result.changed).toEqual([['2023-12-30', '2023-12-31']]);
    expect(result.undone).toEqual(result.before);
    expect(result.reopened).toEqual(result.changed);
  });

  test(`week formulas follow a changed date and reopen in ${dateSystem} mode`, async ({ page }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async (fileJSON) => {
        const app = window.opensheet;
        await app.load(JSON.parse(fileJSON));
        const book = app.getWorkbook();
        const sheet = book.getSheets()[0];
        await sheet.range('A1').setValues([['2021-01-01']]);
        await sheet
          .range('B1:E1')
          .setFormulas([['WEEKDAY(A1,2)', 'WEEKNUM(A1)', 'WEEKNUM(A1,21)', 'ISOWEEKNUM(A1)']]);
        const read = () => sheet.range('B1:E1').getValues();
        const before = await read();
        await sheet.range('A1').setValues([['2021-01-04']]);
        const changed = await read();
        await book.undo();
        const undone = await read();
        await book.redo();
        await app.open(book.id);
        const reopened = await app.getWorkbook().getSheets()[0].range('B1:E1').getValues();
        return { before, changed, undone, reopened };
      },
      JSON.stringify({ ...createWorkbookFile(), dateSystem }),
    );
    expect(result.before).toEqual([[5, 1, 53, 53]]);
    expect(result.changed).toEqual([[1, 2, 1, 1]]);
    expect(result.undone).toEqual(result.before);
    expect(result.reopened).toEqual(result.changed);
  });

  test(`DAYS360 recalculates month-end dates through history and reopen (${dateSystem})`, async ({
    page,
  }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async (fileJSON) => {
        const app = window.opensheet;
        await app.load(JSON.parse(fileJSON));
        const book = app.getWorkbook();
        const [sheet] = book.getSheets();
        await sheet.range('A1:B1').setFormulas([['DATE(2024,2,29)', 'DATE(2024,3,31)']]);
        await sheet
          .range('C1:E1')
          .setFormulas([['DAYS360(A1,B1)', 'DAYS360(A1,B1,TRUE)', 'DAYS360(B1,A1)']]);
        const read = () => sheet.range('C1:E1').getValues();
        const before = await read();
        await sheet.range('A1').setFormulas([['DATE(2024,2,28)']]);
        const changed = await read();
        await book.undo();
        const undone = await read();
        await book.redo();
        await app.open(book.id);
        const reopened = await app.getWorkbook().getSheets()[0].range('C1:E1').getValues();
        return { before, changed, undone, reopened };
      },
      JSON.stringify({ ...createWorkbookFile(), dateSystem }),
    );
    expect(result).toEqual({
      before: [[30, 31, -31]],
      changed: [[33, 32, -32]],
      undone: [[30, 31, -31]],
      reopened: [[33, 32, -32]],
    });
  });

  test(`YEARFRAC tracks all five bases through edits and reopen (${dateSystem})`, async ({
    page,
  }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async (fileJSON) => {
        const app = window.opensheet;
        await app.load(JSON.parse(fileJSON));
        const book = app.getWorkbook();
        const [sheet] = book.getSheets();
        await sheet.range('A1:B1').setValues([['2024-02-29', '2024-03-31']]);
        await sheet
          .range('C1:G1')
          .setFormulas([
            ['YEARFRAC(B1,A1,)', ...[1, 2, 3, 4].map((basis) => `YEARFRAC(A1,B1,${basis})`)],
          ]);
        const read = () => sheet.range('C1:G1').getValues();
        const before = await read();
        await sheet.range('A1').setValues([['2024-02-28']]);
        const changed = await read();
        const undo = await book.undo();
        const undone = await read();
        const redo = await book.redo();
        await app.open(book.id);
        const reopened = await app.getWorkbook().getSheets()[0].range('C1:G1').getValues();
        return { before, changed, undo, undone, redo, reopened };
      },
      JSON.stringify({ ...createWorkbookFile(), dateSystem }),
    );
    const before = [[31 / 360, 31 / 366, 31 / 360, 31 / 365, 31 / 360]];
    const changed = [[33 / 360, 32 / 366, 32 / 360, 32 / 365, 32 / 360]];
    expect(result).toEqual({
      before,
      changed,
      undo: true,
      undone: before,
      redo: true,
      reopened: changed,
    });
  });

  test(`DATEVALUE recalculates ISO text through undo and reopen (${dateSystem})`, async ({
    page,
  }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(
      async (fileJSON) => {
        const app = window.opensheet;
        await app.load(JSON.parse(fileJSON));
        const book = app.getWorkbook();
        const [sheet] = book.getSheets();
        await sheet.range('A1').setValues([['2024-02-29T23:59:59.999']]);
        await sheet.range('B1').setFormulas([['DATEVALUE(A1)']]);
        await sheet.range('B1').setStyle({ numberFormat: 'yyyy-mm-dd' });
        const read = () => sheet.range('B1').getValues();
        const before = await read();
        await sheet.range('A1').setValues([['02/03/2024']]);
        const ambiguous = await read();
        await book.undo();
        const undone = await read();
        await sheet.range('A1').setValues([['2024-03-01 00:05']]);
        await book.undo();
        await book.redo();
        await app.open(book.id);
        const reopened = app.getWorkbook().getSheets()[0].range('B1');
        return {
          before,
          ambiguous,
          undone,
          reopened: await reopened.getValues(),
          display: await reopened.getDisplayValues(),
        };
      },
      JSON.stringify({ ...createWorkbookFile(), dateSystem }),
    );
    const leapDay = dateSystem === '1900' ? 45351 : 43889;
    expect(result).toEqual({
      before: [[leapDay]],
      ambiguous: [[{ error: '#VALUE!' }]],
      undone: [[leapDay]],
      reopened: [[leapDay + 1]],
      display: [['2024-03-01']],
    });
  });

  const corpus = dateSystem === '1900' ? formulaCorpus : date1904Corpus;
  test(`formula semantics survive real Worker storage and reopen (${dateSystem})`, async ({
    page,
  }) => {
    await page.goto('/');
    await page.waitForFunction(() => !!window.opensheet?.selection.get());
    await expect(page.locator('#scene-select')).toBeEnabled();
    const expressions = corpus.map(([expression]) => expression);
    const values = await page.evaluate(
      async ({ expressions, fileJSON, lookupInputs, orderedInputs, horizontalInputs }) => {
        const app = window.opensheet;
        await app.ready();
        await app.load(JSON.parse(fileJSON));
        const book = app.getWorkbook();
        const sheet = book.getSheets()[0];
        await sheet.range('A1:A7').setValues([[true], ['7'], [2], [null], [''], [null], [false]]);
        await sheet.range('D1:E5').setValues(lookupInputs);
        await sheet.range('G1:I5').setValues(orderedInputs);
        await sheet.range('J1:N4').setValues(horizontalInputs);
        await sheet.range('A6').setFormulas([['1/0']]);
        await sheet
          .range(`B1:B${expressions.length}`)
          .setFormulas(expressions.map((expression) => [expression]));
        const initial = await sheet.range(`B1:B${expressions.length}`).getValues();
        await app.open(book.id);
        const restored = await app
          .getWorkbook()
          .getSheets()[0]
          .range(`B1:B${expressions.length}`)
          .getValues();
        return { initial, restored };
      },
      {
        expressions,
        lookupInputs: formulaLookupInputs,
        orderedInputs: orderedLookupInputs,
        horizontalInputs: horizontalLookupInputs,
        fileJSON: JSON.stringify({
          ...createWorkbookFile({
            sheets: [{ name: 'Semantics', rows: Math.max(100, corpus.length) }],
          }),
          dateSystem,
        }),
      },
    );
    const expected = corpus.map(([, value]) => [value]);
    expect(values.initial).toEqual(expected);
    expect(values.restored).toEqual(expected);
  });
}
