import { workbookTool } from './workbook-tools.js';
import { expect, test } from '@playwright/test';

test('find leaves Enter and Escape to an active composition', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheets()[0]
      .range('D3')
      .setValues([['预算审批']]);
    const search = book.search.bind(book);
    let calls = 0;
    book.search = async (...args) => {
      document.body.dataset.searchCalls = String(++calls);
      if (calls === 1) {
        await new Promise<void>((resolve) => {
          args[3]?.signal?.addEventListener(
            'abort',
            () => {
              document.body.dataset.searchAborted = 'true';
              resolve();
            },
            { once: true },
          );
        });
      }
      return search(...args);
    };
  });
  const body = page.locator('body');
  const find = page.locator('#find');
  const initial = await page.evaluate(() => window.opensheet.selection.get());
  await find.fill('Brand');
  await find.press('Enter');
  await expect(body).toHaveAttribute('data-search-calls', '1');
  await find.dispatchEvent('compositionstart');
  await expect(body).toHaveAttribute('data-search-aborted', 'true');
  await find.evaluate((input: HTMLInputElement) => {
    input.value = '预算';
    input.dispatchEvent(
      new InputEvent('input', {
        bubbles: true,
        isComposing: true,
        inputType: 'insertCompositionText',
      }),
    );
  });
  await find.press('Enter');
  await find.press('Shift+Enter');
  await find.press('Escape');
  await expect(body).toHaveAttribute('data-search-calls', '1');
  await expect(find).toBeFocused();
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(initial);

  await find.dispatchEvent('compositionend');
  await find.fill('预算审批');
  await find.press('Enter');
  await expect(body).toHaveAttribute('data-search-calls', '2');
  await expect(page.getByRole('textbox', { name: 'Cell address' })).toHaveValue('D3');

  await find.dispatchEvent('compositionstart');
  await page.getByRole('combobox', { name: 'Formula bar' }).focus();
  await find.fill('预算');
  await find.press('Shift+Enter');
  await expect(body).toHaveAttribute('data-search-calls', '3');
});

test('search uses current row identities after insertion, undo and reopen', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    let sheet = book.getSheets()[0];
    await sheet.range('A1:A3').setValues([['needle'], ['other'], ['needle']]);
    const before = await book.search(sheet.id, 'needle');
    await sheet.insertRows(0, 2);
    const inserted = await book.search(sheet.id, 'needle');
    await book.undo();
    const undone = await book.search(sheet.id, 'needle');
    await book.redo();
    const id = book.id;
    await app.open(id);
    book = app.getWorkbook();
    sheet = book.getSheets()[0];
    const reopened = await book.search(sheet.id, 'needle');
    return { before, inserted, undone, reopened };
  });
  expect(result).toEqual({
    before: { count: 2, match: { row: 0, column: 0 } },
    inserted: { count: 2, match: { row: 2, column: 0 } },
    undone: { count: 2, match: { row: 0, column: 0 } },
    reopened: { count: 2, match: { row: 2, column: 0 } },
  });
});

test('finds formatted values and clearly replaces only case-sensitive literal text', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(async () => {
    const sheet = window.opensheet.getWorkbook().getSheets()[0];
    await sheet.range('A1:A2').setValues([['Alpha alpha'], [42]]);
    await sheet.range('A2').setStyle({ numberFormat: '0.00' });
    await sheet.range('B1').setFormulas([['"Alpha"']]);
  });
  await page.locator('#find').fill('42.00');
  await page.locator('#find-next').click();
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(1);
  await page.locator('#find').fill('Alpha');
  await page.getByRole('button', { name: 'Match case', exact: true }).click();
  await workbookTool(page, 'replace');
  await expect(
    page.getByRole('dialog').getByRole('checkbox', { name: 'Match case' }),
  ).toBeChecked();
  await page.getByLabel('Replace with').fill('Omega');
  await page.getByRole('button', { name: 'Replace all' }).click();
  await expect(page.getByRole('dialog')).not.toBeVisible();
  await expect
    .poll(() =>
      page.evaluate(() => window.opensheet.getWorkbook().getSheets()[0].range('A1:B1').getValues()),
    )
    .toEqual([['Omega alpha', 'Alpha']]);
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect(
    await page.evaluate(() =>
      window.opensheet.getWorkbook().getSheets()[0].range('A1:B1').getValues(),
    ),
  ).toEqual([['Alpha alpha', 'Alpha']]);
});

test('failed oversized replacement preserves both pages and undo history in the real Worker', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const result = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.getSheets()[0];
    const longText = 'a'.repeat(32768);
    await sheet.range('A1').setValues([['a']]);
    await sheet.range('A100').setValues([[longText]]);
    const revision = book.revision;
    let code = '';
    try {
      await book.replaceText(sheet.id, 'a', 'x'.repeat(32768), {
        startRow: 0,
        endRow: 100,
        startColumn: 0,
        endColumn: 1,
      });
    } catch (error) {
      code = (error as { code?: string }).code ?? '';
    }
    const after = {
      revision: book.revision,
      first: await sheet.range('A1').getValues(),
      last: await sheet.range('A100').getValues(),
    };
    const undo = await book.undo();
    const undone = await sheet.range('A100').getValues();
    return { code, revision, after, undo, undone, longText };
  });
  expect(result).toMatchObject({
    code: 'LIMIT_EXCEEDED',
    after: { revision: result.revision, first: [['a']], last: [[result.longText]] },
    undo: true,
    undone: [[null]],
  });
});

test('replace can follow the captured selection across stored pages and reordered rows', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet, notes] = book.getSheets();
    await sheet.insertRows(0);
    await sheet.range('A1:A2').setValues([['x'], ['x']]);
    await sheet.range('B1').setFormulas([['"x"']]);
    await sheet.range('C2').setValues([['x']]);
    await sheet.range('A66').setValues([['x'.repeat(32768)]]);
    await sheet.range('A2').setStyle({ bold: true });
    await sheet.range('A2').setNote('keep note');
    await notes.range('A1').setValues([['x']]);
    app.selection.set({
      sheetId: sheet.id,
      startRow: 0,
      endRow: 65,
      startColumn: 0,
      endColumn: 2,
    });
    return {
      book: book.id,
      revision: book.revision,
      style: book.getStyle((await book.getCell(sheet.id, 1, 0))?.styleId),
    };
  });
  await page.getByRole('textbox', { name: 'Find in sheet', exact: true }).fill('x');
  await workbookTool(page, 'replace');
  await page.getByRole('checkbox', { name: 'Within selection (A1:B65)', exact: true }).check();
  await page.getByLabel('Replace with').fill('xx');
  await page.getByRole('button', { name: 'Replace in selection', exact: true }).click();
  await expect(page.getByRole('dialog')).not.toBeVisible();
  const result = await page.evaluate(async (id) => {
    const app = window.opensheet;
    let book = app.getWorkbook();
    const values = async () => {
      const [sheet, notes] = book.getSheets();
      return {
        text: await sheet.range('A1:A2').getValues(),
        formula: await sheet.range('B1').getFormulas(),
        outsideColumn: await sheet.range('C2').getValues(),
        outsideRow: ((await sheet.range('A66').getValues())[0][0] as string).length,
        note: await sheet.range('A2').getNotes(),
        style: book.getStyle((await book.getCell(sheet.id, 1, 0))?.styleId),
        otherSheet: await notes.range('A1').getValues(),
      };
    };
    const revision = book.revision;
    const replaced = await values();
    const range = { startRow: 0, endRow: 65, startColumn: 0, endColumn: 2 };
    const sheetId = book.getSheets()[0].id;
    const noOp = (await book.replaceText(sheetId, 'absent', 'new', range)) === undefined;
    const invalid = await book.replaceText(sheetId, 'xx', 'xx', { ...range, endColumn: 1000 }).then(
      () => 'success',
      (error: { code: string }) => error.code,
    );
    const afterChecks = book.revision;
    await book.undo();
    const undone = await values();
    await book.redo();
    await app.open(id);
    book = app.getWorkbook();
    return { replaced, revision, noOp, invalid, afterChecks, undone, reopened: await values() };
  }, fixture.book);
  expect(result.replaced).toEqual({
    text: [['xx'], ['xx']],
    formula: [['"x"']],
    outsideColumn: [['x']],
    outsideRow: 32768,
    note: [['keep note']],
    style: fixture.style,
    otherSheet: [['x']],
  });
  expect(result.revision).toBe(fixture.revision + 1);
  expect(result.replaced.style).toMatchObject({ bold: true });
  expect(result.noOp).toBe(true);
  expect(result.invalid).toBe('INVALID_RANGE');
  expect(result.afterChecks).toBe(result.revision);
  expect(result.undone).toEqual({ ...result.replaced, text: [['x'], ['x']] });
  expect(result.reopened).toEqual(result.replaced);
});

test('find advances and wraps through real Worker results', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A1:A3')
      .setValues([['needle'], ['other'], ['needle']]);
  });
  await page.locator('#find').fill('needle');
  for (const row of [0, 2, 0]) {
    await page.locator('#find-next').click();
    await expect
      .poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow))
      .toBe(row);
    await expect(page.locator('#notice')).toContainText('2 matching cells');
  }
  await page.getByRole('button', { name: 'Find previous' }).click();
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(2);
  await page.locator('#find').press('Shift+Enter');
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(0);
  expect(
    await page.evaluate(() => {
      const book = window.opensheet.getWorkbook();
      const original = book.search.bind(book);
      let calls = 0;
      book.search = (...args) => {
        calls++;
        return original(...args);
      };
      document.querySelector('#find')!.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: 'Enter',
          shiftKey: true,
          isComposing: true,
          bubbles: true,
        }),
      );
      return calls;
    }),
  ).toBe(0);
});

test('find advances in both directions when a match expands to a merged selection', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('A45:B45').merge();
    await sheet.range('A45').setValues([['merged needle']]);
    await sheet.range('A47').setValues([['merged needle']]);
    return { sheetId: sheet.id, revision: book.revision };
  });
  const merged = {
    sheetId: fixture.sheetId,
    startRow: 44,
    endRow: 45,
    startColumn: 0,
    endColumn: 2,
  };
  const scalar = { ...merged, startRow: 46, endRow: 47, endColumn: 1 };
  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  const selected = () => page.evaluate(() => window.opensheet.selection.get());
  await find.fill('merged needle');
  await find.press('Enter');
  await expect.poll(selected).toEqual(merged);
  await expect(page.locator('#notice')).toContainText('2 matching cells');
  await find.press('Enter');
  await expect.poll(selected).toEqual(scalar);
  await find.press('Enter');
  await expect.poll(selected).toEqual(merged);
  await find.press('Shift+Enter');
  await expect.poll(selected).toEqual(scalar);
  await find.press('Shift+Enter');
  await expect.poll(selected).toEqual(merged);
  await page.evaluate((scalar) => window.opensheet.selection.set(scalar), scalar);
  await page.evaluate((merged) => window.opensheet.selection.set(merged), merged);
  await find.press('Enter');
  await expect(page.locator('.search-wrap')).not.toHaveAttribute('aria-busy', 'true');
  expect(await selected()).toEqual(merged);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(fixture.revision);
});

test('find keeps a captured range while moving between matches and clears it on edits', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const selection = await page.evaluate(async () => {
    const app = window.opensheet;
    const sheet = app.getWorkbook().getSheets()[0];
    await sheet
      .range('A44:A48')
      .setValues([['scope needle'], ['scope needle'], [null], ['scope needle'], ['scope needle']]);
    const selection = {
      sheetId: sheet.id,
      startRow: 44,
      endRow: 47,
      startColumn: 0,
      endColumn: 1,
    };
    app.selection.set(selection);
    return selection;
  });
  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  const scope = page.getByRole('button', { name: 'Find within selection', exact: true });
  const notice = page.locator('#notice');
  const selectedRow = () => page.evaluate(() => window.opensheet.selection.get()?.startRow);
  await find.fill('scope needle');
  await find.press('Enter');
  await expect(notice).toContainText('4 matching cells');
  await expect.poll(selectedRow).toBe(43);
  await page.evaluate((selection) => window.opensheet.selection.set(selection), selection);
  await scope.press('Enter');
  await expect(scope).toHaveAttribute('aria-pressed', 'true');
  await expect(scope).toHaveText('A45:A47');
  await find.press('Enter');
  await expect(notice).toContainText('2 matching cells');
  await expect.poll(selectedRow).toBe(44);
  await find.press('Enter');
  await expect.poll(selectedRow).toBe(46);
  await find.press('Enter');
  await expect.poll(selectedRow).toBe(44);
  await find.press('Shift+Enter');
  await expect.poll(selectedRow).toBe(46);
  await expect(scope).toHaveText('A45:A47');
  await scope.press('Enter');
  await expect(scope).toHaveAttribute('aria-pressed', 'false');
  await find.press('Enter');
  await expect(notice).toContainText('4 matching cells');
  await expect.poll(selectedRow).toBe(43);
  await page.evaluate((selection) => window.opensheet.selection.set(selection), selection);
  await scope.press('Enter');
  await page.evaluate(async () => {
    await window.opensheet
      .getWorkbook()
      .getSheets()[0]
      .range('A46')
      .setValues([['updated']]);
  });
  await expect(scope).toHaveAttribute('aria-pressed', 'false');
  await scope.press('Enter');
  await page.getByRole('tab', { name: 'Notes', exact: true }).click();
  await expect(scope).toHaveAttribute('aria-pressed', 'false');
});

test('find ignores stale results and resets its cursor on sheet or selection changes', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    const second = await book.addSheet('Search second');
    const pending: any[] = [];
    (window as any).searchPending = pending;
    (window as any).secondSheet = second.id;
    book.search = (sheet, query, after, options) =>
      new Promise((resolve) =>
        pending.push({ sheet, query, after, signal: options?.signal, resolve }),
      );
  });
  const initial = await page.evaluate(() => window.opensheet.selection.get());
  await page.locator('#find').fill('old');
  await page.locator('#find-next').click();
  await expect.poll(() => page.evaluate(() => (window as any).searchPending.length)).toBe(1);
  await page.locator('#find').fill('new');
  expect(await page.evaluate(() => (window as any).searchPending[0].signal.aborted)).toBe(true);
  await page.locator('#find-next').click();
  await expect.poll(() => page.evaluate(() => (window as any).searchPending.length)).toBe(2);
  await page.evaluate(() =>
    (window as any).searchPending[1].resolve({ count: 1, match: { row: 4, column: 2 } }),
  );
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(4);
  await page.evaluate(() =>
    (window as any).searchPending[0].resolve({ count: 1, match: { row: 7, column: 3 } }),
  );
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(4);
  await page.locator('#find-next').click();
  await expect.poll(() => page.evaluate(() => (window as any).searchPending.length)).toBe(3);
  expect(await page.evaluate(() => (window as any).searchPending[2].after)).toBeGreaterThanOrEqual(
    0,
  );
  await page.evaluate(() => {
    const selection = window.opensheet.selection.get()!;
    window.opensheet.selection.set({
      ...selection,
      startRow: 1,
      endRow: 2,
      startColumn: 0,
      endColumn: 1,
    });
    (window as any).searchPending[2].resolve({ count: 1, match: { row: 8, column: 2 } });
  });
  expect(await page.evaluate(() => (window as any).searchPending[2].signal.aborted)).toBe(true);
  await page.locator('#find-next').click();
  await expect.poll(() => page.evaluate(() => (window as any).searchPending.length)).toBe(4);
  expect(await page.evaluate(() => (window as any).searchPending[3].after)).toBe(-1);
  await page.evaluate(() => {
    const sheetId = (window as any).secondSheet;
    window.opensheet.selection.set({
      sheetId,
      startRow: 0,
      endRow: 1,
      startColumn: 0,
      endColumn: 1,
    });
    (window as any).searchPending[3].resolve({ count: 1, match: { row: 9, column: 2 } });
  });
  expect(await page.evaluate(() => (window as any).searchPending[3].signal.aborted)).toBe(true);
  await page.locator('#find-next').click();
  await expect.poll(() => page.evaluate(() => (window as any).searchPending.length)).toBe(5);
  expect(await page.evaluate(() => (window as any).searchPending[4].after)).toBe(-1);
  expect(await page.evaluate(() => window.opensheet.selection.get()?.sheetId)).not.toBe(
    initial?.sheetId,
  );
  await page.evaluate(async () => {
    const book = window.opensheet.getWorkbook();
    await book
      .getSheetById((window as any).secondSheet)!
      .range('B1')
      .setValues([['edit']]);
  });
  expect(await page.evaluate(() => (window as any).searchPending[4].signal.aborted)).toBe(true);
  const selection = await page.evaluate(() => window.opensheet.selection.get());
  await page.locator('#find-next').click();
  await expect(page.locator('.search-wrap')).toHaveAttribute('aria-busy', 'true');
  await expect(page.locator('#notice')).toContainText('Searching');
  await expect(page.locator('#find')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.locator('.search-wrap')).not.toHaveAttribute('aria-busy', 'true');
  await expect(page.locator('#notice')).toContainText('Search cancelled');
  expect(await page.evaluate(() => (window as any).searchPending[5].signal.aborted)).toBe(true);
  await page.evaluate(() =>
    (window as any).searchPending[5].resolve({ count: 1, match: { row: 3, column: 2 } }),
  );
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(selection);
  await expect(page.locator('#find')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.getByRole('grid', { exact: true })).toBeFocused();
});

test('find cancels a pending result when the same workbook is reattached', async ({ page }) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const fixture = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet.range('A3').setValues([['reattach needle']]);
    const search = book.search.bind(book);
    book.search = async (...args) => {
      book.search = search;
      const result = await search(...args);
      return new Promise((resolve) => {
        Object.assign(window, {
          releaseFind: () => {
            resolve(result);
            return args[3]?.signal?.aborted;
          },
        });
      });
    };
    return { selection: app.selection.get(), revision: book.revision };
  });
  const find = page.locator('#find');
  const status = page.locator('#notice');
  await find.fill('reattach needle');
  await find.press('Enter');
  await expect(status).toHaveText('Searching… Press Escape to cancel.');
  await page.waitForFunction(() => 'releaseFind' in window);
  await page.evaluate(async () => {
    const app = window.opensheet;
    await app.attachWorkbook(app.getWorkbook());
  });
  await expect(page.locator('.search-wrap')).not.toHaveAttribute('aria-busy', 'true');
  await expect(status).toBeHidden();
  const aborted = await page.evaluate(() => {
    const release = (window as Window & { releaseFind?: () => boolean }).releaseFind;
    return release?.();
  });
  expect(aborted).toBe(true);
  expect(await page.evaluate(() => window.opensheet.selection.get())).toEqual(fixture.selection);
  await expect(status).toBeHidden();
  await expect(find).toHaveValue('reattach needle');
  await find.press('Enter');
  await expect(status).toHaveText('1 matching cells');
  expect(await page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(2);
  expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(fixture.revision);
});

for (const scoped of [true, false]) {
  test(`find resets ${scoped ? 'selection' : 'sheet'} search on attachment replacement`, async ({
    page,
  }) => {
    await page.goto('/#budget');
    await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
    const revision = await page.evaluate(async (scoped) => {
      const app = window.opensheet;
      const book = app.getWorkbook();
      const sheet = book.getSheets()[0];
      await sheet.range('A1:A3').setValues([['needle'], ['other'], ['needle']]);
      if (scoped)
        app.selection.set({
          sheetId: sheet.id,
          startRow: 0,
          endRow: 2,
          startColumn: 0,
          endColumn: 1,
        });
      return book.revision;
    }, scoped);
    const find = page.locator('#find');
    const scope = page.getByRole('button', { name: 'Find within selection' });
    const status = page.locator('#notice');
    if (scoped) await scope.click();
    await find.fill('needle');
    await find.press('Enter');
    await expect(status).toHaveText(scoped ? '1 matching cells' : '2 matching cells');
    await page.evaluate(async () => {
      const app = window.opensheet;
      await app.attachWorkbook(app.getWorkbook());
    });
    await expect(scope).toHaveAttribute('aria-pressed', 'false');
    await expect(status).toBeHidden();
    await find.press('Enter');
    await expect(status).toBeVisible();
    await expect(status).toHaveText('2 matching cells');
    const row = () => page.evaluate(() => window.opensheet.selection.get()?.startRow);
    expect(await row()).toBe(0);
    await find.press('Enter');
    await expect.poll(row).toBe(2);
    expect(await page.evaluate(() => window.opensheet.getWorkbook().revision)).toBe(revision);
  });
}

test('replace retains the captured find range after navigation has moved the active cell', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator');
  const revision = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const sheet = book.getSheets()[0];
    await sheet
      .range('A44:A48')
      .setValues([['needle'], ['needle'], [null], ['needle'], ['needle']]);
    app.selection.set({
      sheetId: sheet.id,
      startRow: 44,
      endRow: 47,
      startColumn: 0,
      endColumn: 1,
    });
    return book.revision;
  });
  const scope = page.getByRole('button', { name: 'Find within selection', exact: true });
  const find = page.getByRole('textbox', { name: 'Find in sheet', exact: true });
  await scope.click();
  await find.fill('needle');
  await find.press('Enter');
  await expect(page.locator('#notice')).toHaveText('2 matching cells');
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(44);
  await find.press('Enter');
  await expect.poll(() => page.evaluate(() => window.opensheet.selection.get()?.startRow)).toBe(46);
  await workbookTool(page, 'replace');
  const dialog = page.getByRole('dialog', { name: 'Replace text', exact: true });
  const within = dialog.getByRole('checkbox', { name: 'Within selection (A45:A47)', exact: true });
  await expect(within).toBeChecked();
  await within.uncheck();
  await expect(dialog.getByRole('button', { name: 'Replace all', exact: true })).toBeEnabled();
  await within.check();
  await dialog.getByLabel('Replace with').fill('updated');
  await dialog.getByRole('button', { name: 'Replace in selection', exact: true }).click();
  await expect(dialog).toBeHidden();
  const current = () =>
    page.evaluate(async () => {
      const book = window.opensheet.getWorkbook();
      return {
        values: await book.getSheets()[0].range('A44:A48').getValues(),
        revision: book.revision,
      };
    });
  expect(await current()).toEqual({
    values: [['needle'], ['updated'], [null], ['updated'], ['needle']],
    revision: revision + 1,
  });
  await expect(scope).toHaveAttribute('aria-pressed', 'false');
  await page.evaluate(() => window.opensheet.getWorkbook().undo());
  expect((await current()).values).toEqual([
    ['needle'],
    ['needle'],
    [null],
    ['needle'],
    ['needle'],
  ]);

  await scope.click();
  const beforeDrift = await current();
  await page.evaluate(() => {
    const book = window.opensheet.getWorkbook();
    // Model a revised view arriving without a local commit event in the playground.
    Object.defineProperty(book, 'revision', { value: book.revision + 1, configurable: true });
    try {
      document.querySelector<HTMLButtonElement>('#replace-text')!.click();
    } finally {
      Reflect.deleteProperty(book, 'revision');
    }
  });
  await expect(dialog).toBeHidden();
  await expect(scope).toHaveAttribute('aria-pressed', 'false');
  await expect(page.locator('#notice')).toHaveText(
    'Search range changed. Select it again before replacing.',
  );
  expect(await current()).toEqual(beforeDrift);
});
