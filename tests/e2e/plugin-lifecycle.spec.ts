import { expect, test } from '@playwright/test';
import type { Plugin } from '@opensheetjs/plugin-sdk';

test('removing a plugin cancels its Worker read without cancelling a host read', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const [sheet] = book.getSheets();
    await sheet.range('A1:B1').setValues([[42, 19]]);
    const revision = book.revision;
    const plugin: Plugin<{ read(): Promise<{ values: unknown[][] }> }> = {
      id: 'example.worker-read',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: ['workbook.read'],
      setup(ctx) {
        return {
          api: {
            read: () => ctx.workbook.readRange({ sheetId: sheet.id, ...sheet.range('A1').bounds }),
          },
        };
      },
    };
    app.use(plugin);
    const worker = (book as unknown as { worker: Worker }).worker;
    const send = worker.postMessage;
    const reads: number[] = [];
    const cancelled: number[] = [];
    worker.postMessage = (...args: [unknown, (Transferable[] | StructuredSerializeOptions)?]) => {
      const request = args[0] as { method: string; id: number; args: unknown[] };
      if (request.method === 'read') reads.push(request.id);
      if (request.method === 'cancelRequest') cancelled.push(request.args[0] as number);
      Reflect.apply(send, worker, args);
    };
    try {
      const api = app.plugins.get<{ read(): Promise<unknown> }>(plugin.id)!;
      const pluginRead = api.read().then(
        () => 'resolved',
        (error: { code: string }) => error.code,
      );
      const hostRead = sheet.range('B1').getValues();
      app.plugins.remove(plugin.id);
      const result = {
        pluginCode: await pluginRead,
        host: await hostRead,
        targeted: cancelled.length === 1 && cancelled[0] === reads[0] && reads[0] !== reads[1],
      };
      app.use(plugin);
      const next = await app.plugins.get<{ read(): Promise<unknown> }>(plugin.id)!.read();
      return { ...result, next, revisionUnchanged: book.revision === revision };
    } finally {
      worker.postMessage = send;
    }
  });
  expect(result).toEqual({
    pluginCode: 'PLUGIN_CONFLICT',
    host: [[19]],
    targeted: true,
    next: { values: [[42]] },
    revisionUnchanged: true,
  });
});

test('workbook replacement revokes a stalled snapshot before the new plugin reads', async ({
  page,
}) => {
  await page.goto('/#budget');
  await expect(page.locator('#scene-title')).toHaveText('Budget Simulator', { timeout: 15_000 });
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const file = await book.toJSON();
    const plugin: Plugin<{ snapshot(): ReturnType<typeof book.toJSON> }> = {
      id: 'example.pending-snapshot',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: ['workbook.read'],
      setup(ctx) {
        return { api: { snapshot: ctx.workbook.toJSON } };
      },
    };
    app.use(plugin);
    let release!: () => void;
    const gate = new Promise<void>((resolve) => {
      release = resolve;
    });
    let signal: AbortSignal | undefined;
    book.toJSON = async (options) => {
      signal = options?.signal;
      await gate;
      throw new Error('late snapshot failure');
    };
    try {
      const previous = app.plugins.get<{ snapshot(): ReturnType<typeof book.toJSON> }>(plugin.id)!;
      const outcome = previous.snapshot().then(
        () => 'resolved',
        (error: { code: string }) => error.code,
      );
      await app.load(file);
      const next = app.plugins.get<{ snapshot(): ReturnType<typeof book.toJSON> }>(plugin.id)!;
      const snapshot = await next.snapshot();
      return {
        cancelled: await outcome,
        aborted: signal?.aborted,
        reinstated: previous !== next,
        sheets: snapshot.sheets.map((sheet) => sheet.name),
      };
    } finally {
      release();
    }
  });
  expect(result).toMatchObject({ cancelled: 'PLUGIN_CONFLICT', aborted: true, reinstated: true });
  expect(result.sheets.length).toBeGreaterThan(0);
});

test('rejecting error observers preserve plugin rollback, toolbar actions and removal', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async (url) => {
    const { PluginRegistry }: typeof import('@opensheetjs/plugin-sdk') = await import(
      /* @vite-ignore */ url
    );
    const book = window.opensheet.getWorkbook();
    const actions = new Map<string, () => void | Promise<void>>();
    const reported: string[] = [];
    const unhandled: string[] = [];
    const cleaned: string[] = [];
    const listener = (event: PromiseRejectionEvent) => {
      unhandled.push(String(event.reason));
      event.preventDefault();
    };
    window.addEventListener('unhandledrejection', listener);
    const host: import('@opensheetjs/plugin-sdk').PluginHost = {
      getWorkbook: () => book,
      getSelection: () => null,
      addToolbar(action) {
        actions.set(action.id, action.run);
        return () => void actions.delete(action.id);
      },
      notify() {},
      async onError(error) {
        reported.push(this === host ? (error as Error).message : 'incorrect receiver');
        throw new Error('observer rejected');
      },
    };
    const registry = new PluginRegistry(host);
    const register = (failSetup: boolean): Plugin => ({
      id: 'example.error-observer',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: ['ui.toolbar'],
      setup(ctx) {
        ctx.ui.toolbar.add({
          id: 'action',
          label: 'Action',
          async run() {
            throw new Error('action rejected');
          },
        });
        ctx.addCleanup(() => {
          cleaned.push(failSetup ? 'rollback' : 'removed');
        });
        ctx.addCleanup(() => {
          throw new Error(failSetup ? 'rollback cleanup threw' : 'removal cleanup threw');
        });
        if (failSetup) throw new Error('setup threw');
        return {
          async dispose() {
            throw new Error('disposer rejected');
          },
        };
      },
    });
    try {
      let setupError = '';
      const broken = register(true);
      try {
        registry.use([broken]);
      } catch (error) {
        setupError = (error as Error).message;
      }
      const rolledBack = !registry.has(broken.id) && !actions.has('action');
      const valid = register(false);
      registry.use([valid]);
      const run = actions.get('action')!;
      await run();
      registry.remove(valid.id);
      await run();
      const removed = !registry.has(valid.id) && !actions.has('action');
      registry.use([valid]);
      const reinstalled = registry.has(valid.id) && actions.has('action');
      registry.dispose();
      await new Promise<void>((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
      );
      return { setupError, rolledBack, removed, reinstalled, cleaned, reported, unhandled };
    } finally {
      window.removeEventListener('unhandledrejection', listener);
      registry.dispose();
    }
  }, `/@fs${process.cwd()}/packages/plugin-sdk/src/index.ts`);
  expect(result).toEqual({
    setupError: 'setup threw',
    rolledBack: true,
    removed: true,
    reinstalled: true,
    cleaned: ['rollback', 'removed', 'removed'],
    reported: [
      'rollback cleanup threw',
      'setup threw',
      'action rejected',
      'removal cleanup threw',
      'disposer rejected',
      'removal cleanup threw',
      'disposer rejected',
    ],
    unhandled: [],
  });
});

test('plugins own separate commit subscriptions when they share a callback', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let received = 0;
    const shared = () => {
      received++;
    };
    const definitions = ['example.first-listener', 'example.second-listener'].map(
      (id): Plugin => ({
        id,
        version: '0.1.0',
        apiVersion: '^0.1.0',
        capabilities: ['events'],
        setup(ctx) {
          ctx.onCommit(shared);
        },
      }),
    );
    const book = app.getWorkbook();
    app.use(definitions);
    const removeHostListener = book.onCommit(shared);
    const write = async (value: number) => {
      await app
        .getWorkbook()
        .getSheets()[0]
        .range('A1')
        .setValues([[value]]);
      return received;
    };
    const both = await write(101);
    app.plugins.remove(definitions[0].id);
    const remaining = await write(102);
    removeHostListener();
    const restored: number[] = [];
    for (const value of [103, 104, 105]) {
      await app.open(book.id);
      restored.push(await write(value));
    }
    app.plugins.remove(definitions[1].id);
    const removed = await write(106);
    return {
      both,
      remaining,
      restored,
      removed,
      saved: await app.getWorkbook().getSheets()[0].range('A1').getValues(),
    };
  });
  expect(result).toEqual({
    both: 3,
    remaining: 5,
    restored: [6, 7, 8],
    removed: 8,
    saved: [[106]],
  });
});

test('a plugin installed from a commit listener receives only later commits', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const book = app.getWorkbook();
    const calls: string[] = [];
    const successor: Plugin = {
      id: 'example.successor',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: ['events'],
      setup(ctx) {
        ctx.onCommit(({ revision }) => calls.push(`new:${revision}`));
      },
    };
    const waiting: Plugin = {
      id: 'example.waiting',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: ['events'],
      setup(ctx) {
        ctx.onCommit(({ revision }) => calls.push(`waiting:${revision}`));
      },
    };
    const original: Plugin = {
      id: 'example.original',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: ['events'],
      setup(ctx) {
        ctx.onCommit(({ revision }) => {
          calls.push(`old:${revision}`);
          app.plugins.remove(original.id);
          app.plugins.remove(waiting.id);
          app.use(successor);
        });
      },
    };
    app.use([original, waiting]);
    const revision = book.revision;
    const cell = book.getSheets()[0].range('A1');
    await cell.setValues([[101]]);
    await cell.setValues([[102]]);
    app.plugins.remove(successor.id);
    await cell.setValues([[103]]);
    return { revision, calls };
  });
  expect(result.calls).toEqual([`old:${result.revision + 1}`, `new:${result.revision + 2}`]);
});

test('removal keeps the original returned disposer and receiver', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(() => {
    const calls: string[] = [];
    const resource = {
      marker: 'original',
      dispose() {
        calls.push(this.marker);
      },
    };
    window.opensheet.use({
      id: 'example.disposer',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: [],
      setup() {
        return resource;
      },
    });
    resource.dispose = () => calls.push('replacement');
    window.opensheet.plugins.remove('example.disposer');
    return calls;
  });
  expect(result).toEqual(['original']);
});

test('rejects asynchronous setup and removes resources before its continuation', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const errors: string[] = [];
    const unhandled: string[] = [];
    const listener = (event: PromiseRejectionEvent) => {
      unhandled.push(String(event.reason));
      event.preventDefault();
    };
    window.addEventListener('unhandledrejection', listener);
    app.on('plugin:error', (error) => errors.push((error as Error).message));
    let message = '';
    try {
      app.use({
        id: 'example.async-setup',
        version: '0.1.0',
        apiVersion: '^0.1.0',
        capabilities: ['ui.toolbar'],
        setup: (async (ctx: any) => {
          ctx.ui.toolbar.add({ id: 'async-first', label: 'First', run() {} });
          await Promise.resolve();
          ctx.ui.toolbar.add({ id: 'async-late', label: 'Late', run() {} });
        }) as any,
      });
    } catch (error) {
      message = (error as Error).message;
    }
    await new Promise((resolve) => setTimeout(resolve, 10));
    window.removeEventListener('unhandledrejection', listener);
    return {
      message,
      errors,
      unhandled,
      installed: app.plugins.has('example.async-setup'),
      first: !!document.querySelector('[data-action="async-first"]'),
      late: !!document.querySelector('[data-action="async-late"]'),
    };
  });
  expect(result.message).toContain('setup must be synchronous');
  expect(result.errors).toEqual(
    expect.arrayContaining([expect.stringContaining('no longer active')]),
  );
  expect(result.unhandled).toEqual([]);
  expect(result.installed).toBe(false);
  expect(result.first).toBe(false);
  expect(result.late).toBe(false);
});

test('plugins installed through the registry survive workbook replacement in dependency order', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const order: string[] = [];
    const dependency = {
      id: 'example.direct-dependency',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: [] as never[],
      setup() {
        order.push('dependency');
      },
    };
    const dependent = {
      id: 'example.direct-dependent',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      requires: ['example.direct-dependency'],
      capabilities: [] as never[],
      setup() {
        order.push('dependent');
      },
    };
    app.plugins.use([dependent, dependency]);
    const copy = app.plugins.definitions();
    const copied = copy.find((item) => item.id === 'example.direct-dependent')!;
    copied.requires!.length = 0;
    dependency.id = 'example.changed';
    await app.load(await app.getWorkbook().toJSON());
    let dependencyError = '';
    try {
      app.plugins.remove('example.direct-dependency');
    } catch (error) {
      dependencyError = (error as Error).message;
    }
    return {
      order,
      dependency: app.plugins.has('example.direct-dependency'),
      dependent: app.plugins.has('example.direct-dependent'),
      changed: app.plugins.has('example.changed'),
      dependencyError,
    };
  });
  expect(result.order).toEqual(['dependency', 'dependent', 'dependency', 'dependent']);
  expect(result.dependency).toBe(true);
  expect(result.dependent).toBe(true);
  expect(result.changed).toBe(false);
  expect(result.dependencyError).toContain('depend');
});

for (const format of ['json', 'binary'] as const) {
  test(`reports plugin failure after committed ${format} import without rejecting the import`, async ({
    page,
  }) => {
    await page.goto('/');
    await expect(page.locator('#scene-select')).toBeEnabled();
    const result = await page.evaluate(async (format) => {
      const app = window.opensheet;
      const errors: string[] = [];
      let installs = 0;
      app.on('plugin:error', (error) => errors.push((error as Error).message));
      app.use({
        id: 'example.import-restore',
        version: '0.1.0',
        apiVersion: '^0.1.0',
        capabilities: [],
        setup() {
          if (++installs > 1) throw new Error('import plugin restore failed');
        },
      });
      const book = app.getWorkbook();
      await book
        .getSheets()[0]
        .range('A1')
        .setValues([[123]]);
      let saved: string | Blob;
      if (format === 'json') saved = JSON.stringify(await book.toJSON());
      else {
        const parts: Uint8Array[] = [];
        for await (const chunk of book.streamBinary()) parts.push(chunk);
        saved = new Blob(parts as BlobPart[]);
      }
      await book
        .getSheets()[0]
        .range('A1')
        .setValues([[456]]);
      if (format === 'json') await app.loadJSON(saved as string);
      else await app.loadBinary(saved as Blob);
      const current = app.getWorkbook();
      const loaded = await current.getSheets()[0].range('A1').getValues();
      await app.open(current.id);
      return {
        loaded,
        reopened: await app.getWorkbook().getSheets()[0].range('A1').getValues(),
        installs,
        installed: app.plugins.has('example.import-restore'),
        errors,
      };
    }, format);
    expect(result.loaded).toEqual([[123]]);
    expect(result.reopened).toEqual([[123]]);
    expect(result.installs).toBe(2);
    expect(result.installed).toBe(false);
    expect(result.errors).toContain('import plugin restore failed');
  });
}

test('reports plugin restoration failures without misreporting workbook replacement', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let badInstalls = 0,
      goodInstalls = 0,
      dependentInstalls = 0;
    const errors: string[] = [];
    app.on('plugin:error', (error) => errors.push((error as Error).message));
    const bad = {
      id: 'example.bad-restore',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: ['ui.toolbar'] as 'ui.toolbar'[],
      setup(ctx: any) {
        badInstalls++;
        ctx.ui.toolbar.add({ id: 'bad-restore', label: 'Bad restore', run() {} });
        if (badInstalls > 1) throw new Error('plugin restore failed');
      },
    };
    const dependent = {
      id: 'example.dependent-restore',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      requires: ['example.bad-restore'],
      capabilities: [] as never[],
      setup() {
        dependentInstalls++;
      },
    };
    const good = {
      id: 'example.good-restore',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: [] as never[],
      setup() {
        goodInstalls++;
      },
    };
    app.use([dependent, good, bad]);
    const old = app.getWorkbook();
    await old
      .getSheets()[0]
      .range('A1')
      .setValues([[123]]);
    const saved = await old.toJSON();
    await old
      .getSheets()[0]
      .range('A1')
      .setValues([[456]]);
    await app.load(saved);
    const current = app.getWorkbook();
    const loaded = await current.getSheets()[0].range('A1').getValues();
    const id = current.id;
    await app.open(id);
    return {
      changed: old.id !== id,
      loaded,
      reopened: await app.getWorkbook().getSheets()[0].range('A1').getValues(),
      badInstalls,
      goodInstalls,
      dependentInstalls,
      bad: app.plugins.has('example.bad-restore'),
      dependent: app.plugins.has('example.dependent-restore'),
      good: app.plugins.has('example.good-restore'),
      actionPresent: !!document.querySelector('[data-action="bad-restore"]'),
      errors,
    };
  });
  expect(result.changed).toBe(true);
  expect(result.loaded).toEqual([[123]]);
  expect(result.reopened).toEqual([[123]]);
  expect(result.badInstalls).toBe(2);
  expect(result.goodInstalls).toBe(3);
  expect(result.dependentInstalls).toBe(1);
  expect(result.bad).toBe(false);
  expect(result.dependent).toBe(false);
  expect(result.good).toBe(true);
  expect(result.actionPresent).toBe(false);
  expect(result.errors).toEqual(
    expect.arrayContaining([
      expect.stringContaining('plugin restore failed'),
      expect.stringContaining('could not restore dependency'),
    ]),
  );
});

test('workbook replacement reinstalls only the latest definition after uninstall and reinstall', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let oldInstalls = 0,
      newInstalls = 0;
    const definition = (setup: () => void) => ({
      id: 'example.reinstall',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: [] as never[],
      setup,
    });
    app.use(
      definition(() => {
        oldInstalls++;
      }),
    );
    app.plugins.remove('example.reinstall');
    app.use(
      definition(() => {
        newInstalls++;
      }),
    );
    await app.load(await app.getWorkbook().toJSON());
    return { oldInstalls, newInstalls, installed: app.plugins.has('example.reinstall') };
  });
  expect(result).toEqual({ oldInstalls: 1, newInstalls: 2, installed: true });
});

test('workbook replacement reinstalls the original plugin declaration', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    const contexts: any[] = [];
    const plugin = {
      id: 'example.stable',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: ['workbook.read'] as ('workbook.read' | 'selection.read')[],
      setup(ctx: any) {
        contexts.push(ctx);
      },
    };
    app.use(plugin);
    plugin.id = 'example.changed';
    plugin.capabilities.push('selection.read');
    await app.load(await app.getWorkbook().toJSON());
    let oldError = '',
      capabilityError = '';
    try {
      contexts[0].workbook.getMetadata();
    } catch (error) {
      oldError = (error as Error).message;
    }
    try {
      contexts[1].selection.get();
    } catch (error) {
      capabilityError = (error as Error).message;
    }
    return {
      count: contexts.length,
      original: app.plugins.has('example.stable'),
      changed: app.plugins.has('example.changed'),
      oldError,
      capabilityError,
    };
  });
  expect(result.count).toBe(2);
  expect(result.original).toBe(true);
  expect(result.changed).toBe(false);
  expect(result.oldError).toContain('no longer active');
  expect(result.capabilityError).toContain('did not declare');
});

test('rolls back a plugin that attempts reentrant installation', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(() => {
    const app = window.opensheet;
    let error = '';
    try {
      app.use({
        id: 'example.outer',
        version: '0.1.0',
        apiVersion: '^0.1.0',
        capabilities: ['ui.toolbar'],
        setup(ctx) {
          ctx.ui.toolbar.add({ id: 'reentrant-check', label: 'Reentrant check', run() {} });
          app.use({
            id: 'example.inner',
            version: '0.1.0',
            apiVersion: '^0.1.0',
            capabilities: [],
            setup() {},
          });
        },
      });
    } catch (e) {
      error = (e as Error).message;
    }
    return {
      error,
      outer: app.plugins.has('example.outer'),
      inner: app.plugins.has('example.inner'),
      removed: !document.querySelector('[data-action="reentrant-check"]'),
    };
  });
  expect(result.error).toContain('mutation is already in progress');
  expect(result.outer).toBe(false);
  expect(result.inner).toBe(false);
  expect(result.removed).toBe(true);
});

test('uninstalling a plugin revokes its retained context and removes its toolbar action', async ({
  page,
}) => {
  await page.goto('/');
  await expect(page.locator('#scene-select')).toBeEnabled();
  const result = await page.evaluate(async () => {
    const app = window.opensheet;
    let context: any;
    let actions = 0;
    app.use({
      id: 'example.lifecycle-check',
      version: '0.1.0',
      apiVersion: '^0.1.0',
      capabilities: ['ui.toolbar', 'workbook.read'],
      setup(ctx) {
        context = ctx;
        ctx.ui.toolbar.add({
          id: 'lifecycle-check',
          label: 'Lifecycle check',
          run: () => {
            actions++;
          },
        });
      },
    });
    const button = document.querySelector<HTMLButtonElement>('[data-action="lifecycle-check"]')!;
    button.click();
    await new Promise((resolve) => setTimeout(resolve, 0));
    app.plugins.remove('example.lifecycle-check');
    button.click();
    let error = '';
    try {
      context.workbook.toJSON();
    } catch (e) {
      error = (e as Error).message;
    }
    return { actions, error, removed: !document.querySelector('[data-action="lifecycle-check"]') };
  });
  expect(result.actions).toBe(1);
  expect(result.error).toContain('no longer active');
  expect(result.removed).toBe(true);
});
