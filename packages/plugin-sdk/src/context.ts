import { OpenSheetError } from '@opensheetjs/core';
import type { Commit, Workbook } from '@opensheetjs/core';
import type { Capability, Plugin, PluginContext, PluginHost } from './types.js';

export function reportPluginError(host: PluginHost, error: unknown) {
  try {
    void Promise.resolve(host.onError(error)).catch(() => {});
  } catch {
    // An error observer cannot interrupt cleanup or create another unhandled error.
  }
}

export function createPluginContext(
  plugin: Plugin,
  host: PluginHost,
  cleanups: Array<() => void>,
  active: { value: boolean },
): PluginContext {
  const id = plugin.id;
  const capabilities = new Set(plugin.capabilities);
  const commitListeners = new WeakMap<Workbook, WeakSet<(commit: Commit) => void>>();
  const assertActive = () => {
    if (!active.value)
      throw new OpenSheetError('PLUGIN_CONFLICT', `Plugin ${id} is no longer active`);
  };
  const require = (cap: Capability) => {
    assertActive();
    if (!capabilities.has(cap))
      throw new OpenSheetError('PLUGIN_CONFLICT', `Plugin ${id} did not declare ${cap}`);
  };
  const context: PluginContext = {
    selection: {
      get() {
        require('selection.read');
        return host.getSelection();
      },
    },
    workbook: {
      getMetadata() {
        require('workbook.read');
        return host.getWorkbook().getMetadata();
      },
      toJSON() {
        require('workbook.read');
        return host
          .getWorkbook()
          .toJSON()
          .then((file) => {
            assertActive();
            return file;
          });
      },
      async readRange(s) {
        require('workbook.read');
        const sheet = host.getWorkbook().getSheetById(s.sheetId);
        if (!sheet) throw new OpenSheetError('INVALID_RANGE', 'Unknown sheet');
        const values = await sheet.range(s).getValues();
        assertActive();
        return { values };
      },
      execute(command) {
        require('workbook.write');
        return host.getWorkbook().execute(command);
      },
    },
    ui: {
      toolbar: {
        add(action) {
          require('ui.toolbar');
          cleanups.push(
            host.addToolbar({
              ...action,
              run() {
                if (!active.value) return;
                try {
                  void Promise.resolve(action.run()).catch((error) =>
                    reportPluginError(host, error),
                  );
                } catch (e) {
                  reportPluginError(host, e);
                }
              },
            }),
          );
        },
      },
      notify(message) {
        require('ui.toolbar');
        host.notify(message);
      },
    },
    onCommit(fn) {
      require('events');
      const workbook = host.getWorkbook();
      let listeners = commitListeners.get(workbook);
      if (!listeners) {
        listeners = new WeakSet();
        commitListeners.set(workbook, listeners);
      }
      if (listeners.has(fn)) return;
      cleanups.push(
        workbook.onCommit((commit) => {
          if (active.value) return fn(commit);
        }),
      );
      listeners.add(fn);
    },
    addCleanup(fn) {
      assertActive();
      cleanups.push(fn);
    },
  };
  return context;
}
