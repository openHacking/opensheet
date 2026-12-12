> Workbook reads/commands are asynchronous. Await `readRange`, `toJSON` and `execute`; toolbar actions may return promises. `toJSON` returns a complete WorkbookFile; `getMetadata` is lightweight, so use bounded range reads during ordinary interaction.

# Writing OpenSheet plugins

The current SDK apiVersion is `0.1.0` / `^0.1.0`. Install plugins with `app.use` after creating or loading a workbook.

```ts
import { definePlugin } from '@opensheetjs/plugin-sdk';

const sumPlugin = definePlugin({
  id: 'example.sum',
  version: '0.1.0',
  apiVersion: '^0.1.0',
  capabilities: ['selection.read', 'workbook.read', 'ui.toolbar'],
  setup(ctx) {
    ctx.ui.toolbar.add({
      id: 'example.sum.button',
      label: 'Σ Sum',
      async run() {
        const selection = ctx.selection.get();
        if (!selection) return;
        const values = (await ctx.workbook.readRange(selection)).values.flat();
        const total = values.reduce<number>(
          (sum, value) => sum + (typeof value === 'number' ? value : 0),
          0,
        );
        ctx.ui.notify(String(total));
      },
    });
    return { api: { name: 'Selection sum' } };
  },
});
app.use(sumPlugin);
```

| Capability     | Available operations                              |
| -------------- | ------------------------------------------------- |
| selection.read | ctx.selection.get                                 |
| workbook.read  | ctx.workbook.getMetadata / toJSON / readRange     |
| workbook.write | ctx.workbook.execute using standard core commands |
| ui.toolbar     | ctx.ui.toolbar.add / notify                       |
| events         | ctx.onCommit                                      |

`requires: ['other.plugin']` declares dependencies. Batch installation sorts dependencies and rejects missing dependencies, cycles, duplicate IDs and incompatible versions. Setup failures clean registered resources; batch failures uninstall newly installed plugins. Business mutations during setup are not rolled back, so setup should register functionality rather than change data.

Toolbar and commit registrations belong to the plugin and are cleaned in reverse order. Use `ctx.addCleanup` or returned `dispose` for custom resources. Commit callbacks cannot synchronously mutate the workbook; start a later transaction from a user action or guarded microtask. `app.plugins.get<T>(id)` retrieves plugin APIs. Removal is rejected while dependents exist. Loading a workbook reinstalls active plugins against the new instance.

The registry releases registered cleanup callbacks after rollback or removal. It reports setup, cleanup and toolbar action failures to the host's error callback. A thrown error or rejected promise from that callback cannot interrupt cleanup or replace the original setup failure. Removal completes synchronously, and a cleanup that returns a promise may settle later.

A pending `ctx.workbook.readRange()` or `ctx.workbook.toJSON()` rejects with `PLUGIN_CONFLICT` as soon as its installation is revoked. The SDK requests cancellation of the specific range read and passes the same installation signal to snapshot export so it stops fetching later pages. An underlying request may still finish, and its late result is discarded. Other plugin installations and host requests keep their own lifecycles. Use `ctx.addCleanup` to stop plugin-owned effects that follow an asynchronous action.

Each installation owns its commit listeners, including when two plugins use the same callback. Registering the same callback again in one installation for the same workbook keeps one subscription. A listener added during delivery starts with the next commit. Removing a plugin before its turn skips that delivery. A revoked listener stops invoking plugin code even if host unsubscribe fails.

Capabilities are not a sandbox. Plugins share host JavaScript permissions and must be trusted. Custom editors, formula functions, shortcut registries, storage providers and untrusted-plugin isolation are not supported extension points in 0.1.

Start with headless tests for pure operations. Route writes through `ctx.workbook.execute` and check absent selections and error values.

- The [selection-sum action](../examples/plugin.ts) reads a bounded selection.
- The [activity counter](../examples/plugin-activity.ts) registers a commit listener and a toolbar action. Replacing the workbook resets the count for the new installation.
- The [selection CSV exporter](../examples/plugin-selection-csv.ts) downloads calculated values through the toolbar, including in read-only mode. It reads up to 256 selected cells, caps the CSV at 1 MiB and uses the built-in CSV text prefix for formula-like strings. Its cleanup revokes any remaining download URLs.

The examples use public package entry points, declare SDK compatibility with `^0.1.0`, and follow the repository's Apache-2.0 license. To try the exporter, place the example in your browser host, import `selectionCsv`, call `app.use(selectionCsv)` after loading a workbook, select cells and choose **Export selection as CSV** in the toolbar. Install the SDK and formats packages at the same version as `opensheet`.

The preview `checkPluginConformance` helper accepts a plugin factory and a disposable `PluginHost`, then reports named lifecycle and registry checks. It executes the plugin and cannot detect arbitrary plugin-owned leaks or await asynchronous cleanup. The result type and `PluginRegistry.definitions()` are also preview declarations. [SDK guide](../packages/plugin-sdk/README.md), [preview declaration policy](api-compatibility.md#explicit-preview-declarations).
