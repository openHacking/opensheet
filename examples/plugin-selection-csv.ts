import { stringifyDelimited } from '@opensheetjs/formats';
import { definePlugin } from '@opensheetjs/plugin-sdk';

export const selectionCsv = definePlugin({
  id: 'example.selection-csv',
  version: '0.1.0',
  apiVersion: '^0.1.0',
  capabilities: ['selection.read', 'workbook.read', 'ui.toolbar'],
  setup(ctx) {
    let active = true;
    const downloads = new Map<string, ReturnType<typeof setTimeout>>();
    const release = (url: string) => {
      clearTimeout(downloads.get(url));
      downloads.delete(url);
      URL.revokeObjectURL(url);
    };
    ctx.addCleanup(() => {
      active = false;
      for (const url of downloads.keys()) release(url);
    });
    ctx.ui.toolbar.add({
      id: 'example.selection-csv.download',
      label: 'Export selection as CSV',
      async run() {
        const selection = ctx.selection.get();
        if (!selection) return;
        const { startRow, endRow, startColumn, endColumn } = selection;
        if ((endRow - startRow) * (endColumn - startColumn) > 256) {
          ctx.ui.notify('Select at most 256 cells to export.');
          return;
        }
        const before = ctx.workbook.getMetadata();
        try {
          const { values } = await ctx.workbook.readRange({ ...selection });
          if (!active) return;
          const after = ctx.workbook.getMetadata();
          if (after.workbookId !== before.workbookId || after.revision !== before.revision) {
            ctx.ui.notify('The workbook changed. Try exporting again.');
            return;
          }
          const rows = values.map((row) =>
            row.map((value) => {
              if (value !== null && typeof value === 'object') {
                if (value.error === '#LIMIT!')
                  throw new Error('The selection did not finish calculating.');
                return value.error;
              }
              return value;
            }),
          );
          const { text, sanitized } = stringifyDelimited(rows);
          const file = new Blob([text], { type: 'text/csv;charset=utf-8' });
          if (file.size > 1024 * 1024) {
            ctx.ui.notify('The selection exceeds the 1 MiB CSV limit.');
            return;
          }
          const url = URL.createObjectURL(file);
          downloads.set(
            url,
            setTimeout(() => release(url), 1000),
          );
          const link = document.createElement('a');
          link.href = url;
          link.download = 'selection.csv';
          link.click();
          if (sanitized) ctx.ui.notify(`Added a text prefix to ${sanitized} CSV fields.`);
        } catch (error) {
          if (active) throw error;
        }
      },
    });
  },
});
