import {
  createWorkbook,
  openWorkbook,
  OpenSheetError,
  type CommandEnvelope,
  type WorkbookOptions,
} from '@opensheetjs/core';

async function rejected(operation: () => Promise<unknown>) {
  try {
    await operation();
  } catch (error) {
    if (error instanceof OpenSheetError) return error.code;
    throw error;
  }
  throw new Error('Expected an OpenSheet error');
}

export async function runInstalledWorkbookContract(workerUrl: URL) {
  const options: WorkbookOptions = {
    database: 'opensheet-installed-contract',
    workerFactory: () => new Worker(workerUrl, { type: 'module' }),
  };
  const book = await createWorkbook(
    { sheets: [{ name: 'Contract', rows: 3, columns: 2 }] },
    options,
  );
  const [sheet] = book.getSheets();
  const row = sheet.range('A1:B1');
  const id = book.id;
  const baseRevision = book.revision;
  const publications: number[] = [];
  const stop = book.onCommit((commit) => publications.push(commit.revision));
  const envelope: CommandEnvelope = {
    protocolVersion: 1,
    commandId: 'installed-edit',
    workbookId: id,
    baseRevision,
    type: 'core.cells.set',
    payload: {
      sheetId: sheet.id,
      cells: [{ row: 0, column: 0, input: { type: 'number', value: 7 } }],
    },
  };
  let beforeClose;
  try {
    const [first, queued] = await Promise.all([book.execute(envelope), book.execute(envelope)]);
    const acknowledged = await book.execute(envelope);
    const reusedId = await rejected(() =>
      book.execute({
        ...envelope,
        payload: {
          sheetId: sheet.id,
          cells: [{ row: 0, column: 0, input: { type: 'number', value: 8 } }],
        },
      }),
    );
    const stale = await rejected(() => book.execute({ ...envelope, commandId: 'stale-edit' }));
    const abort = new AbortController();
    const cancelled = await rejected(() =>
      book.transaction({ signal: abort.signal }, async (scope) => {
        await scope
          .getSheets()[0]
          .range('A1')
          .setValues([[99]]);
        abort.abort();
      }),
    );
    const invalid = await rejected(() =>
      book.transaction({}, async (scope) => {
        await scope
          .getSheets()[0]
          .range('A1')
          .setValues([[88]]);
        await scope.execute({
          type: 'core.cells.set',
          payload: {
            sheetId: sheet.id,
            cells: [{ row: 3, column: 0, input: { type: 'number', value: 88 } }],
          },
        });
      }),
    );
    const afterRejections = { revision: book.revision, values: await row.getValues() };
    const batch = await book.transaction({ label: 'Install contract batch' }, async (scope) => {
      const [staged] = scope.getSheets();
      await staged.range('A1').setValues([[9]]);
      await staged.range('B1').setFormulas([['A1*2']]);
      const scopedRow = staged.range('A1:B1');
      return {
        beforePublication: await scopedRow.getValues(),
        readExpired: () => scopedRow.getValues(),
      };
    });
    const expired = await rejected(batch.readExpired);
    const audit = await book.verifyHistory();
    beforeClose = {
      baseRevision,
      retries: [first?.revision, queued?.revision, acknowledged?.revision],
      errors: { reusedId, stale, cancelled, invalid, expired },
      afterRejections,
      beforePublication: batch.beforePublication,
      values: await row.getValues(),
      publications,
      history: { revision: audit.revision, undo: audit.undoEntries, redo: audit.redoEntries },
    };
  } finally {
    stop();
    await book.close();
  }
  const closed = await rejected(() => row.getValues());
  const reopened = await openWorkbook(id, options);
  try {
    const reopenedRow = reopened.getSheets()[0].range('A1:B1');
    const revision = reopened.revision;
    const writable = !reopened.isReadOnly;
    const values = await reopenedRow.getValues();
    const canUndo = await reopened.undo();
    const undone = await reopenedRow.getValues();
    const canRedo = await reopened.redo();
    return {
      ...beforeClose,
      closed,
      reopened: {
        revision,
        writable,
        values,
        canUndo,
        undone,
        canRedo,
        redone: await reopenedRow.getValues(),
      },
    };
  } finally {
    await reopened.close();
  }
}
