import {
  address,
  OpenSheetError,
  type CellInput,
  type ValidationWarningDetails,
  type Workbook,
} from '@opensheetjs/core';
import {
  agentPlanSession,
  assertAgentPlanSession,
  describeAgentInput,
} from './agent-plan-session.js';

/** Two explicit numeric edits on distinct targets, each with an observed right-hand neighbor. */
export async function prepareAtomicBatch(
  book: Workbook,
  edits: readonly [
    { sheetId: string; row: number; column: number; value: number },
    { sheetId: string; row: number; column: number; value: number },
  ],
) {
  const requested = structuredClone(edits);
  if (requested.some((edit) => !Number.isFinite(edit.value)))
    throw new Error('Values must be finite');
  const key = (edit: (typeof requested)[number], column: number) =>
    `${edit.sheetId}:${edit.row}:${column}`;
  const targets = new Set(requested.map((edit) => key(edit, edit.column)));
  if (
    targets.size !== requested.length ||
    requested.some((edit) => targets.has(key(edit, edit.column + 1)))
  )
    throw new Error('Targets and observed neighbors must be distinct');
  const revision = book.revision;
  const changes = [];
  for (const edit of requested) {
    const rows = book.getAxes(edit.sheetId, 'row', edit.row, 1);
    const columns = book.getAxes(edit.sheetId, 'column', edit.column, 2);
    const range = {
      startRow: edit.row,
      endRow: edit.row + 1,
      startColumn: edit.column,
      endColumn: edit.column + 2,
    };
    const before = await book.readCells(edit.sheetId, range, { fields: ['input'] });
    if (before.revision !== revision || book.revision !== revision)
      throw new OpenSheetError('REVISION_CONFLICT', 'Workbook changed while preparing the batch');
    const original = before.cells[0].input;
    changes.push({
      sheetId: edit.sheetId,
      range,
      cell: {
        row: edit.row,
        column: edit.column,
        input: { type: 'number' as const, value: edit.value },
        expected: {
          rowId: rows.ids[0],
          columnId: columns.ids[0],
          input: original?.type === 'blank' ? undefined : original,
        },
      },
      neighbor: structuredClone(before.cells[1].input as CellInput),
      summary: `${edit.sheetId}!${address(edit.row, edit.column)}: ${describeAgentInput(original)} → ${describeAgentInput({ type: 'number', value: edit.value })}`,
    });
  }
  return { session: agentPlanSession(book), workbookId: book.id, revision, changes };
}

export async function applyAtomicBatch(
  book: Workbook,
  plan: Awaited<ReturnType<typeof prepareAtomicBatch>>,
  {
    reviewValidation,
    signal,
  }: {
    /** Present the warnings to the user and resolve with their decision. */
    reviewValidation?: (
      review: Omit<ValidationWarningDetails, 'approval'>,
    ) => boolean | Promise<boolean>;
    signal?: AbortSignal;
  } = {},
) {
  const captured = structuredClone(plan);
  assertAgentPlanSession(book, captured.session);
  if (captured.workbookId !== book.id || captured.revision !== book.revision)
    throw new OpenSheetError(
      'REVISION_CONFLICT',
      'Workbook changed; inspect and prepare the batch again',
    );
  // No await occurs between the revision check and transaction start. The transaction
  // also refuses pending writes and excludes writes through the parent until it ends.
  const revision = captured.revision + 1;
  try {
    await book.transaction({ label: 'Reviewed agent batch', signal }, async (tx) => {
      for (const change of captured.changes)
        await tx.execute({
          type: 'core.cells.set',
          payload: { sheetId: change.sheetId, cells: [change.cell] },
        });
    });
  } catch (error) {
    if (
      !(error instanceof OpenSheetError) ||
      error.code !== 'VALIDATION_WARNING' ||
      !reviewValidation
    )
      throw error;
    const details = error.details as ValidationWarningDetails | undefined;
    if (!details?.approval || details.revision !== captured.revision) throw error;
    const { approval, ...review } = details;
    if ((await reviewValidation(review)) !== true)
      throw new OpenSheetError('ABORTED', 'The validation warnings were declined');
    // The Worker rechecks the captured revision and warning set and restages the
    // exact commands. The agent plan and transaction callback are not run again.
    await book.confirmValidationWarning(approval, { signal });
  }
  const observed = [];
  try {
    for (const change of captured.changes) {
      const result = await book.readCells(change.sheetId, change.range, { fields: ['input'] });
      if (result.revision !== revision || book.revision !== revision)
        throw new Error('Workbook changed before verification');
      if (
        describeAgentInput(result.cells[0].input) !== describeAgentInput(change.cell.input) ||
        describeAgentInput(result.cells[1].input) !== describeAgentInput(change.neighbor)
      )
        throw new Error('The observed cells differ from the reviewed plan');
      observed.push(result.cells);
    }
  } catch (cause) {
    throw new Error('Batch may have committed, but verification failed; inspect before retrying', {
      cause,
    });
  }
  return { revision, observed };
}
