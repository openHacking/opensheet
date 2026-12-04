import { address, type CellInput, type Workbook } from '@opensheetjs/core';
import {
  agentPlanSession,
  assertAgentPlanSession,
  describeAgentInput,
} from './agent-plan-session.js';

/** A deliberately small, reviewable operation: change two cells and observe a third. */
export async function prepareTwoCellEdit(
  book: Workbook,
  sheetId: string,
  row: number,
  column: number,
  values: readonly [number, number],
) {
  const requested = [...values];
  if (!requested.every(Number.isFinite)) throw new Error('Values must be finite numbers');
  const revision = book.revision;
  const rowAxis = book.getAxes(sheetId, 'row', row, 1);
  const columnAxis = book.getAxes(sheetId, 'column', column, 3);
  const range = { startRow: row, endRow: row + 1, startColumn: column, endColumn: column + 3 };
  const before = await book.readCells(sheetId, range, { fields: ['input'] });
  if (before.revision !== revision || book.revision !== revision)
    throw new Error('Workbook changed while preparing the edit; inspect again');
  const cells = requested.map((value, offset) => {
    const original = before.cells[offset].input;
    return {
      row,
      column: column + offset,
      input: { type: 'number' as const, value },
      // The input projection includes both absent and explicitly blank cells as blank.
      expected: {
        rowId: rowAxis.ids[0],
        columnId: columnAxis.ids[offset],
        input: original?.type === 'blank' ? undefined : original,
      },
    };
  });
  const command = {
    protocolVersion: 1 as const,
    workbookId: book.id,
    baseRevision: revision,
    commandId: crypto.randomUUID(),
    type: 'core.cells.set',
    payload: { sheetId, cells },
  };
  return {
    session: agentPlanSession(book),
    command,
    range,
    guardInput: structuredClone(before.cells[2].input as CellInput),
    summary: cells.map(
      (cell, i) =>
        `${address(row, column + i)}: ${describeAgentInput(before.cells[i].input)} → ${describeAgentInput(cell.input)}`,
    ),
  };
}

export async function applyTwoCellEdit(
  book: Workbook,
  plan: Awaited<ReturnType<typeof prepareTwoCellEdit>>,
) {
  const captured = structuredClone(plan);
  assertAgentPlanSession(book, captured.session);
  const commit = await book.execute(captured.command);
  const revision = commit?.revision ?? captured.command.baseRevision;
  let after: Awaited<ReturnType<Workbook['readCells']>>;
  try {
    after = await book.readCells(captured.command.payload.sheetId, captured.range, {
      fields: ['input'],
    });
  } catch (cause) {
    throw new Error('Edit may have committed, but verification could not complete', { cause });
  }
  if (after.revision !== revision || book.revision !== revision)
    throw new Error('Edit may have committed, but the workbook changed before verification');
  const same = (a: CellInput | undefined, b: CellInput | undefined) =>
    describeAgentInput(a) === describeAgentInput(b);
  if (
    !captured.command.payload.cells.every((cell, i) => same(cell.input, after.cells[i].input)) ||
    !same(captured.guardInput, after.cells[2].input)
  )
    throw new Error('Edit committed, but verification failed');
  return { revision, cells: after.cells };
}
