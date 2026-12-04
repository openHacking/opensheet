import { OpenSheetError, type CellInput, type Workbook } from '@opensheetjs/core';

// The same workbook ID and revision can exist in multiple databases or attachments.
// Keep this example's review token scoped to the instance that produced the plan.
const sessions = new WeakMap<Workbook, string>();

export function agentPlanSession(book: Workbook): string {
  let session = sessions.get(book);
  if (!session) {
    session = crypto.randomUUID();
    sessions.set(book, session);
  }
  return session;
}

export function assertAgentPlanSession(book: Workbook, session: string) {
  if (!session || sessions.get(book) !== session)
    throw new OpenSheetError(
      'REVISION_CONFLICT',
      'Workbook session changed; inspect and prepare the plan again',
    );
}

export function describeAgentInput(input: CellInput | undefined) {
  return input?.type === 'number' && Object.is(input.value, -0)
    ? '{"type":"number","value":-0}'
    : JSON.stringify(input);
}
