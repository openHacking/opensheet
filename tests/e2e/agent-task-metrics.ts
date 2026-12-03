import { createWorkbook, openWorkbook, type Rect, type Workbook } from '@opensheetjs/core';

export async function withAgentTaskWorkbook<T>(
  fixture: Parameters<typeof createWorkbook>[0],
  run: (book: Workbook, reopen: () => Promise<Workbook>) => Promise<T>,
) {
  const options = { database: 'agent-task-' + crypto.randomUUID() };
  let book = await createWorkbook(fixture, options);
  const reopen = async () => {
    const id = book.id;
    await book.close();
    book = await openWorkbook(id, options);
    return book;
  };
  try {
    return await run(book, reopen);
  } finally {
    await book.deleteStorage();
  }
}

const positions = (range: Rect) =>
  (range.endRow - range.startRow) * (range.endColumn - range.startColumn);
const counters = () => ({
  axisReads: 0,
  axisIds: 0,
  scans: 0,
  scannedCells: 0,
  cellReads: 0,
  inspectedCells: 0,
  rangeReads: 0,
  rangePositions: 0,
  snapshotRequests: 0,
});

export type AgentTaskSample = ReturnType<typeof counters> & {
  phase: string;
  elapsedMs: number;
  revisionBefore: number;
  revisionAfter: number;
  outcome: 'returned' | 'rejected';
  code?: string;
};

// Instrument the public SDK calls in the measured phases. Fixture setup and test
// witnesses outside those phases have no effect on the reported counts.
export function measureAgentTask(book: Workbook) {
  let active: ReturnType<typeof counters> | undefined;
  const samples: AgentTaskSample[] = [];
  const getAxes = book.getAxes;
  const scanCells = book.scanCells;
  const readCells = book.readCells;
  const readRange = book.readRange;
  const snapshots = {
    toJSON: book.toJSON,
    toNativeJSON: book.toNativeJSON,
    streamJSON: book.streamJSON,
    streamBinary: book.streamBinary,
  };
  const snapshot =
    <Args extends unknown[], Result>(method: (...args: Args) => Result) =>
    (...args: Args) => {
      if (active) active.snapshotRequests++;
      return method.apply(book, args);
    };
  book.toJSON = snapshot(snapshots.toJSON);
  book.toNativeJSON = snapshot(snapshots.toNativeJSON);
  book.streamJSON = snapshot(snapshots.streamJSON);
  book.streamBinary = snapshot(snapshots.streamBinary);
  book.getAxes = (...args) => {
    const sample = active;
    if (sample) sample.axisReads++;
    const result = getAxes.apply(book, args);
    if (sample) sample.axisIds += result.ids.length;
    return result;
  };
  book.scanCells = async (...args) => {
    const sample = active;
    if (sample) sample.scans++;
    const result = await scanCells.apply(book, args);
    if (sample) sample.scannedCells += result.cells.length;
    return result;
  };
  book.readCells = async (...args) => {
    const sample = active;
    if (sample) sample.cellReads++;
    const result = await readCells.apply(book, args);
    if (sample) sample.inspectedCells += result.cells.length;
    return result;
  };
  book.readRange = async (...args) => {
    const sample = active;
    if (sample) sample.rangeReads++;
    const result = await readRange.apply(book, args);
    if (sample) sample.rangePositions += positions(result.range);
    return result;
  };
  return {
    samples,
    async measure<T>(phase: string, action: () => Promise<T>): Promise<T> {
      if (active) throw new Error('Agent task measurements must run sequentially');
      const count = counters();
      active = count;
      const started = performance.now();
      const revisionBefore = book.revision;
      let outcome: AgentTaskSample['outcome'] = 'returned';
      let code: string | undefined;
      try {
        return await action();
      } catch (error) {
        outcome = 'rejected';
        const candidate = (error as { code?: unknown } | null)?.code;
        if (typeof candidate === 'string') code = candidate;
        throw error;
      } finally {
        active = undefined;
        samples.push({
          phase,
          elapsedMs: performance.now() - started,
          revisionBefore,
          revisionAfter: book.revision,
          outcome,
          ...(code ? { code } : {}),
          ...count,
        });
      }
    },
    restore() {
      book.getAxes = getAxes;
      book.scanCells = scanCells;
      book.readCells = readCells;
      book.readRange = readRange;
      Object.assign(book, snapshots);
    },
  };
}
