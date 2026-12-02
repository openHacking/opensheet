import { LIMITS, OpenSheetError, type CellStyle, type Workbook } from '@opensheetjs/core';
import type { GridSelection } from './selection.js';

export function gridCellKey(row: number, column: number) {
  return row * LIMITS.columns + column;
}

type Viewport = { rows: number[]; columns: number[] };
type StyleRequest = {
  key: string;
  controller: AbortController;
  pending: Promise<void>;
  styles?: Map<number, CellStyle>;
};

/** Owns one visible projection. Superseded viewports leave at most one Worker read in flight. */
export class GridConditionalStyles {
  private current?: StyleRequest;
  private tail = Promise.resolve();

  update(
    book: Workbook,
    sheetId: string,
    { rows, columns }: Viewport,
    selection: GridSelection,
    invalidate: () => void,
    onError?: (error: unknown) => void,
  ) {
    const revision = book.revision;
    const key = JSON.stringify([sheetId, revision, rows, columns]);
    if (this.current?.key === key) return this.current;
    this.clear();
    const controller = new AbortController();
    const { signal } = controller;
    const preceding = this.tail;
    const request: StyleRequest = { key, controller, pending: preceding };
    request.pending = preceding.then(async () => {
      if (signal.aborted || revision !== book.revision) return;
      try {
        if (rows.length * columns.length > 10_000)
          throw new OpenSheetError(
            'LIMIT_EXCEEDED',
            'Conditional formatting viewport exceeds work budget',
          );
        const positions = new Map<number, { row: number; column: number }>();
        for (const visibleRow of rows)
          for (const visibleColumn of columns) {
            const merge = selection.mergeAt(visibleRow, visibleColumn);
            const row = merge?.startRow ?? visibleRow;
            const column = merge?.startColumn ?? visibleColumn;
            positions.set(gridCellKey(row, column), { row, column });
          }
        const resolved = await book.readViewportConditionalStyles(
          sheetId,
          [...positions.values()],
          revision,
          signal,
        );
        if (signal.aborted || revision !== book.revision) return;
        request.styles = new Map(
          resolved.map(({ row, column, style }) => [gridCellKey(row, column), style]),
        );
        invalidate();
      } catch (error) {
        if (
          !signal.aborted &&
          revision === book.revision &&
          !(error instanceof OpenSheetError && error.code === 'REVISION_CONFLICT')
        )
          onError?.(error);
      }
    });
    this.current = request;
    this.tail = request.pending.catch(() => {});
    return request;
  }

  clear() {
    this.current?.controller.abort();
    this.current = undefined;
  }
}
