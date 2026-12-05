import { expect, test } from '@playwright/test';

for (const seed of [71, 457, 5903]) {
  test(`worksheet rules survive seeded edits, sorting and history (${seed})`, async ({ page }) => {
    await page.goto('/');
    const coverage = await page.evaluate(
      async ({ seed, root }) => {
        const core: typeof import('@opensheetjs/core') = await import(
          /* @vite-ignore */ root + '/packages/core/src/index.ts'
        );
        const { readWorkbookStorage }: typeof import('./compaction-storage') = await import(
          /* @vite-ignore */ root + '/tests/e2e/compaction-storage.ts'
        );
        type Row = { amount: number | null; tag: number | null; guarded: boolean };
        const database = `generated-rules-${seed}`;
        let book = await core.createWorkbook(
          { sheets: [{ name: 'Orders', rows: 72, columns: 2 }] },
          { database },
        );
        const id = book.id;
        const sheet = (workbook = book) => workbook.getSheets()[0];
        let rows: Row[] = Array.from({ length: 72 }, (_, i) => ({
          amount: i >= 61 && i <= 66 ? [-4, 3, 7, 3, 8, 6][i - 61] : i % 13,
          tag: 100 + i,
          guarded: i >= 62 && i < 67,
        }));
        const past: Row[][] = [],
          future: Row[][] = [];
        const trace: string[] = [];
        const covered = new Set<string>();
        const range = (startRow: number, endRow: number, endColumn = 1) => ({
          startRow,
          startColumn: 0,
          endRow,
          endColumn,
        });
        const guard = () => {
          const coverage = rows.map((row) => row.guarded);
          return range(coverage.indexOf(true), coverage.lastIndexOf(true) + 1);
        };
        const rule = {
          kind: 'number',
          operator: 'between',
          first: 0,
          second: 9,
          allowBlank: true,
          policy: 'reject',
        } as const;
        const filter = {
          mode: 'all',
          headerRows: 0,
          criteria: [{ column: 0, operator: 'gt', value: 4 }],
        } as const;
        const conditional = (target: ReturnType<typeof range>) => ({
          id: 'highlight',
          range: target,
          condition: { kind: 'formula' as const, expression: `A${target.startRow + 1}>4` },
          style: { bold: true },
          stopIfTrue: false,
        });
        const compare = (label: string, actual: unknown, expected: unknown) => {
          if (JSON.stringify(actual) !== JSON.stringify(expected))
            throw new Error(JSON.stringify({ seed, trace, label, actual, expected }));
        };
        const verify = async () => {
          const values = rows.map(({ amount, tag }) => [amount, tag]);
          const target = guard();
          const validations = await sheet().getValidationRules();
          const formats = await sheet().getConditionalFormats();
          compare('dimensions', sheet().rowCount, rows.length);
          compare(
            'payload',
            await sheet()
              .range(range(0, rows.length, 2))
              .getValues(),
            values,
          );
          compare(
            'validation ranges',
            validations.map(({ id, range }) => ({ id, range })),
            target.startRow < 0 ? [] : [{ id: 'amount', range: target }],
          );
          for (const { rule: actual } of validations) {
            compare('validation kind', actual.kind, rule.kind);
            if (actual.kind === 'number') {
              const { operator, first, second, allowBlank, policy } = actual;
              compare(
                'validation settings',
                { kind: actual.kind, operator, first, second, allowBlank, policy },
                rule,
              );
            }
          }
          compare(
            'conditional ranges',
            formats.map(({ id, range }) => ({ id, range })),
            target.startRow < 0 ? [] : [{ id: 'highlight', range: target }],
          );
          compare(
            'derived styles',
            await sheet().getConditionalStyles(range(0, rows.length)),
            rows.map((row) =>
              row.guarded && row.amount !== null && row.amount > 4 ? { bold: true } : {},
            ),
          );
          compare(
            'filter visibility',
            book.filteredRows(sheet().id),
            rows.flatMap((row, i) => (row.amount !== null && row.amount > 4 ? [] : [i])),
          );
          compare('redo', book.canRedo, future.length > 0);
        };
        const publish = async (label: string, next: Row[], work: () => Promise<unknown>) => {
          trace.push(label);
          const rejects = next.some(
            ({ guarded, amount }) => guarded && amount !== null && (amount < 0 || amount > 9),
          );
          const revision = book.revision;
          let result = 'accepted';
          try {
            await work();
          } catch (error) {
            result = (error as { code?: string }).code ?? String(error);
          }
          compare('outcome', result, rejects ? 'VALIDATION_REJECTED' : 'accepted');
          if (rejects) compare('rejected revision', book.revision, revision);
          else {
            compare('committed revision', book.revision, revision + 1);
            past.push(rows);
            future.length = 0;
            rows = next;
          }
          covered.add(rejects ? `${label.split(':')[0]} rejected` : label.split(':')[0]);
          await verify();
        };
        const insert = (index: number, label = 'insert') => {
          const next = [...rows];
          const guarded = !!rows[index - 1]?.guarded && !!rows[index]?.guarded;
          next.splice(index, 0, { amount: null, tag: null, guarded });
          return publish(`${label}:${index}`, next, () => sheet().insertRows(index));
        };
        const remove = (index: number, count = 1) => {
          const next = [...rows];
          next.splice(index, count);
          return publish(`delete:${index}:${count}`, next, () => sheet().deleteRows(index, count));
        };
        const edit = (index: number, amount: number) => {
          const next = [...rows];
          next[index] = { ...next[index], amount };
          return publish(`edit:${index}:${amount}`, next, () =>
            sheet()
              .range(range(index, index + 1))
              .setValues([[amount]]),
          );
        };
        const sort = (start: number, end: number, direction: 'asc' | 'desc', staged = false) => {
          const next = [...rows];
          const sorted = rows.slice(start, end).sort((a, b) => {
            if (a.amount === b.amount) return 0;
            if (a.amount === null) return 1;
            if (b.amount === null) return -1;
            return direction === 'asc' ? a.amount - b.amount : b.amount - a.amount;
          });
          sorted.forEach(({ amount, tag }, offset) => {
            next[start + offset] = { amount, tag, guarded: rows[start + offset].guarded };
          });
          if (!staged && sorted.every((row, i) => row === rows[start + i])) return;
          const target = range(start, end, 2);
          return publish(`sort:${start}:${end}:${direction}${staged ? ':staged' : ''}`, next, () =>
            staged
              ? book.transaction({}, async (tx) => {
                  await sheet(tx)
                    .range('B1')
                    .setValues([[-99]]);
                  await sheet(tx).sort(target, 0, direction);
                })
              : sheet().sort(target, 0, direction),
          );
        };
        const undo = async () => {
          trace.push('undo');
          compare('undo', await book.undo(), true);
          future.push(rows);
          rows = past.pop()!;
          await verify();
        };
        const redo = async () => {
          trace.push('redo');
          compare('redo command', await book.redo(), true);
          past.push(rows);
          rows = future.pop()!;
          await verify();
        };
        const reopen = async () => {
          trace.push('reopen');
          await book.close();
          book = await core.openWorkbook(id, { database });
          await verify();
        };
        const storageInventory = async () => {
          const { head, records, sizes, scratch } = await readWorkbookStorage(database, id);
          // Idle compression can change record encoding and ledger sizes in place.
          return {
            head,
            records: records.map(([key]) => key),
            sizes: sizes.map(([key]) => key),
            scratch,
          };
        };
        try {
          await sheet()
            .range('A1:B72')
            .setValues(rows.map(({ amount, tag }) => [amount, tag]));
          await sheet().setValidationRules([{ id: 'amount', range: guard(), rule }]);
          await sheet().setConditionalFormats([conditional(guard())]);
          await sheet().setFilter({ ...filter, criteria: [...filter.criteria] });
          await verify();

          await sort(62, 67, 'asc');
          await undo();
          const before = await storageInventory();
          compare('scratch initially empty', before.scratch, []);
          const outputBatches: number[] = [];
          const stop = book.onProgress(({ phase, completed }) => {
            if (phase === 'sort-output') outputBatches.push(completed);
          });
          try {
            await sort(61, 66, 'desc', true);
          } finally {
            stop();
          }
          compare('staged sort output rows', outputBatches, [5]);
          compare('durable rollback', await storageInventory(), before);
          await reopen();
          await redo();
          await edit(64, -1);
          await insert(guard().startRow, 'insert at start');
          await insert(guard().startRow + 2, 'insert inside');
          await insert(guard().endRow, 'insert at end');
          await edit(guard().startRow + 2, 9);
          await remove(guard().startRow);

          let rng = seed;
          const random = (max: number) => {
            rng = (Math.imul(rng, 1664525) + 1013904223) >>> 0;
            return Math.floor((rng / 0x100000000) * max);
          };
          for (let step = 0; step < 28; step++) {
            const { startRow, endRow } = guard();
            const near = startRow - 1 + random(endRow - startRow + 2);
            switch (random(6)) {
              case 0: {
                const value = random(14) - 2;
                await edit(near, value === rows[near].amount ? value + 1 : value);
                break;
              }
              case 1:
                await insert(near);
                break;
              case 2:
                if (endRow - startRow > 2) await remove(near);
                break;
              case 3:
                await sort(startRow - 1, endRow + 1, random(2) ? 'asc' : 'desc');
                break;
              case 4:
                if (past.length) await undo();
                break;
              case 5:
                if (future.length) await redo();
                break;
            }
            if (step % 7 === 6) await reopen();
          }
          const { startRow, endRow } = guard();
          await remove(startRow, endRow - startRow);
          await reopen();
          await undo();
          await redo();
          return [...covered];
        } finally {
          await book.deleteStorage();
        }
      },
      { seed, root: `/@fs${process.cwd()}` },
    );
    expect(coverage).toEqual(
      expect.arrayContaining([
        'sort',
        'sort rejected',
        'edit',
        'edit rejected',
        'insert at start',
        'insert inside',
        'insert at end',
        'delete',
      ]),
    );
  });
}
