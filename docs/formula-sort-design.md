# Revision-bound formula sorting design

CALC-06 has functional, fault and resource-accounting coverage. [DATA-03 acceptance](verification.md#filter-and-sort-acceptance-2026-12-04) covers the worksheet workflows. PERF-03 tracks process-level acceptance.

## Problem and invariant

Before this change, `Engine.sort` rejected formula sort keys. It already uses pinned source pages, bounded external merge runs, stable original-row tie breaking, staged writes and atomic history publication. Its previous scalar comparator mixed numeric comparisons with string conversion and did not define a coherent ordering across mixed types; error inputs also became blank keys. Adding formula results without fixing these properties would produce misleading or revision-dependent order.

Every sort key must be computed from the same immutable pre-sort command-stage view. A transaction may edit cells and then sort before committing: the source is the stage immediately before that sort, not the public workbook head and not the progressively rearranged output. Cross-sheet dependencies use that same stage.

## Implementation boundary

The sort creates a dedicated `AsyncCalculation` instance bound to the current command stage and its axis, sheet and date metadata. The serialized Worker queue keeps the stage stable until all initial runs are stored. Missing sheet or coordinate references return `#REF!`. Calculation uses the source inputs and clears its cache before merge and writeback.

Each key is written to scratch before the first output-page change. Merge passes compare those saved values. Writeback preserves row identities, offsets relative formula references once, removes external caches and reclaims superseded pages allocated by the same transaction. Scratch rows record negative-zero input columns so JSON encoding preserves the sign during writeback. Formulas with moved references can recalculate to values that differ from their original sort keys.

## Ordering contract

Use a total type ordering: numbers, text, logical values, ordinary errors, then blanks. Blank keys stay last in either direction. Numbers compare numerically; text compares case-insensitively with deterministic UTF-16 lexicographic ordering; logical values order FALSE before TRUE; errors order by error code. Direction reverses nonblank ordering. Equal keys retain original source-row order, including case-insensitive ties. Empty strings are text, not blanks. Resource-limit errors must abort the operation rather than masquerade as ordinary sortable values.

This deliberately replaces the current mixed-type comparator. Document the compatibility change and verify scalar sorts as well as formula sorts. Multi-key sorting extends this ordering lexicographically over 1–64 distinct columns, each with its own direction. Original-row ordering breaks ties only after every key compares equal. The command accepts either the legacy `column`/`direction` pair or a `keys` array; ambiguous combinations are rejected. All key values are persisted in the initial runs and included in staging accounting.

## Resource and failure behavior

The 32 MiB operation allowance includes a calculation cache of up to 4 MiB and its scratch reservations. Initial runs close at the row cap or when the next row would exceed the serialized working-set estimate. Run size includes computed keys and row metadata. Persisted initial runs and merge output charge the exact encoded record bytes, including the storage framing byte. Initial reads use scalar page access. Pairwise merge reads contiguous groups of up to 64 scratch rows with IndexedDB `getAll`, scaled down by the largest persisted row. Six buffer shares cover readers, pending output and transient encoded results and writes. The reader checks encoded byte count, row count and each persisted key. Large merge rows use the original two-row path with an explicit combined-size check.

Writeback reads the final run with the same validated batch reader and charges unread rows against the destination-page budget. It caps each batch at 64 rows and one eighth of the working budget, with space reserved for both encoded and decoded rows during reads. Output combines modifications within a physical row band and flushes on band changes or before exceeding the accounted budget. If a destination page by itself needs more room, the read buffer releases unread rows and reads that span by key before resuming batches. These budgets estimate serialized working sets. Scratch and partially allocated pages remain unpublished until one successful revision commit. Failure or cancellation must leave the previous workbook and history intact.

## Acceptance evidence

- Hand-authored fixtures cover numeric and formula keys, mixed types, errors, blanks, equal keys, both directions and cross-sheet dependencies. A transaction edits a cross-sheet input, applies two sorts and checks the stage-relative tie order. A stale `baseRevision` leaves the result intact. Movement cases compare relative and absolute references, row identities, undo, redo and reopen with zero cache. [Core tests](../tests/formula-sort.test.ts).
- Browser Workers exercise cancellation during key calculation, and inject failures during scratch writes, page staging and head publication. The tests compare the persisted workbook, scratch cleanup, history and storage accounting before and after reopening. [Calculation cancellation](../tests/e2e/staged-cached-formula-cancel.spec.ts), [publication faults](../tests/e2e/sort-publication.spec.ts).
- A bounded formula-heavy workload with measured key-evaluation, staging, merge and total timings. The [10,000-row cross-sheet trace](performance.md#cross-sheet-formula-sort-2026-12-02) meets this measurement requirement for one workload on local Chromium, Firefox and WebKit. Reference devices, retained memory and broader formula workloads remain open.

## Adversarial review

The tests distinguish committed and staged inputs, frozen and recalculated keys, stable ties, work-budget errors and old versus new persisted revisions at injected fault boundaries. [Regression results](verification.md#calculated-sort-run-boundaries-2026-12-03).
