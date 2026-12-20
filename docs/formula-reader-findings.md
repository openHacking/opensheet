# Independent formula reader findings

## Percentiles and quartiles (2026-12-20)

The corpus checks all six names, interpolation between distinct and duplicate values, mixed numeric and nonnumeric inputs, invalid positions and small samples. An exclusive test covers the representable fraction `1/49`, whose product with 49 rounds just below 1. Chromium, Firefox and WebKit check a named range and cross-sheet references across two stored pages through an edit, undo, redo, reopen and XLSX reimport. The XLSX tests check modern and legacy spellings and the compatibility warnings. [Browser test](../tests/e2e/xlsx-percentiles.spec.ts), [formula profile](formulas.md#percentiles-and-quartiles).

LibreOffice 26.8.2.2 agrees exactly on 22 of 40 cases. At `k = 1/6` for the five measurements `10, 20, 21, 40, 80`, Calc returns 20 and OpenSheet returns 10. Calc counts logical input values in three measured cases and reports `#VALUE!` in the tested empty or out-of-range cases where OpenSheet returns `#NUM!`. Both readers preserve the tested ordinary input errors and agree on the upper exclusive endpoint. Desktop Excel remains unverified. [Comparison report](../benchmarks/formula-reader-percentiles-2026-12-20-1900.json), [source workbook](../benchmarks/formula-reader-percentiles-2026-12-20-1900.source.xlsx), [Calc save](../benchmarks/formula-reader-percentiles-2026-12-20-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=percentiles --soffice=/path/to/soffice --output=NEW.json`.

## Variance and standard deviation (2026-12-20)

The eight current and legacy formulas use a shared constant-space accumulator. Hand-authored cases cover one or no numeric values, duplicates, referenced blanks and logicals, direct decimal text, ordinary errors, large offsets and extreme magnitudes. Pure and Worker tests check the shared range budget. Chromium, Firefox and WebKit edit a range crossing a stored page, recalculate cross-sheet and named inputs, and verify history, reopening and XLSX reimport. The XLSX test checks all eight spellings and the modern names' `_xlfn.` prefixes. [Worker and XLSX browser test](../tests/e2e/xlsx-dispersion.spec.ts), [formula profile](formulas.md#variance-and-standard-deviation).

LibreOffice 26.8.2.2 agrees exactly on 23 of 30 cases. One additional result, `STDEV.S(2,4)`, differs only in decimal precision of the saved cache. Calc counts the referenced logical value in two mixed-range cases and rejects two direct numeric-text cases with `#VALUE!`. Calc returns `#NUM!` for the tested large standard deviation and rounds the tested very small standard deviation to zero. Both engines propagate the tested referenced errors. Desktop Excel remains unverified. [Comparison report](../benchmarks/formula-reader-dispersion-2026-12-20-1900.json), [source workbook](../benchmarks/formula-reader-dispersion-2026-12-20-1900.source.xlsx), [Calc save](../benchmarks/formula-reader-dispersion-2026-12-20-1900.recalculated.xlsx), [Microsoft STDEV.P](https://support.microsoft.com/en-us/excel/functions/stdev-p-function), [Microsoft STDEV.S](https://support.microsoft.com/en-us/excel/functions/stdev-s-function).

After building, reproduce with `node scripts/formula-reader.mjs --tag=dispersion --soffice=/path/to/soffice --output=NEW.json`.

## Middle and kth values (2026-12-20)

The corpus covers even and odd medians, mixed scalar and range inputs, repeated values, reversed rectangles, rank coercion and errors. Both evaluators enforce a 100,000-value limit. All 18 related browser cases passed across Chromium, Firefox and WebKit, including a named range and cross-sheet references spanning two storage pages, edit invalidation, undo, redo, reopen and XLSX round trips. [Formula corpus](../tests/fixtures/formula-corpus.ts) · [Browser test](../tests/e2e/xlsx-order-statistics.spec.ts).

LibreOfficeDev 26.8.0.0.alpha0 agrees in 18 of 29 cases. It counts logical values in the tested `LARGE` and `SMALL` inputs, rejects numeric text in direct `MEDIAN` arguments and rank arguments, and rounds the tested positive fractional ranks upward. It gives `#VALUE!` in several empty or invalid-rank cases and `#NUM!` for the tested median of two large equal numbers, which OpenSheet averages without overflow. Excel desktop remains untested. [Comparison report](../benchmarks/formula-reader-order-statistics-2026-12-20-1900.json) · [Source workbook](../benchmarks/formula-reader-order-statistics-2026-12-20-1900.source.xlsx) · [Calc save](../benchmarks/formula-reader-order-statistics-2026-12-20-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=order-statistics --soffice=/path/to/soffice --output=NEW.json`.

## Fixed decimal and currency text (2026-12-20)

Both evaluators cover grouping, decimal carries, negative precision, empty argument slots, numeric text and cell errors. All 18 related browser cases passed across Chromium, Firefox and WebKit, including cross-sheet edits, history, reopen and recalculation after XLSX reimport. The XLSX formula spellings remain unprefixed, and the compatibility report flags function calls, including nested calls. [Formula corpus](../tests/fixtures/formula-corpus.ts) · [Browser test](../tests/e2e/xlsx-fixed-text.spec.ts).

LibreOfficeDev 26.8.0.0.alpha0 agrees in 20 of 29 cases. The tested locale used `￥` and a leading minus sign in `DOLLAR` results. For `FIXED`, Calc rounded a negative fractional precision down, used two decimals for the `FIXED(number,,TRUE)` slot, accepted `"1"` as the grouping flag, and rounded `-1.005` to `-1.00`. Both readers carried `999.995` to `1,000.00` and displayed `-0.004` rounded to two places as `0.00`. Excel desktop remains untested. [Comparison report](../benchmarks/formula-reader-fixed-text-2026-12-20-1900.json) · [Source workbook](../benchmarks/formula-reader-fixed-text-2026-12-20-1900.source.xlsx) · [Calc save](../benchmarks/formula-reader-fixed-text-2026-12-20-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=fixed-text --soffice=/path/to/soffice --output=NEW.json`.

## Numeric ranking and ties (2026-12-20)

The ranking corpus covers ties at both ends of the order, rectangular and reversed references, omitted and nonzero order, numeric coercion, missing matches and errors. Chromium, Firefox and WebKit exercise a named range, scores on both sides of a storage page boundary, cross-sheet updates, undo, redo, reopen and XLSX round trips. All 21 related browser cases passed. [Formula corpus](../tests/fixtures/formula-corpus.ts) · [Browser test](../tests/e2e/xlsx-rank.spec.ts).

LibreOfficeDev 26.8.0.0.alpha0 agrees in 24 of 27 cases. It treats logical true as 1 in both a scalar list and a referenced list, and returns `#VALUE!` for the tested list consisting of one numeric-text cell. OpenSheet skips logical values and text in all three cases and returns `#N/A`. Calc preserved the `_xlfn.RANK.EQ` and `_xlfn.RANK.AVG` spellings, the legacy function's unprefixed spelling and the tested empty order slot. Excel desktop remains untested. [Comparison report](../benchmarks/formula-reader-rank-2026-12-20-1900.json) · [Source workbook](../benchmarks/formula-reader-rank-2026-12-20-1900.source.xlsx) · [Calc save](../benchmarks/formula-reader-rank-2026-12-20-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=rank --soffice=/path/to/soffice --output=NEW.json`.

## Cell address text (2026-12-20)

The `ADDRESS` corpus checks A1 and R1C1 anchors, column boundaries, signed relative offsets, numeric coercion, optional arguments and sheet qualifiers. Chromium, Firefox and WebKit verify recalculation from a cross-sheet edit, history, reopen, and XLSX export and import. All 51 related browser cases passed. [Formula corpus](../tests/fixtures/formula-corpus.ts) · [Browser test](../tests/e2e/xlsx-address.spec.ts).

LibreOfficeDev 26.8.0.0.alpha0 agrees exactly in 28 of 38 cases. Six differences are sheet-qualified A1 strings. Calc uses `.` in those strings and leaves the tested Chinese name unquoted. Calc rejects two relative R1C1 offsets that OpenSheet formats, maps anchor mode 5 to an absolute address, and returns `#VALUE!` for the tested blank option references. The source and Calc save preserve explicit omitted argument slots. Excel desktop remains untested. [Comparison report](../benchmarks/formula-reader-address-2026-12-20-1900.json) · [Source workbook](../benchmarks/formula-reader-address-2026-12-20-1900.source.xlsx) · [Calc save](../benchmarks/formula-reader-address-2026-12-20-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=address --soffice=/path/to/soffice --output=NEW.json`.

## Indexed scalar choices (2026-12-20)

The `CHOOSE` corpus covers index coercion and truncation, invalid indexes, omitted choices, selected errors, references and skipped errors. Chromium, Firefox and WebKit verify recalculation after a cross-sheet edit, history, reopen and XLSX conversion, including compatibility review and recalculation after reimport. [Formula corpus](../tests/fixtures/formula-corpus.ts) · [Browser test](../tests/e2e/xlsx-choose.spec.ts).

LibreOfficeDev 26.8.0.0.alpha0 agrees in 22 of 23 independent cases. For `SUM(CHOOSE(1,A3:A4,8))`, Calc sums the selected range to 2 and OpenSheet returns `#VALUE!`. Calc preserved the omitted argument slots and rewrote Boolean literals as `TRUE()` and `FALSE()`. XLSX import and export preserve the formulas and flag possible range operands. Excel desktop remains untested. [Comparison report](../benchmarks/formula-reader-choose-2026-12-20-1900.json) · [Source workbook](../benchmarks/formula-reader-choose-2026-12-20-1900.source.xlsx) · [Calc save](../benchmarks/formula-reader-choose-2026-12-20-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=choose --soffice=/path/to/soffice --output=NEW.json`.

## Scalar value and error types (2026-12-20)

`TYPE` classifies evaluated scalar values, including formula results, and `ERROR.TYPE` identifies ordinary spreadsheet errors. Both propagate calculation exhaustion and circular references. The original local file fixture and its LibreOffice 26.8.2.2 save remain hash-pinned. Chromium, Firefox and WebKit calculate 4 for `Data!G1` in both workbooks. The Calc save has a cached 8 after writing the referenced Boolean as `TRUE()`. Browser tests verify the recalculated display, XLSX export and reimport, reload, and cross-sheet recalculation of `ERROR.TYPE` through edits and history. [Browser tests](../tests/e2e/local-file-review.spec.ts) · [Archived local file reader comparison](verification.md#local-file-review-round-trip-in-libreoffice-2026-12-03).

LibreOfficeDev 26.8.0.0.alpha0 agrees in 17 of 22 independent probes. It classifies a referenced Boolean formula as 8 and an inline logical result as 1. Two error expressions map to different error numbers or values, and the tested `ERROR.TYPE` range argument returns 3 where OpenSheet returns `#VALUE!`. XLSX conversion retains the formulas and reports potential differences when an argument could exercise incompatible semantics. Excel desktop remains untested. [Comparison report](../benchmarks/formula-reader-scalar-type-2026-12-20-1900.json) · [Source workbook](../benchmarks/formula-reader-scalar-type-2026-12-20-1900.source.xlsx) · [Calc save](../benchmarks/formula-reader-scalar-type-2026-12-20-1900.recalculated.xlsx) · [Calc TYPE reference](https://help.libreoffice.org/latest/en-GB/text/scalc/01/04060104.html).

The 54-case browser rerun passed on all three engines, including the native export regression. The first run had one WebKit timeout while waiting for the quota test’s import confirmation. That case passed in the full rerun.

After building, reproduce with `node scripts/formula-reader.mjs --tag=scalar-type --soffice=/path/to/soffice --output=NEW.json`.

## Factorials and combinations (2026-12-20)

`FACT`, `FACTDOUBLE`, `COMBIN` and `COMBINA` share scalar coercion and round their exact integer results to binary64. The corpus includes finite results near overflow and results that overflow. Chromium, Firefox and WebKit verify updates across a page boundary, undo, redo, reopen and recalculation after XLSX import. [Formula corpus](../tests/fixtures/formula-corpus.ts) · [Browser tests](../tests/e2e/xlsx-numeric-aggregation.spec.ts).

LibreOfficeDev 26.8.0.0.alpha0 agrees exactly in 16 of 27 cases. Three further values near the binary64 limit differ by less than 4 × 10⁻¹⁵ relative to the OpenSheet values. Calc returns `#VALUE!` on several invalid or overflowing inputs where OpenSheet returns `#NUM!`. Calc returns zero for `COMBINA(0,0)` and `#VALUE!` for `COMBINA(2,5)`, where OpenSheet calculates 1 and 6. Import and export flag potential `COMBINA` differences while retaining the formulas. Four extreme-input cases are covered separately by the OpenSheet corpus after the combined Calc run did not finish within the observation window. Excel desktop remains untested. [Comparison report](../benchmarks/formula-reader-combinatorics-2026-12-20-1900.json) · [Source workbook](../benchmarks/formula-reader-combinatorics-2026-12-20-1900.source.xlsx) · [Calc save](../benchmarks/formula-reader-combinatorics-2026-12-20-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=combinatorics --soffice=/path/to/soffice --output=NEW.json`.

## Integer division and common divisors and multiples (2026-12-20)

`QUOTIENT`, `GCD` and `LCM` share the function registry across both evaluators, formula help and XLSX conversion. The workbook fixtures verify decimal truncation near an integer boundary, mixed ranges, errors, the safe-integer bound and zero after an overflowing multiple. Three browser Workers verify updates across a page boundary, undo, redo, reopening and recalculation after reimport. [Formula corpus](../tests/fixtures/formula-corpus.ts) · [Browser tests](../tests/e2e/xlsx-numeric-aggregation.spec.ts).

LibreOfficeDev 26.8.0.0.alpha0 agrees in 27 of 41 cases, counting signed zero as zero. Calc saves negative zero for `QUOTIENT(-1,2)`. It rewrites a literal immediately below 0.3 to 0.3, returns different errors for zero divisors, negative inputs and some out-of-range inputs, and uses different coercion for referenced text, logical values and blanks. Calc also saves results for tested inputs or multiples at or above 2⁵³ where OpenSheet returns `#NUM!`. The XLSX tests read the Calc caches independently and verify that OpenSheet evaluates the saved expressions using its own rules, both on opening and after an edit. Excel execution remains open. [Comparison report](../benchmarks/formula-reader-integer-arithmetic-2026-12-20-1900.json) · [Source workbook](../benchmarks/formula-reader-integer-arithmetic-2026-12-20-1900.source.xlsx) · [Calc save](../benchmarks/formula-reader-integer-arithmetic-2026-12-20-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=integer-arithmetic --soffice=/path/to/soffice --output=NEW.json`.

## Paired range products (2026-12-20)

`SUMPRODUCT` pairs corresponding cells in equally shaped ranges and streams the products into a total. Chromium, Firefox and WebKit verify a cross-sheet total and a named quantity range through edits to both inputs, undo, redo, native reopen and XLSX conversion. The adapter reports array expressions such as `SUMPRODUCT(G1:G3*H1:H3)` while retaining the original formula.

LibreOffice 26.8.2.2 agrees on 17 of 20 hand-authored comparisons. It counts a referenced TRUE and a direct TRUE as one where OpenSheet uses zero. Calc also evaluates the array-expression case to 92. OpenSheet returns `#VALUE!` for that expression. The cases agree on aligned rectangular ranges, shape errors, text, blank cells and the tested referenced error. Excel execution remains open. [Microsoft documentation](https://support.microsoft.com/en-us/excel/functions/sumproduct-function), [comparison report](../benchmarks/formula-reader-sumproduct-2026-12-20-1900.json), [source XLSX](../benchmarks/formula-reader-sumproduct-2026-12-20-1900.source.xlsx), [Calc save](../benchmarks/formula-reader-sumproduct-2026-12-20-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=sumproduct --soffice=/path/to/soffice --output=NEW.json`.

## Products and sums of squares (2026-12-20)

The OpenSheet corpus checks scalar and range coercion, referenced errors, zero factors, final overflow and products whose intermediate values fall outside binary64. Browser tests exercise cross-sheet edits, undo, redo, reopen and XLSX export and reimport. [Formula fixtures](../tests/fixtures/formula-corpus.ts), [browser test](../tests/e2e/xlsx-numeric-aggregation.spec.ts).

LibreOffice 26.8.2.2 matches 20 of 27 comparisons. Calc rejects the two mixed direct-argument cases containing numeric text. Four differences involve referenced logical values. Calc returns `#NUM!` for `PRODUCT(0,1e200,1e200)` and zero when the same zero comes last. Both engines propagate errors from referenced cells in the tested `SUMSQ` range. Microsoft's `SUMSQ` documentation says errors in a referenced range are ignored. Excel execution remains unverified. [Microsoft SUMSQ](https://support.microsoft.com/en-us/excel/functions/sumsq-function), [comparison report](../benchmarks/formula-reader-numeric-aggregation-2026-12-20-1900.json), [source XLSX](../benchmarks/formula-reader-numeric-aggregation-2026-12-20-1900.source.xlsx), [Calc save](../benchmarks/formula-reader-numeric-aggregation-2026-12-20-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=numeric-aggregation --soffice=/path/to/soffice --output=NEW.json`.

## Angle conversion and trigonometry (2026-12-13)

The corpus covers radian and degree conversions, all four quadrants, both y-axis directions, signed zero on the negative x-axis, and the undefined angle at the origin. It also exercises inverse domains, conversion overflow, numeric coercion, error fallback and lazy branches. The browser regression checks cross-sheet edits, history, reopen, preserved XLSX formula names and recalculation after reimport. [Evaluator fixtures](../tests/fixtures/formula-corpus.ts), [browser test](../tests/e2e/xlsx-trigonometry.spec.ts).

LibreOffice 26.8.2.2 matches 34 of 38 values in the JSON comparison, which counts signed zero as zero. Its XLSX cache retains negative zero for `SIN(-0)` and stores `PI()` to 15 significant digits. For `ATAN2(-1,-0)`, Calc returns −180° and OpenSheet returns +180°. At the origin Calc returns zero, which also bypasses the `IFERROR` fallback. OpenSheet follows the documented `ATAN2` range and origin error. Excel execution remains unverified. [Microsoft ATAN2](https://support.microsoft.com/en-us/excel/functions/atan2-function), [report](../benchmarks/formula-reader-trigonometry-2026-12-13-1900.json), [source XLSX](../benchmarks/formula-reader-trigonometry-2026-12-13-1900.source.xlsx), [Calc save](../benchmarks/formula-reader-trigonometry-2026-12-13-1900.recalculated.xlsx).

After building, reproduce with `node scripts/formula-reader.mjs --tag=trigonometry --soffice=/path/to/soffice --output=NEW.json`.

## Expanded corpus in stable LibreOffice (2026-12-20)

LibreOffice 26.8.2.2 (`9dea406ab7695df6325b11b0e19fdca8db4b7276`) returned cached results for 1,498 of 1,499 hand-authored expectations from `db76ce1`. Chromium, Firefox and WebKit passed all 105 formula browser tests, including all 1,499 expected OpenSheet results before and after reopening. The Calc comparison uses exact values and includes OpenSheet-specific error controls. [Worker tests](../tests/e2e/formula.spec.ts).

| Date system | Corpus cases | Scored by Calc | Exact agreements | Differences | Evidence |
| --- | ---: | ---: | ---: | ---: | --- |
| 1900 | 1,322 | 1,321 | 1,022 | 299 | [Report](../benchmarks/formula-reader-stable-2026-12-20-1900.json), [source](../benchmarks/formula-reader-stable-2026-12-20-1900.source.xlsx), [Calc save](../benchmarks/formula-reader-stable-2026-12-20-1900.recalculated.xlsx) |
| 1904 | 177 | 177 | 140 | 37 | [Report](../benchmarks/formula-reader-stable-2026-12-20-1904.json), [source](../benchmarks/formula-reader-stable-2026-12-20-1904.source.xlsx), [Calc save](../benchmarks/formula-reader-stable-2026-12-20-1904.recalculated.xlsx) |

Direct OOXML readback verified both epoch flags, uncached source formulas, Calc's saved formulas, all 1,510 reported caches and the archive hashes. A repeat produced identical source workbook hashes and reproduced every observation except `NOW()-NOW()`, which returned about −1 microsecond on the first 1900 run and zero on the repeat. The volatile case is also the only changed result among the 1,144 previously measured expectations. [Repeat measurements](../benchmarks/formula-reader-stable-2026-12-20-reproducibility.json).

The complete 1900 workbook exceeded the two-minute conversion limit. Isolating the four extreme combinatorics inputs showed that only `COMBIN(1E100,5E99)` exceeded the limit on its own. It has no Calc result and does not enter either outcome count. The other three returned the same results in isolation and in the bundled run. Excel execution remains open. [Isolated timeout input](../benchmarks/formula-reader-stable-2026-12-20-timeout.source.xlsx).

After `pnpm build`, pass the stable reader executable and use a fresh output path for each command. The exclusion is listed in the 1900 report. The isolated command reproduces the bounded timeout.

```sh
node scripts/formula-reader.mjs --date-system=1900 --soffice=/path/to/soffice \
  '--exclude-expression=COMBIN(1E100,5E99)' --output=NEW_1900.json
node scripts/formula-reader.mjs --date-system=1904 --soffice=/path/to/soffice \
  --output=NEW_1904.json
node scripts/formula-reader.mjs --date-system=1900 --soffice=/path/to/soffice \
  '--expression=COMBIN(1E100,5E99)' --output=NEW_TIMEOUT.json
```

## Complete corpus in LibreOffice (2026-12-13)

LibreOffice 26.8.2.2 (`9dea406ab7695df6325b11b0e19fdca8db4b7276`) recalculated 1,144 hand-authored expectations from commit `9590011` and six unscored probes per date system. Direct OOXML readback verified both date-system flags, all source and recalculated formulas, all 1,156 cached results and the input and output SHA-256 digests. Results use exact comparisons, including for floating-point outputs. Chromium, Firefox and WebKit passed the full OpenSheet corpus in both date systems through Worker calculation and reopen. [Worker corpus](../tests/e2e/formula.spec.ts).

| Date system | Cases | Exact agreements | Differences | Evidence |
| --- | ---: | ---: | ---: | --- |
| 1900 | 967 | 772 | 195 | [Report](../benchmarks/formula-reader-stable-2026-12-13-1900.json), [source](../benchmarks/formula-reader-stable-2026-12-13-1900.source.xlsx), [Calc save](../benchmarks/formula-reader-stable-2026-12-13-1900.recalculated.xlsx) |
| 1904 | 177 | 140 | 37 | [Report](../benchmarks/formula-reader-stable-2026-12-13-1904.json), [source](../benchmarks/formula-reader-stable-2026-12-13-1904.source.xlsx), [Calc save](../benchmarks/formula-reader-stable-2026-12-13-1904.recalculated.xlsx) |

All 874 scored cases from the December 5 run remain in the corpus with the same expectations. Twelve shared 1900 cases now agree because the XLSX exporter preserves seven overflow results, supplies default `NUMBERVALUE` separators in four cases and normalizes one trailing empty `XMATCH` argument. The only other changed result among the original cases is the volatile `NOW()-NOW()` case. The 270 new cases add date differences, scalar math, legacy lookup options, text conversion and rounding comparisons, among others.

A repeat run reproduced both source workbook hashes and 1,155 of the 1,156 observations, including every nonvolatile result. `NOW()-NOW()` in 1900 mode returned zero on the first run and about −1 microsecond on the repeat. The recalculated XLSX archives had different byte hashes. Excel execution remains open.

After `pnpm build`, run `node scripts/formula-reader.mjs --date-system=1900 --soffice=/path/to/soffice --output=NEW.json`. Repeat with `--date-system=1904` and a fresh output path. The macOS arm64 release image used for these runs matches the publisher's SHA-256 `9f24fe83ab1ed5c95eb3df580119f32932f713e577feeac02bf619fb00749b55`. [The Document Foundation release metadata](https://download.documentfoundation.org/libreoffice/stable/26.8.2/mac/aarch64/LibreOffice_26.8.2_MacOS_aarch64.dmg.meta4).

## Legacy and precise rounding to multiples (2026-12-13)

LibreOfficeDev 26.8.0.0.alpha0 agreed with 32 of 38 cases for `CEILING`, `FLOOR`, `CEILING.PRECISE`, `FLOOR.PRECISE` and `ISO.CEILING`. Both readers use the default significance of 1 for a missing or empty optional argument and treat a reference to a blank significance cell as zero. This includes `FLOOR.PRECISE` with a blank reference. Legacy sign changes, error propagation and an overflowing ceiling are also covered. [Report](../benchmarks/formula-reader-legacy-precise-rounding-2026-12-13.json), [source XLSX](../benchmarks/formula-reader-legacy-precise-rounding-2026-12-13.source.xlsx), [Calc save](../benchmarks/formula-reader-legacy-precise-rounding-2026-12-13.recalculated.xlsx).

Four differences are error codes for legacy `CEILING` and `FLOOR`. Calc returns `#VALUE!` for a positive number with negative significance and for nonzero `FLOOR` with zero or blank significance. OpenSheet uses `#NUM!` for the sign error and `#DIV/0!` for the zero divisor. Calc also returns 0.3 for `ISO.CEILING(0.1+0.2,0.1)` and `#NUM!` for `FLOOR.PRECISE(1E300,1E-300)`. OpenSheet's decimal implementation returns 0.4 and `1E300` respectively. The latter calculation avoids forming a binary64 quotient. Excel execution remains open.

Reproduce after building with `node scripts/formula-reader.mjs --tag=round-legacy-precise --output=NEW.json`. XLSX uses `_xlfn.` for the `.PRECISE` names and writes `ISO.CEILING` without it. Browser tests exercise the exported names and the omitted slot, then reimport and recalculate after editing the significance. [Browser regression](../tests/e2e/xlsx-multiple-rounding.spec.ts), [evaluator fixtures](../tests/formula-corpus.test.ts).

## Scalar text cleanup (2026-12-13)

LibreOfficeDev 26.8.0.0.alpha0 agreed with 24 of 30 cases for `PROPER`, `T` and `N`. The six differences all involve `PROPER`. Calc starts a new word after a combining mark, capitalizes sharp S and ligatures differently, and leaves a tested noninitial supplementary letter uppercase. Its Boolean input becomes the text `1`. Two output-length differences follow from Calc using one character for uppercase sharp S. OpenSheet preserves combining marks within words, applies locale-independent Unicode case conversion and converts logical input to text before capitalizing. The XLSX adapter retains the formula and reports possible reader differences. Excel execution remains open. [Report](../benchmarks/formula-reader-text-scalar-2026-12-13.json), [source XLSX](../benchmarks/formula-reader-text-scalar-2026-12-13.source.xlsx), [Calc save](../benchmarks/formula-reader-text-scalar-2026-12-13.recalculated.xlsx).

Reproduce after building with `node scripts/formula-reader.mjs --tag=text-scalar-cleanup --output=NEW.json`. The evaluator corpus checks literal and referenced scalars, errors, Unicode case expansion at the cell limit and date serials in both date systems. The browser regression verifies cross-sheet changes, undo, redo, reopen and recalculation after XLSX import. [Browser regression](../tests/e2e/xlsx-text-scalars.spec.ts), [evaluator fixtures](../tests/formula-corpus.test.ts).

## Date differences (2026-12-13)

LibreOfficeDev 26.8.0.0.alpha0 agreed with 27 of 32 `DATEDIF` cases in 1900 mode and 26 of 30 in 1904 mode. Agreements cover all six units, including negative `MD` results after short months, leap-day anniversaries and discarding the time fraction. For both date systems, Calc returns zero for identical dates with an invalid unit, uses `#VALUE!` for reversed dates and accepts serials below zero or above the workbook's maximum. In 1900 mode it also rejects `1900-02-29` as date text. OpenSheet validates the unit and date bounds and accepts the 1900 compatibility day in that system. The XLSX adapter retains each formula and reports that other readers may differ. Excel execution remains open. [1900 report](../benchmarks/formula-reader-datedif-2026-12-13.json), [1904 report](../benchmarks/formula-reader-datedif-1904-2026-12-13.json).

After building, run `node scripts/formula-reader.mjs --tag=date-difference --output=NEW.json`. Add `--date-system=1904` and use a separate output path to reproduce the second run. Each report links its source workbook and Calc save by filename and hash. The shared corpus checks cached and uncached Worker evaluation, and the browser test checks cross-sheet edits, undo, redo, reopen and XLSX import and export for both date systems. [Browser regression](../tests/e2e/xlsx-datedif.spec.ts), [evaluator fixtures](../tests/formula-corpus.test.ts).

## Scalar math (2026-12-13)

LibreOfficeDev 26.8.0.0.alpha0 agreed with 34 of 42 hand-authored expectations for `SIGN`, `SQRT`, `EXP`, `LN`, `LOG10` and `LOG`. The agreements cover numeric text, sign normalization, a base below 1, exponential overflow and subnormal underflow, and error fallback. The eight differences are error codes for invalid square-root and logarithm domains, including an empty base slot and a blank base reference. OpenSheet returns `#NUM!` in those cases, and this Calc version exports `#VALUE!`. XLSX keeps the six standard function names and the empty argument slot. Excel execution remains open. [Report](../benchmarks/formula-reader-scalar-math-2026-12-13.json), [source XLSX](../benchmarks/formula-reader-scalar-math-2026-12-13.source.xlsx), [Calc save](../benchmarks/formula-reader-scalar-math-2026-12-13.recalculated.xlsx).

Reproduce after building with `node scripts/formula-reader.mjs --tag=scalar-math --output=NEW.json`. The runtime corpus exercises the same 42 cases in the pure evaluator and workbook evaluator, with and without the calculation cache. The browser regression reads cross-sheet results, changes the input to trigger domain errors, verifies history and reopen, and recalculates the exported formulas after reimport. [Browser regression](../tests/e2e/xlsx-scalar-math.spec.ts), [evaluator fixtures](../tests/formula-corpus.test.ts).

## SWITCH value matching (2026-12-13)

LibreOfficeDev 26.8.0.0.alpha0 agreed with 20 of 27 hand-authored cases. Both engines choose the first duplicate match, ignore wildcard syntax, fold text case, use the optional default and skip results for cases they do not choose. Calc matches a number with its numeric text and a logical `TRUE` with numeric 1 in the tested cases. Three blank comparisons differ. Calc also skips an error in a tested case value and continues to the next case or default. OpenSheet uses the same typed comparison as its lookup functions and propagates errors in tested case values. [Report](../benchmarks/formula-reader-switch-2026-12-13.json), [source XLSX](../benchmarks/formula-reader-switch-2026-12-13.source.xlsx), [Calc save](../benchmarks/formula-reader-switch-2026-12-13.recalculated.xlsx).

Reproduce after building with `node scripts/formula-reader.mjs --tag=logical-switch --output=NEW.json`. Both OpenSheet evaluators run the same bounded scalar selection and comparisons. Browser tests verify cross-sheet reference changes after insertion, undo, redo, reopen and recalculation after reimport. The adapter preserves `_xlfn.SWITCH` and discloses compatibility differences on import and export. Excel execution remains open. [Browser regression](../tests/e2e/xlsx-switch.spec.ts), [evaluator fixtures](../tests/formula-corpus.test.ts), [XLSX tests](../tests/interop.test.ts).

## Blank cell counts (2026-12-13)

`COUNTBLANK` counts blank cells and empty text from a single cell, a rectangular reference or a defined name. LibreOfficeDev 26.8.0.0.alpha0 agreed on eight of nine cases, including reversed bounds, ordinary cell errors and rejecting a numeric argument. OpenSheet propagated the literal `#REF!` in the ninth case. Calc rewrote the formula to `COUNTBLANK(#ref!)` and returned `#NAME?`. OpenSheet now recognizes lowercase error literals, so both XLSX files recalculate that cell to `#REF!` after their caches expire. Excel execution remains open. [Results](../benchmarks/formula-reader-countblank-2026-12-13.json), [source XLSX](../benchmarks/formula-reader-countblank-2026-12-13.source.xlsx), [Calc save](../benchmarks/formula-reader-countblank-2026-12-13.recalculated.xlsx).

The browser fixture counts a formula that returns empty text, follows its dependencies across worksheets, and checks both a direct reference and a defined name after inserting a row, undoing, redoing and reopening. It also checks that a cycle cannot become a successful count. Reproduce the reader comparison after building with `node scripts/formula-reader.mjs --tag=count-blank --output=NEW.json`. [Browser regression](../tests/e2e/formula.spec.ts).

Run on 2026-10-23 (Asia/Shanghai), using `LibreOfficeDev 26.8.0.0.alpha0 2c87e51eeaa2b413ff4ae097b2705eea1995d8e5`. This is a development build, not evidence for a stable Excel/LibreOffice release support claim.

Evidence: [result JSON](../benchmarks/formula-reader-2026-10-23.json), [synthetic source XLSX](../benchmarks/formula-reader-2026-10-23.source.xlsx), [recalculated XLSX](../benchmarks/formula-reader-2026-10-23.recalculated.xlsx). The JSON records reader version, corpus checksum, input/output SHA-256, conversion log, formulas and cached actual values. Expected values come from the hand-authored corpus; LibreOffice independently produces actual values. SheetJS only constructs the input and decodes the reader output.

Reproduce with a new result path:

```sh
node scripts/formula-reader.mjs --output=benchmarks/formula-reader-new.json
```

Use `soffice` on `PATH` or pass the executable with `--soffice=/path/to/soffice`. The script uses an isolated temporary Calc profile, invokes headless conversion with a two-minute timeout, preserves the source and recalculated workbooks beside the JSON and refuses to overwrite evidence. The corpus uses synthetic inputs.

## Year fractions (2026-12-05)

`YEARFRAC` applies the five OpenFormula day-count conventions to whole workbook dates. The source fixtures cover the documented Excel examples, reversed intervals, short and multi-year actual/actual calculations, February month ends, boundary serials and bad input. Pure and Worker evaluation check all 55 hand-authored expectations. Three browsers edit the dates and verify all five bases through undo, redo and reopen. XLSX preserves unprefixed formulas and date epochs, reports reader differences and rejects the reported approximation in strict mode. [OpenFormula day-count procedures](https://docs.oasis-open.org/office/v1.2/cs01/OpenDocument-v1.2-cs01-part2.html), [Microsoft YEARFRAC](https://support.microsoft.com/en-us/excel/functions/yearfrac-function), [browser tests](../tests/e2e/formula.spec.ts), [XLSX tests](../tests/interop.test.ts).

LibreOffice 26.8.2.2 agrees on 21 of 28 cases in 1900 mode and 21 of 27 in 1904 mode with a relative numeric tolerance of `1e-14`. The reports retain exact comparisons, which give seven and eight agreements respectively. Fourteen and thirteen additional cases differ within that tolerance. For basis 1, Calc uses 366 for March through April 2024 and 365 for July 2024 through January 2025. The OpenFormula results use 365 and 366 respectively. Calc uses 365 for the interval from serial 59 to 61 in 1900 mode. It also calculates two out-of-range serial intervals per profile and returns `#VALUE!` for out-of-range bases. Direct OOXML readback verifies both date-system flags, all source formulas and all 55 recalculated caches. Excel execution remains open. [1900 report](../benchmarks/formula-reader-yearfrac-1900-2026-12-05.json), [1904 report](../benchmarks/formula-reader-yearfrac-1904-2026-12-05.json).

After `pnpm build`, run `node scripts/formula-reader.mjs --tag=date-yearfrac --date-system=1900 --output=NEW.json` and repeat with `--date-system=1904` and a fresh output path.

## ISO date-text conversion (2026-12-05)

LibreOfficeDev 26.8.0.0.alpha0 agrees with 14 of 19 `DATEVALUE` cases in the 1900 date system and 16 of 19 in the 1904 system. It agrees on ordinary ISO dates, the upper boundary, invalid leap days in modern years, and error propagation. In both systems it rejects the combined time-and-whitespace probe and accepts `24:00` as the next day. In 1900 mode it returns 2 for `1900-01-01` and 1 for `1899-12-31`, and rejects the compatibility day `1900-02-29`. In 1904 mode it returns −1 for `1903-12-31`. Direct OOXML checks verified the workbook date-system flags, source formulas and all 38 recalculated results. [1900 report](../benchmarks/formula-reader-date-value-1900-2026-12-05.json), [1904 report](../benchmarks/formula-reader-date-value-1904-2026-12-05.json).

After `pnpm build`, run `node scripts/formula-reader.mjs --tag=date-value --output=NEW.json`. Add `--date-system=1904` for the second profile. Three browsers verify changing date text, preserving the display format, undo, redo and reopen. XLSX tests verify the unprefixed formula, the date-system flag, locale compatibility reporting and recalculation after editing the reimported sheet. Excel execution remains open. [Browser tests](../tests/e2e/formula.spec.ts), [XLSX tests](../tests/interop.test.ts).

## 360-day date counts (2026-12-05)

LibreOffice 26.8.2.2 agreed with 21 of 25 `DAYS360` cases in the 1900 date system and 21 of 23 in the 1904 system. The readers agree on ordinary month-end changes, differences between the two methods, date-time truncation and the asymmetric U.S. count for reversed arguments. Calc calculates negative serials and dates beyond year 9999 in the four boundary differences. In 1900 mode it also returns 3 for `DAYS360(60,61,TRUE)` and 0 for `DAYS360(0,1)`, versus OpenSheet's 2 and 1. Direct OOXML inspection verified the two date-system flags, unprefixed formulas and all 48 cached results. [1900 report](../benchmarks/formula-reader-days360-1900-2026-12-05.json), [1904 report](../benchmarks/formula-reader-days360-1904-2026-12-05.json).

After `pnpm build`, run `node scripts/formula-reader.mjs --tag=date-days360 --output=NEW.json`. Add `--date-system=1904` for the second profile. The browser suite verifies edit, undo, redo and reopen in Chromium, Firefox and WebKit. XLSX keeps both method formulas and the workbook date system, reports possible differences and rejects them in strict mode. Excel execution remains unverified. [OpenFormula §6.10.7](https://docs.oasis-open.org/office/OpenDocument/v1.3/cs01/part4-formula/OpenDocument-v1.3-cs01-part4-formula.pdf#page=70), [browser tests](../tests/e2e/formula.spec.ts), [XLSX tests](../tests/interop.test.ts).

## Numeric text conversion (2026-12-05)

LibreOfficeDev 26.8.0.0.alpha0 agreed with 17 of 27 hand-authored expectations. Both engines return `2500.27` for `NUMBERVALUE("2.500,27",",",".")` and `0.035` for `NUMBERVALUE("3.5%",".",",")`. The report retains differences for omitted separators, empty inputs, logical values, multi-character separators and overflow. OpenSheet uses fixed defaults when separators are omitted. A direct OOXML check verified all 27 source formulas and cached results. Excel and stable LibreOffice execution remain open. [Microsoft function reference](https://support.microsoft.com/en-us/excel/functions/numbervalue-function), [report and hashes](../benchmarks/formula-reader-numbervalue-2026-12-05.json), [source XLSX](../benchmarks/formula-reader-numbervalue-2026-12-05.source.xlsx), [Calc save](../benchmarks/formula-reader-numbervalue-2026-12-05.recalculated.xlsx).

After `pnpm build`, run `node scripts/formula-reader.mjs --tag=numeric-text --output=NEW.json`. The pure and Worker tests verify that repeated scans exhaust one shared limit. Chromium, Firefox and WebKit recalculate edited inputs through undo and reopen. XLSX writes the future-function prefix, reports affected cells and rejects them in strict mode. A formula containing the function name as literal text contributes no warning. [SpreadsheetML functions](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d1b6d44-6fc1-4ecd-8fef-0b27406cc2bf), [evaluator tests](../tests/formula-corpus.test.ts), [browser tests](../tests/e2e/formula.spec.ts), [XLSX tests](../tests/interop.test.ts).

## NUMBERVALUE default separators in XLSX (2026-12-05)

OpenSheet uses a decimal point and comma grouping for omitted options. The XLSX exporter writes those defaults explicitly for supported calls while preserving supplied separators, including an empty grouping string. Excel documents locale-based defaults and Calc documents different rules for omitted separators. The exporter keeps invalid literal numeric text calls in their original form. Supplying defaults to the invalid literal `1e2,3` had made Calc accept it as `1e23`, while keeping the omission preserves Calc's `#VALUE!` result. [Microsoft NUMBERVALUE](https://support.microsoft.com/en-us/excel/functions/numbervalue-function), [Calc NUMBERVALUE](https://help.libreoffice.org/latest/en-US/text/scalc/01/func_numbervalue.html).

LibreOffice 26.8.2.2 now matches 21 of the 27 hand-authored expectations, up from 17 in the same stable reader. Only four results changed. Grouped negative text, decimal percentages, leading decimal points and an underscore grouping case with an omitted decimal separator now agree. Independent readback verifies the 27 caches, date-system flags and file hashes. Reproduce after `pnpm build` with `node scripts/formula-reader.mjs --date-system=1900 --tag=numeric-text --soffice=/path/to/soffice --output=NEW.json`. Excel execution remains open. [Report](../benchmarks/formula-reader-numbervalue-defaults-2026-12-05.json), [source](../benchmarks/formula-reader-numbervalue-defaults-2026-12-05.source.xlsx), [Calc save](../benchmarks/formula-reader-numbervalue-defaults-2026-12-05.recalculated.xlsx).

The browser fixture checks an omitted first separator, both omitted separators, an explicitly configured decimal comma, a nested call and a quoted formula name. It verifies edits, undo, redo, reopening, the downloaded formulas and recalculation after reimport in Chromium, Firefox and WebKit. Calc recalculates the browser download to the four expected numbers and retains the literal formula-name text. Calc still returns `#VALUE!` for the empty-string case, where OpenSheet returns zero. Compatibility warnings stay enabled. [Browser test](../tests/e2e/xlsx-numbervalue.spec.ts).

## Logical XOR (2026-12-05)

LibreOfficeDev 26.8.0.0.alpha0 agreed with 14 of 15 hand-authored expectations. Both agree on odd/even parity, numeric coercion, ignored referenced text and blanks, and error propagation. The independent reader gives `#VALUE!` for `XOR("TRUE","FALSE")`. OpenSheet gives true under its shared logical coercion. The source workbook uses the `_xlfn.XOR` spelling from SpreadsheetML. This run covers the development build of LibreOffice. [SpreadsheetML grammar](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0), [report and hashes](../benchmarks/formula-reader-xor-2026-12-05.json), [source XLSX](../benchmarks/formula-reader-xor-2026-12-05.source.xlsx), [recalculated XLSX](../benchmarks/formula-reader-xor-2026-12-05.recalculated.xlsx).

After `pnpm build`, run `node scripts/formula-reader.mjs --tag=logical-xor --output=NEW.json`. The runtime tests verify the 254-argument boundary before reading cells, edits and history in Chromium, Firefox and WebKit, and formula preservation after XLSX export and reimport with the existing recalculation notice. [Evaluator tests](../tests/formula-corpus.test.ts), [browser tests](../tests/e2e/formula.spec.ts), [XLSX tests](../tests/interop.test.ts).

## Overflow literals in XLSX formulas (2026-12-05)

XLSX export spells numeric literals outside the finite binary64 range as `#NUM!` where the formula can be verified. The native cell keeps its original expression. Quoted strings and sheet names, named ranges, finite literals and unsupported formula syntax keep their original spelling. The precedence conversion can now parenthesize supported formulas containing `#NUM!`. [XLSX formula grammar](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0).

LibreOffice 26.8.2.2 previously returned `#VALUE!` for all seven overflow cases, including a skipped branch and both caught errors. The new export returns four `#NUM!` errors, two fallback values of 7 and a skipped-branch result of 3. Openpyxl independently confirms those cached values in Calc's XLSX. Across the 874 expectations and twelve probes, comparison against the previous installed adapter found exactly seven formula changes. The 1900 corpus now agrees on 609 of 755 cases, including the earlier XMATCH correction. The 1904 corpus remains at 105 of 119. Desktop Excel execution remains unverified. [Report and workbook hashes](../benchmarks/formula-reader-nonfinite-export-2026-12-05.json).

Chromium, Firefox and WebKit verify the downloaded formulas and the original native text, then reimport the XLSX and test error propagation, lazy branch selection, undo and reopen. [Browser tests](../tests/e2e/nonfinite-formula.spec.ts).

## Complete corpus in LibreOffice (2026-12-05)

LibreOffice 26.8.2.2 independently recalculated all 874 hand-authored expectations from commit `d189419`, plus six unscored coercion probes in each date system. Both date system flags, every formula row, the raw cached values and the fixture and workbook SHA-256 digests were verified. An independent second run produced identical observations and source workbook hashes in both systems. The recalculated archives had different byte hashes. [Worker corpus](../tests/e2e/formula.spec.ts).

| Date system | Cases | Exact agreements | Differences | Evidence |
| --- | ---: | ---: | ---: | --- |
| 1900 | 755 | 601 | 154 | [Report](../benchmarks/formula-reader-stable-2026-12-05-1900.json), [source](../benchmarks/formula-reader-stable-2026-12-05-1900.source.xlsx), [Calc save](../benchmarks/formula-reader-stable-2026-12-05-1900.recalculated.xlsx) |
| 1904 | 119 | 105 | 14 | [Report](../benchmarks/formula-reader-stable-2026-12-05-1904.json), [source](../benchmarks/formula-reader-stable-2026-12-05-1904.source.xlsx), [Calc save](../benchmarks/formula-reader-stable-2026-12-05-1904.recalculated.xlsx) |

Of the 543 cases shared with December 3, 542 retain their exact Calc value and all keep the same OpenSheet expectation. Calc returned roughly negative one microsecond for `NOW()-NOW()`, compared with zero in the earlier sample. The expanded corpus adds 331 scored cases, including `DATEVALUE`, `NUMBERVALUE` and `XMATCH`. Chromium, Firefox and WebKit pass the full OpenSheet corpus in both date systems through Worker calculation and reopen. The comparisons use one Calc build and locale. Excel execution remains open.

After `pnpm build`, run `node scripts/formula-reader.mjs --date-system=1900 --soffice=/path/to/soffice --output=NEW.json` at the recorded commit. Repeat with `--date-system=1904` and a fresh output path.

### Trailing XMATCH options

In the full corpus, stable Calc returned `#VALUE!` for `XMATCH(2,G1:G5,0,)`. The XLSX exporter now omits empty trailing options for XMATCH using the same rule as XLOOKUP. Stable Calc returns 2 from `_xlfn.XMATCH(2,G1:G5,0)`. In the targeted rerun, this is the only result that changed, bringing agreement from 15 to 16 of 19 XMATCH cases. The other differences involve descending binary duplicate selection, blank-to-zero matching and a lookup-cell error. Comparing the new exporter with the original source workbooks found only this one formula change across both full corpora and their probes.

Chromium, Firefox and WebKit check the imported formula, key edits, history and reopening, and verify that the XLSX download retains an interior empty slot before reverse search. Excel execution remains open. Reproduce after `pnpm build` with `node scripts/formula-reader.mjs --date-system=1900 --tag=lookup-xmatch --soffice=/path/to/soffice --output=NEW.json`. [Report](../benchmarks/formula-reader-stable-2026-12-05-xmatch-export.json), [source](../benchmarks/formula-reader-stable-2026-12-05-xmatch-export.source.xlsx), [Calc save](../benchmarks/formula-reader-stable-2026-12-05-xmatch-export.recalculated.xlsx), [browser test](../tests/e2e/xlsx-lookup-interop.spec.ts).

## Complete corpus in LibreOffice (2026-12-03)

LibreOffice 26.8.2.2 recalculated the complete hand-authored corpus. The reports record exact comparisons and retain every disagreement. Each run also records six diagnostic coercion probes without expected answers. The published workbooks have the corresponding date-system flag, and a direct check of the OOXML cached values agreed with all reported numbers, booleans, strings and errors.

| Date system | Cases | Exact agreements | Differences | Evidence |
| --- | ---: | ---: | ---: | --- |
| 1900 | 479 | 384 | 95 | [Report](../benchmarks/formula-reader-stable-2026-12-03-1900.json), [source](../benchmarks/formula-reader-stable-2026-12-03-1900.source.xlsx), [Calc save](../benchmarks/formula-reader-stable-2026-12-03-1900.recalculated.xlsx) |
| 1904 | 64 | 57 | 7 | [Report](../benchmarks/formula-reader-stable-2026-12-03-1904.json), [source](../benchmarks/formula-reader-stable-2026-12-03-1904.source.xlsx), [Calc save](../benchmarks/formula-reader-stable-2026-12-03-1904.recalculated.xlsx) |

The 290 formula-and-tag pairs shared with the earlier 260-case 1900 and 30-case 1904 alpha runs retain the same exact Calc results. The additional cases include `COUNT(A1:A7)` (Calc 3, OpenSheet 1), `MINUTE(59.5001/86400)` (Calc 0, OpenSheet 1) and `LEN(REPT("🙂",16384))` (Calc 16,384, OpenSheet `#VALUE!` at its UTF-16 text limit). The seven 1904 differences involve negative dates or serials beyond the supported upper bound. A second Calc run reproduced all observations and both source workbook hashes. The OpenSheet corpus passed both date systems before and after reopening in Chromium, Firefox and WebKit. Excel verification remains open. [1900 alpha report](../benchmarks/formula-reader-2026-11-12-nested-1900.json), [1904 alpha report](../benchmarks/formula-reader-2026-11-12-1904-boundaries.json), [browser tests](../tests/e2e/formula.spec.ts).

After `pnpm build`, run `node scripts/formula-reader.mjs --date-system=1900 --soffice=/path/to/soffice --output=NEW.json`. Repeat with `--date-system=1904` and a fresh path.

## HLOOKUP horizontal tables (2026-12-03)

LibreOfficeDev 26.8.0.0.alpha0 agrees on 12 of 16 cases. Matching cases include exact and ascending duplicate selection, an empty final argument, escaped wildcards, a blank result and fractional row indices. In the other four cases, OpenSheet returns `#REF!` for a row beyond the table, rejects unsorted approximate keys, keeps numeric and text keys distinct and propagates a lookup-cell error. Calc yields `#VALUE!`, 100, 20 and `#N/A` respectively. Excel runtime behavior remains unverified. [Report and hashes](../benchmarks/formula-reader-hlookup-2026-12-03.json), [source workbook](../benchmarks/formula-reader-hlookup-2026-12-03.source.xlsx), [Calc save](../benchmarks/formula-reader-hlookup-2026-12-03.recalculated.xlsx).

XLSX tests expire the cached values and verify results after recalculation, formula preservation through export and warnings on both paths. Chromium, Firefox and WebKit verify cross-sheet edits, undo, redo, range rewriting after a column insertion and reopen. Reproduce the independent run with `node scripts/formula-reader.mjs --tag=lookup-hlookup --output=NEW.json` after `pnpm build`. [XLSX tests](../tests/interop.test.ts), [browser tests](../tests/e2e/formula.spec.ts).

## Text delimiter extraction (2026-12-03)

LibreOfficeDev 26.8.0.0.alpha0 agreed on 14 of 25 `TEXTBEFORE` and `TEXTAFTER` cases, including ordinary forward and reverse matches, case-insensitive matching, literal wildcard characters and a supplementary Unicode delimiter. The eleven differences involve boundary matching, empty text or delimiters, fallback coercion and evaluation, invalid instance or mode arguments, and repeated overlapping delimiters searched from the right. OpenSheet preserves the fallback type, evaluates it only on a miss and counts nonoverlapping occurrences in the selected direction. Excel execution remains unverified. [Report and hashes](../benchmarks/formula-reader-text-delimiters-2026-12-03.json), [source workbook](../benchmarks/formula-reader-text-delimiters-2026-12-03.source.xlsx), [Calc save](../benchmarks/formula-reader-text-delimiters-2026-12-03.recalculated.xlsx).

The XLSX tests expire imported caches and verify formula results, future-function prefixes, omitted arguments and compatibility warnings. Chromium, Firefox and WebKit verify edits, fallback errors, undo, redo and reopen. Reproduce the independent readback after `pnpm build` with `node scripts/formula-reader.mjs --tag=text-delimiters --output=NEW.json`. [XLSX tests](../tests/interop.test.ts), [browser tests](../tests/e2e/formula.spec.ts).

## XMATCH positions (2026-12-03)

LibreOfficeDev 26.8.0.0.alpha0 agreed on 15 of 19 cases, including reverse exact search with an omitted match mode, wildcard matching, nearest positions and an `INDEX` composition. Its results differed for descending binary duplicates, a blank cell compared with zero, an error encountered during lookup and an explicitly empty trailing search argument. OpenSheet returns the first exact duplicate in binary search, compares blanks as zero, propagates encountered errors and uses the default search mode when that argument is omitted. Excel runtime behavior remains unverified. [Report and hashes](../benchmarks/formula-reader-xmatch-2026-12-03.json), [source workbook](../benchmarks/formula-reader-xmatch-2026-12-03.source.xlsx), [Calc save](../benchmarks/formula-reader-xmatch-2026-12-03.recalculated.xlsx).

The XLSX tests verify recalculation after dependency edits and check the `_xlfn.XMATCH` name, the omitted argument and the lookup warning on both conversion paths. Chromium, Firefox and WebKit verify the returned position and its use by `INDEX` across edits, undo, redo and reopen. Run `node scripts/formula-reader.mjs --tag=lookup-xmatch --output=NEW.json` after `pnpm build` to repeat the independent run. [XLSX tests](../tests/interop.test.ts), [browser tests](../tests/e2e/formula.spec.ts).

## Conditional minimum and maximum (2026-12-03)

LibreOfficeDev 26.8.0.0.alpha0 agreed on 16 of 17 `MINIFS` and `MAXIFS` cases. These include wildcard criteria, multiple conditions, offset ranges of the same shape, missing matches, shape errors and selected value-cell errors. The remaining case matches a logical `TRUE` in the result range. Calc returns 1, while OpenSheet skips logical values in result cells and returns 0. Excel execution remains unverified. [Report and hashes](../benchmarks/formula-reader-conditional-extrema-2026-12-03.json), [source workbook](../benchmarks/formula-reader-conditional-extrema-2026-12-03.source.xlsx), [Calc save](../benchmarks/formula-reader-conditional-extrema-2026-12-03.recalculated.xlsx).

Chromium, Firefox and WebKit verify recalculation after changing both the criteria and value range on another sheet, plus undo, redo and reopen. The XLSX round trip checks that the Calc save recalculates after a dependency edit and that export retains the future-function names. Reproduce the independent run after `pnpm build` with `node scripts/formula-reader.mjs --tag=conditional-extrema --output=NEW.json`. [Browser test](../tests/e2e/formula.spec.ts), [XLSX test](../tests/interop.test.ts).

## Custom working calendars (2026-12-03)

LibreOfficeDev 26.8.0.0.alpha0 agreed on 13 of 18 cases in the 1900 system and five of six in the 1904 system. It matched Friday–Saturday and custom text weekends, an omitted weekend before the holiday argument, inclusive counts, and an all-days-off count. The differences cover a negative fractional offset, three invalid numeric weekend codes, and two results outside OpenSheet's supported serial range. Excel runtime behavior remains unverified. [1900 results](../benchmarks/formula-reader-custom-working-calendar-2026-12-03-1900.json), [1904 results](../benchmarks/formula-reader-custom-working-calendar-2026-12-03-1904.json).

The XLSX test imports both independently recalculated files, expires their caches and verifies the new formulas at runtime and in the exported bytes. Browser tests exercise edits to both weekend and holiday cells in each date system, including undo, redo and reopen. Reproduce the independent runs after `pnpm build` with `node scripts/formula-reader.mjs --tag=custom-working-calendar --date-system=1900 --output=NEW_1900.json` and the corresponding 1904 command. [XLSX tests](../tests/interop.test.ts), [browser tests](../tests/e2e/formula.spec.ts).

## Working day calculations (2026-12-03)

LibreOfficeDev 26.8.0.0.alpha0 agreed on 19 of 21 probes in the 1900 date system and six of seven in the 1904 system. The matches include forward and reverse offsets, duplicate and blank holidays, reference errors, inclusive counts and adjacent weekends. Calc returned serial −1 when moving before the lower bound and 2958468 when moving after the 1900 upper bound. OpenSheet returns `#NUM!` for those three cases. The reports pin the source and recalculated workbooks and keep every observed result. [1900 evidence](../benchmarks/formula-reader-working-calendar-2026-12-03-1900.json), [1904 evidence](../benchmarks/formula-reader-working-calendar-2026-12-03-1904.json).

A day-by-day Gregorian model verifies both directions across seven start weekdays against the production arithmetic. Browser Worker tests edit a holiday through the dependency graph and verify recalculation, undo, redo and reopen in both date systems. The XLSX tests recalculate after expiring Calc caches and verify the workbook epoch and function names after byte export. Stable LibreOffice and Excel remain unverified for these cases. [Oracle tests](../tests/formula-corpus.test.ts), [browser tests](../tests/e2e/formula.spec.ts), [adapter tests](../tests/interop.test.ts).

After `pnpm build`, run `node scripts/formula-reader.mjs --tag=working-calendar --date-system=1900 --output=NEW_1900.json`. Repeat with `--date-system=1904` and a fresh output path.

## Unicode character codes and exact text comparison (2026-12-03)

LibreOfficeDev 26.8.0.0.alpha0 matched 18 of 23 hand-authored expectations. The matches include supplementary Unicode characters, case and space distinctions, decimal truncation and out-of-range errors. Calc compared the coerced logical value differently from the text `"TRUE"`. Its saved cells contained U+0000 for code zero and the corresponding `IFERROR` probe, an empty string for the first high surrogate and `?` for the last low surrogate. OpenSheet uses its shared logical-to-text coercion and returns the documented Excel errors for zero and surrogate code points. [Report and hashes](../benchmarks/formula-reader-character-codes-2026-12-03.json), [source workbook](../benchmarks/formula-reader-character-codes-2026-12-03.source.xlsx), [Calc save](../benchmarks/formula-reader-character-codes-2026-12-03.recalculated.xlsx), [Microsoft UNICHAR](https://support.microsoft.com/en-us/excel/functions/unichar-function).

After `pnpm build`, run `node scripts/formula-reader.mjs --tag=text-character-codes --output=NEW.json`. Excel and stable LibreOffice remain unverified for these cases.

## Observed differences

The [260-case 1900 run](../benchmarks/formula-reader-2026-11-12-nested-1900.json) adds six hand-authored nested IF, IFERROR, aggregation and arithmetic cases; all six agree with this LibreOfficeDev build. The [exact corpus snapshot](../tests/fixtures/formula-corpus-nested-2026-11-12.txt) and source/recalculated workbooks are retained. The run records 203 agreements and 57 differences overall; it does not establish Excel or stable LibreOffice compatibility.

The later [223-case 1900 run](../benchmarks/formula-reader-2026-11-11-minmax-1900.json) includes ten new MIN/MAX direct-versus-reference cases. Seven agree with LibreOfficeDev; its results differ for direct numeric text in both functions and for `MIN(A1,2)` when A1 contains TRUE. The current OpenSheet contract follows the direct/reference distinction in Microsoft's MIN/MAX documentation, with a narrower locale-independent numeric-text grammar; actual Excel behavior and other reader versions remain unverified. The report retains source and recalculated workbooks and all 47 disagreements; these are not silently treated as passes.

The subsequent [230-case 1900 run](../benchmarks/formula-reader-2026-11-11-sum-1900.json) adds seven SUM direct/reference cases. Four agree with the same LibreOfficeDev alpha; it returns `#VALUE!` for two numeric-text arguments and includes a referenced boolean in one case. The OpenSheet profile follows Microsoft's SUM example for the direct/reference distinction. Empty and nonnumeric direct text behavior and the narrower numeric grammar remain part of the explicit OpenSheet profile, not verified Excel results. Both runs retain their exact source-corpus snapshots under `tests/fixtures/` and hash-pinned workbooks.

The [233-case 1900 run](../benchmarks/formula-reader-2026-11-11-average-1900.json) adds AVERAGE cases for invalid direct text, empty direct text and referenced numeric text. All three agree with the LibreOfficeDev alpha. This does not resolve direct boolean or valid numeric-text behavior; a combined direct-text/boolean probe in the report produced an error in this reader. The source corpus and both XLSX artifacts are pinned.

The [240-case 1900 run](../benchmarks/formula-reader-2026-11-11-nonfinite-1900.json) adds seven formulas containing `1e309`. LibreOfficeDev rewrote that literal as `INF` and returned `#VALUE!` in all seven, including a skipped IF branch. OpenSheet represents the literal as a `#NUM!` error and applies its normal IF/IFERROR laziness. These differing results are retained, not treated as Excel parity. The exact source corpus and both XLSX artifacts are pinned; actual Excel behavior is unverified.

The separate [AVERAGE coercion probe](../benchmarks/average-coercion-reader-2026-11-11.json) isolates eight direct and referenced values. LibreOfficeDev returns 1.5 for both `AVERAGE(TRUE,2)` and `AVERAGE(A1,2)` with A1 = TRUE, and `#VALUE!` for `AVERAGE("7",2)`; OpenSheet returns 2 in each case. Microsoft's [worksheet-function support page](https://support.microsoft.com/en-us/excel/functions/average-function) says direct booleans and numeric text are not counted, while its [Excel interop API reference](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel.worksheetfunction.average?view=excel-pia) says they are counted. These documents describe different entry points and cannot alone establish worksheet behavior. No actual Excel measurement was available, so this discrepancy remains unresolved rather than being presented as compatibility. The report retains generated and reader-saved XLSX files, source/build fingerprints and hashes.

36 of 46 initial expected results agree. Ten differ; none is silently reclassified as a pass:

| Cases                       | Observation                                                                                   | Interpretation / next action                                                                                                                       |
| --------------------------- | --------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------- |
| SUM/AVERAGE of A1:A5        | LibreOffice includes TRUE as 1, producing 3 / 1.5 instead of 2 / 2                            | Reader semantic difference. Preserve the stated Excel-oriented numeric-reference contract until versioned Excel evidence is available.             |
| Three COUNT reference cases | LibreOffice counts both boolean cells, increasing each count by two                           | Conflicts with the consulted Microsoft COUNT reference rule; record per-reader difference rather than changing expected values to fit this reader. |
| COUNTA(A1:A7)               | Empty text A5 is present in source XLSX but absent after conversion; result drops from 6 to 5 | Actual file-interchange loss. Separate cell-state loss from formula evaluation; add to IO fixture/report acceptance.                               |
| SUM(IF(TRUE,A1:A3,0))       | LibreOffice returns 3                                                                         | Array-valued branch outside the current OpenSheet scalar-only profile.                                                                             |
| ROUND(1,101)                | LibreOffice returns 1                                                                         | Current OpenSheet digit-limit difference; numeric/precision policy remains open.                                                                   |
| SUM() and IF(TRUE)          | Reader rewrites to SUM(0) and IF(TRUE(),TRUE()), producing 0 / TRUE                           | Arity/default-argument difference; retain exact source and rewritten formulas.                                                                     |

Six additional probes record direct text/boolean coercion behavior. LibreOffice rejects the numeric-text aggregation probes and direct logical strings with `#VALUE!`; these observations do not settle Excel semantics.

Input/output inspection also found that typed boolean cells are exported by LibreOffice as `TRUE()` / `FALSE()` formulas with boolean caches. OpenSheet now implements both calls. A regression imports this actual reader output, expires imported caches with an edit and verifies values again after close/reopen.

## Expanded text profile and export correction

The first text run ([80-case evidence](../benchmarks/formula-reader-2026-10-23-text.json)) exposed eight NAME errors because modern function names were written without their OOXML `_xlfn.` prefix. Export now inserts that prefix at function tokens and preserves quoted text/sheet names. The independent harness uses the same adapter conversion; it does not invoke OpenSheet evaluation to produce actual values.

The corrected [81-case run](../benchmarks/formula-reader-2026-10-23-text-prefixed.json), with preserved source/recalculated XLSX artifacts, agrees on 66 and differs on 15. The export-related NAME errors are gone. The ten original differences remain; five added differences are Unicode uppercase sharp-s (`STRASSE` versus reader `STRAẞE`) and four CONCAT/TEXTJOIN boolean conversions (OpenSheet TRUE/FALSE versus reader 1/0). These remain explicit semantic discrepancies, not passing cases. A raw-prefix import regression verifies two independently computed text results after cache expiry and persistence reopen.

The function registry contains 24 functions. Text output limits, Unicode counting, empty joins, invalid arguments and error fallback have pure/Worker tests. This does not complete the date/rounding profile or settle Excel locale/compatibility modes.

## Rounding and conditional expansion

The [113-case numeric run](../benchmarks/formula-reader-2026-10-23-numeric.json) agrees on 96 and differs on 17. Its 32 added cases agree on 30: the reader returns zero for ROUNDUP(1,-1000), while OpenSheet reports unrepresentable output as `#NUM!`; and the reader accepts IFS(TRUE,7,FALSE) as 7, while OpenSheet rejects an incomplete pair before evaluation. The previous 15 discrepancies remain. Ordinary directed rounding, decimal MOD, IFNA error discrimination and the tested lazy IFS branches agree with this exact reader build. Source/recalculated workbooks and hashes are preserved beside the JSON. These observations do not establish Excel behavior.

## Date-system expansion

The [139-case 1900 run](../benchmarks/formula-reader-2026-10-23-dates.json) agrees on 109 and differs on 30, including 13 new date differences. This reader uses an 1899-12-30 base for early dates without the fictional 1900 leap day, interprets DATE(24,2,29) as 2024 rather than the documented Excel offset to 1924, permits some negative/out-of-range serials, and differs in error classification for negative years. Exact observations and rewritten formulas remain in the evidence rather than being adjusted to pass.

The [expanded 1904 run](../benchmarks/formula-reader-2026-11-12-1904-boundaries.json) compares 30 hand-authored cases, including the 2000 and 2100 century boundaries, overflow, fractional serials and maximum dates. LibreOfficeDev 26.8.0.0.alpha0 agrees on 28; it returns -1 for `DATE(1903,12,31)` and 10000 for `YEAR(2957004)`, where OpenSheet returns `#NUM!`. The [corpus snapshot](../tests/fixtures/formula-corpus-1904-boundaries-2026-11-12.txt), input and recalculated workbooks are hash-pinned. Reproduce with `node scripts/formula-reader.mjs --date-system=1904 --output=NEW.json` after building the packages. The reader is an alpha build, and these samples do not establish Excel or locale behavior.

The separate [1904 run](../benchmarks/formula-reader-2026-10-23-dates-1904.json) agrees on 11/13. Its two discrepancies are acceptance of serial -1 and year 10000, which the supported OpenSheet date range rejects. Both sets preserve source and recalculated workbooks with hashes and date-system metadata. A regression imports the actual 1904 reader output, expires caches and checks DATE/YEAR/DAY using the persisted 1904 system.

## Conditional aggregation expansion

The [161-case conditional run](../benchmarks/formula-reader-2026-10-23-conditional.json) agrees on 128 and differs on 33. Among the 22 new cases, 19 agree; the three new discrepancies are COUNTIF numeric-text matching (`">1"`: OpenSheet 2, reader 1) and wildcard matching (`"*"`: 2 versus 5, `"?"`: 1 versus 2). These reflect the explicit type/matching profile and are retained, not silently counted as agreement. The other 30 differences predate this family. The source/recalculated XLSX artifacts and hashes accompany the JSON.

## Lookup expansion

The [191-case lookup run](../benchmarks/formula-reader-2026-10-23-lookup.json) agrees on 152 and differs on 39. Of 30 added cases, 24 agree. Six new differences comprise three unsupported-mode cases (MATCH approximate, VLOOKUP approximate, XLOOKUP binary search), one VLOOKUP column-bound error classification, and two XLOOKUP nearest matches where this reader treats TRUE as numeric 1 while OpenSheet keeps logical values type-distinct. First/last duplicate-key matches and case-insensitive matches agree in the new synthetic D:E input table.

Preserved raw-prefix output is also used by an import regression: an independently calculated XLOOKUP returns 30; after importing and editing its selected source value to 90, OpenSheet recalculates to 90 rather than retaining the external cache. Full Excel/stable-reader acceptance remains open.

## Acceptance still open

The later [191-case rounding rerun](../benchmarks/formula-reader-2026-10-30-round.json) agrees on 153 cases. `ROUND(1,101)` now returns 1, matching this reader; the remaining 38 differences are retained. ROUND uses the shortest round-trippable decimal and nearest rounding with ties away from zero, including bounded extreme exponents. Several ordinary examples follow the [Microsoft ROUND reference](https://support.microsoft.com/en-us/excel/functions/round-function). That reference and the development-reader run do not establish full Excel floating-point compatibility, fractional digit handling, or stable-reader acceptance.

The [196-case ordered-lookup rerun](../benchmarks/formula-reader-2026-10-30-ordered-lookup-fixed.json) adds five ascending/descending MATCH and VLOOKUP examples, including duplicate keys; all five match this development reader, for 158 agreements and 38 remaining differences. The [first attempt](../benchmarks/formula-reader-2026-10-30-ordered-lookup.json) incorrectly excluded the new input columns from the source workbook's `!ref` and produced five spurious `#N/A` results; the original artifact remains available and the corrected run includes the cells. The implementation explicitly rejects mixed-type or unsorted approximate keys, rather than claiming Excel parity for them. These fixtures do not establish stable-reader or Excel behavior across all types and collation rules.

The [201-case binary-lookup run](../benchmarks/formula-reader-2026-10-30-binary-lookup.json) adds five XLOOKUP binary search fixtures for ascending and descending data, nearest matches and fallback. All five agree with this LibreOffice development build, giving 163 agreements and 38 remaining differences. Duplicate selection, mixed types, unsorted inputs and stable-reader/Excel behavior are not established by these five fixtures.

Six subsequent duplicate-key probes were promoted to the [207-case corpus](../benchmarks/formula-reader-2026-10-30-binary-duplicates-corpus.json): five agree and one differs. For descending exact search of duplicate key 2, OpenSheet selects the first matching vector position (value 21), while this LibreOfficeDev build selects the next duplicate (value 40). Nearest binary lookup follows the insertion boundary. Excel and stable LibreOffice duplicate selection remain unverified; no compatibility equivalence is claimed.

These are actual independent recalculation observations, not complete CALC-01 or IO-03 acceptance. Excel versioned runs, stable LibreOffice confirmation, property/visual comparisons, full date/precision profiles and resolution or explicit supported-profile treatment of every difference remain required. No broad lossless XLSX claim is made.

## Mixed comparisons and concatenation

The [213-case run](../benchmarks/formula-reader-2026-11-10-comparison.json) adds six mixed-type and boolean-concatenation examples. It records 169 agreements and 44 differences overall. One new numeric/text comparison agrees; four text/boolean ordering cases and `TRUE&"/"&FALSE` differ: this LibreOfficeDev build orders boolean before text and returns `1/0` for the concatenation, while OpenSheet orders text before boolean and returns `TRUE/FALSE`. The former OpenSheet comparison was internally inconsistent under operand reversal; the new documented ordering fixes that defect without claiming equivalence with this reader or Excel. Stable-reader and Excel results remain unverified.
## Projected SUMIF at the A1 row boundary (2026-11-11)

An openpyxl-authored [source](../benchmarks/conditional-boundary-2026-11-11-source.xlsx) has A1=A2=1 and A1048576=2. LibreOfficeDev 26.8.0.0.alpha0 recalculated `SUMIF(A1:A2,">0",A1048576)` as 2 and `SUMIF(A1:A2,">2",A1048576)` as 0 in the [saved result](../benchmarks/conditional-boundary-2026-11-11-libreoffice.xlsx). Source and result SHA-256 are `40c7764f8f4762afc27936f8c76759d49c164aeefce29ae0db6feaad2bd7db4c` and `f85fb1b9e885763b7a6d8191267b07f5db5a96b8a817cd1d6bc711024248917a`. The results were read with openpyxl `data_only=True`.

The pure OpenSheet evaluator now returns `#REF!` when a matched projected cell exceeds the A1 parser's address limit; it does not call the supplied reader outside that limit. An unmatched projected cell is not read. This differs from the first LibreOfficeDev result, and actual Excel behavior remains unverified. OpenSheet's workbook dimensions are lower than the A1 parser limits, so a separate three-browser test covers its own sheet boundary instead of claiming an end-to-end reproduction of the millionth row.

## ROUND with fractional digits (2026-11-11)

Four cases with positive and negative fractional digit counts now truncate the count toward zero before rounding. All four agree with LibreOfficeDev 26.8.0.0.alpha0 in the [244-case independent run](../benchmarks/formula-reader-2026-11-11-round-fraction-1900.json); 187 expectations agree overall and 57 differ. The [exact corpus snapshot](../tests/fixtures/formula-corpus-round-fraction-2026-11-11.txt) and reader-generated workbooks referenced by the report are retained. Microsoft's [ROUND documentation](https://support.microsoft.com/en-us/excel/functions/round-function) describes positive, zero and negative digit counts but does not settle fractional counts in its examples. Actual Excel and broader floating-point edge compatibility remain unverified.

## Exponentiation precedence and XLSX exchange (2026-11-11)

OpenSheet's existing native formula grammar treats `^` as right-associative and places unary negation below exponentiation. Microsoft's [operator-precedence documentation](https://support.microsoft.com/en-gb/excel/the-order-in-which-excel-performs-operations-in-formulas) specifies left-to-right evaluation for equal-precedence operators and lists negation before exponentiation. A separate openpyxl-authored [source](../benchmarks/formula-precedence-2026-11-11-source.xlsx) evaluated by LibreOfficeDev 26.8.0.0.alpha0 produced 64, 4, 512 and 4 for `2^3^2`, `-2^2`, `2^(-3^2)` and `(-2)^2`, respectively, in this [reader output](../benchmarks/formula-precedence-2026-11-11-libreoffice.xlsx). The source and result hashes are `65b2bae965b2ba569cc822ef2852cd0cf6fd02f04354603a970c8cbbaec70db5` and `14566b1cc2dde8e5142d85dafc80ef1b44b64e1255495b4d929319ffff46bd6d`.

Changing native parsing in place would change existing workbook results. The XLSX adapter now parses supported potentially affected formulas using the source profile and emits explicit parentheses, verifying that the other parser reconstructs the same syntax tree. Unparseable formulas, unknown functions, error literals and rewrites exceeding the text limit retain their original text and produce an approximation warning; strict import rejects that fallback. The conservative detector may also normalize harmless formulas. An independent [export probe](../benchmarks/precedence-export-reader-2026-11-11.json) confirms four native results after recalculation by this LibreOfficeDev build. This does not establish Excel-version-specific results, unsupported formula handling, numeric literal parity or general workbook compatibility; a versioned native formula-semantics migration remains open.

An expanded generated grammar exposed a missed unary-plus case, `2^+3^2`; the detector now handles both prefix signs. An independent [openpyxl-authored source](../benchmarks/plus-precedence-2026-11-11-source.xlsx) and [LibreOfficeDev output](../benchmarks/plus-precedence-2026-11-11-libreoffice.xlsx) give 64 for that expression and 1 for `+1^++1`. Their SHA-256 hashes are `43c8b6acae31886b697a4f1088c257d8cacf448d013c3a5b16295d38c0fabb6e` and `90a7fb2ec64fa8476447bad399e65457d7c6ac4743e2bd4929e7b3e33a7c61f9`. These two cases do not establish full unary-operator compatibility.

# Numeric text radix prefixes (2026-11-11)

The [LibreOfficeDev 26.8 alpha report](../benchmarks/formula-reader-2026-11-11-radix-1900.json) independently recalculates `ROUND` with `0x10`, `0b10` and `0o10` as text and returns `#VALUE!` for each; `1e2` returns 100. Source and recalculated workbooks and hashes accompany the report. OpenSheet's shared scalar numeric conversion now rejects these programming-language prefixes while retaining decimal exponent notation. The corpus tests pure and asynchronous calculation, and browser tests cover referenced values, recalculation, history and reopen. This is one reader and four literal probes, not a complete Excel or locale coercion contract; other differences in the report remain unresolved.

A [follow-up independent report](../benchmarks/formula-reader-2026-11-11-radix-contexts-1900.json) also agrees on six expressions using radix-prefixed text in arithmetic, `MOD`, `MID`, `DATE`, `INDEX` and `MATCH`; each returns `#VALUE!`. The corpus exercises the pure and asynchronous evaluators, and browser tests verify the latter four contexts survive reopening in three engines. This still represents one independent reader and a small set of literal arguments, not a complete coercion or Excel compatibility claim.

## Exact lookup errors and blanks (2026-11-22)

The [hand-authored 12-case corpus](../tests/fixtures/lookup-error-corpus.json) exercises exact MATCH and VLOOKUP around a literal `#DIV/0!`, truly blank cells, and a formula returning empty text. The [retained source, LibreOfficeDev alpha save and observations](../benchmarks/lookup-error-reader-2026-11-22.json) agree with the current OpenSheet profile on six cases and differ on six. In this run the reader skipped the tested error for exact lookup and did not match numeric zero to an empty cell; its wildcard lookup also returned a different match. These are observations of one development reader, not a claim about Excel or all LibreOffice versions. [Microsoft's MATCH reference](https://support.microsoft.com/en-us/excel/functions/match-function) describes exact and wildcard matching but does not establish these error/blank cases. The current documented OpenSheet semantics remain unchanged pending an explicit compatibility decision and independent Excel evidence.

Run `python3 scripts/lookup-error-reader.py benchmarks/NEW-NAME.json` to create new evidence without overwriting earlier files. `pnpm exec vitest run tests/lookup-reader-corpus.test.ts` pins the fixture, source inputs, formulas, both XLSX hashes and every saved result. `pnpm exec playwright test tests/e2e/lookup-reader-corpus.spec.ts` verifies current Worker behavior, recalculation after editing, history and reopen in three engines; it does not exercise a native spreadsheet UI or establish reader visual behavior.

## CLEAN and SUBSTITUTE (2026-12-02)

LibreOffice 26.8.2.2 recalculated the 22 tagged text-cleanup cases and agreed with 19 expected results. It removed U+007F and U+0085 in `CLEAN`, converted a logical `TRUE` argument to the string `1`, and rejected a `SUBSTITUTE` occurrence of `1e20`. OpenSheet removes U+0000–U+001F, uses its shared text coercion for logical values, and leaves text unchanged when a positive occurrence exceeds the available matches. The first probe embedded a carriage return in an XLSX formula and exposed an OOXML escaping difference. The retained reader case uses tabs and newlines. The OpenSheet corpus and Worker tests cover carriage returns separately. [Reader report](../benchmarks/formula-reader-text-cleanup-2026-12-02.json) · [Source XLSX](../benchmarks/formula-reader-text-cleanup-2026-12-02.source.xlsx) · [Recalculated XLSX](../benchmarks/formula-reader-text-cleanup-2026-12-02.recalculated.xlsx).

Run the targeted comparison with the desired `soffice` executable on `PATH` and the adapter built by `pnpm build`.

```sh
node scripts/formula-reader.mjs --tag=text-clean --tag=text-substitute \
  --output=benchmarks/NEW_TEXT_CLEANUP.json
```

The shared evaluator corpus covers literal dollar signs, case sensitivity, nonoverlapping matches, Unicode, blank and error propagation, and invalid occurrences. A Worker fixture reaches exactly 32,767 UTF-16 code units and then crosses the limit. It checks the resulting error, fallback, undo, redo and reopen in Chromium, Firefox and WebKit. Excel calculation remains unverified. [Microsoft CLEAN reference](https://support.microsoft.com/en-gb/excel/functions/clean-function) · [Microsoft SUBSTITUTE reference](https://support.microsoft.com/en-us/excel/functions/substitute-function).

## EDATE and EOMONTH (2026-12-02)

LibreOffice 26.8.2.2 independently recalculated 23 formulas in the 1900 date system and 14 in the 1904 system. It agreed with 18 and 11 respectively. Agreements cover month-end clamping, signed fractional offsets, removal of the time fraction, leap years and 2100, ISO date text, and ordinary error propagation. Results were identical on a second conversion. [1900 report](../benchmarks/formula-reader-month-shift-1900-2026-12-02.json) · [1904 report](../benchmarks/formula-reader-month-shift-1904-2026-12-02.json).

The eight differences cover the fictional February 29, 1900, month-end at 1900 serial zero, negative or above-maximum serials, and the error code for an enormous finite offset. OpenSheet keeps its nonnegative serial range through December 31, 9999. For month arithmetic it treats 1900 serial zero as December 31, 1899, and serial 60 as February 29, 1900. For example, moving one month from serial 60 produces March 29 in OpenSheet and March 28 in Calc. Actual Excel behavior at these boundaries remains unverified. [Microsoft EDATE](https://support.microsoft.com/en-us/excel/functions/edate-function) · [Microsoft EOMONTH](https://support.microsoft.com/en-us/excel/functions/eomonth-function).

Formula tests also evaluate the EDATE expressions from the 14 independently saved calendar-fill sequences. XLSX tests recalculate selected reader-saved EDATE and EOMONTH cells after invalidating imported caches, then check the exported names and date system. The real Worker tests edit the month offset and verify the date display through undo, redo and reopen in Chromium, Firefox and WebKit. [Date tests](../tests/date-formula.test.ts) · [Calendar-fill tests](../tests/calendar-series.test.ts) · [Worker tests](../tests/e2e/formula.spec.ts).

## WEEKDAY, WEEKNUM and ISOWEEKNUM (2026-12-02)

LibreOffice 26.8.2.2 agreed on 28 of 34 cases in the 1900 system and 12 of 13 in the 1904 system. Calc reports `#VALUE!` for two unsupported return types and calculates three serials outside the OpenSheet date range. Calc returns 53 for `WEEKNUM(1,2)` and 1 for `WEEKNUM(DATE(2020,12,31))`. OpenSheet returns 1 and 53 using the Gregorian calendar-year week numbering described by Microsoft for those modes. Direct Excel execution remains pending. [Microsoft WEEKNUM](https://support.microsoft.com/en-us/excel/functions/weeknum-function).

Each report records formula-level results and hashes for its source and recalculated workbooks. The XLSX regression tests recalculate formulas from the saved workbooks and check that `_xlfn.ISOWEEKNUM` and the workbook date system survive export. Browser Worker tests change a date across an ISO week boundary and check recalculation, undo, redo and reopen. [1900 report](../benchmarks/formula-reader-week-1900-2026-12-02.json) · [1904 report](../benchmarks/formula-reader-week-1904-2026-12-02.json) · [Interop tests](../tests/interop.test.ts) · [Worker tests](../tests/e2e/formula.spec.ts).

```sh
pnpm build
for system in 1900 1904; do
  node scripts/formula-reader.mjs --tag=date-week --date-system="$system" \
    --output="benchmarks/formula-reader-week-$system-2026-12-02.json"
done
```

Use the built adapter and the desired `soffice` executable on `PATH`. Run once with each date system and fresh output paths.

```sh
node scripts/formula-reader.mjs --tag=date-month-shift --date-system=1900 \
  --output=benchmarks/NEW_MONTH_SHIFT_1900.json
node scripts/formula-reader.mjs --tag=date-month-shift --date-system=1904 \
  --output=benchmarks/NEW_MONTH_SHIFT_1904.json
```

## Clock and time components (2026-12-02)

LibreOffice 26.8.2.2 independently recalculated 31 clock and time-component cases under the 1900 system and seven under the 1904 system. It agreed on 21 and six, respectively. Agreements include ordinary construction, component overflow, 24-hour clock text with fractional seconds, and extracting seconds near the last supported date. [1900 report](../benchmarks/formula-reader-time-1900-2026-12-02.json) · [1904 report](../benchmarks/formula-reader-time-1904-2026-12-02.json).

The 11 differences cover fractional and out-of-range `TIME` arguments, clock text such as `24:00` and `12:60`, component extraction close to the next minute or hour, and serials outside the supported date range. Calc allows overflow in some clock text and truncates the hour and minute fields where OpenSheet rounds all three fields together. OpenSheet uses the same whole-second rounding for the functions and the clock display. The corpus checks an exact binary64 half-second point and values on both sides of a minute boundary. Excel behavior remains unverified. [Time profile](formulas.md#date-profile).

The real Worker cases edit clock text across the day boundary, reject invalid text, and verify component values and `hh:mm:ss` display after undo, redo and reopen in both date systems. [Browser tests](../tests/e2e/formula.spec.ts).

Run with the adapter built and the desired `soffice` on `PATH`.

```sh
node scripts/formula-reader.mjs --tag=date-time --date-system=1900 \
  --output=benchmarks/NEW_CLOCK_1900.json
node scripts/formula-reader.mjs --tag=date-time --date-system=1904 \
  --output=benchmarks/NEW_CLOCK_1904.json
```

## REPLACE and REPT (2026-12-02)

LibreOffice 26.8.2.2 recalculated 25 position-based replacement and repetition cases and agreed with 18. Agreements include insertion and append, fractional position and count handling, Unicode code-point positions in emoji and combining sequences, and repetition at the ASCII output limit. [Reader report](../benchmarks/formula-reader-replace-repeat-2026-12-02.json) · [Source XLSX](../benchmarks/formula-reader-replace-repeat-2026-12-02.source.xlsx) · [Recalculated XLSX](../benchmarks/formula-reader-replace-repeat-2026-12-02.recalculated.xlsx).

The seven differences cover very large positions and counts, logical-to-text coercion and output length. Calc rejects the tested `1e20` arguments while OpenSheet can clamp a replace position or count to the input or return an empty repetition. Calc converts `TRUE` to `1`. OpenSheet uses `TRUE` as the shared text representation. The retained Calc results also exceed OpenSheet’s 32,767 UTF-16 code-unit ceiling. The Worker tests replace a whole emoji in one cell value and preserve an adjacent emoji in another. They also verify rejection of oversized repetition, undo, redo and reopen. Excel calculation remains unverified. [Text profile](formulas.md#text-and-boolean-function-profile) · [Microsoft REPLACE reference](https://support.microsoft.com/en-gb/excel/functions/replace-function) · [Microsoft REPT reference](https://support.microsoft.com/en-us/excel/functions/rept-function).

Run with the adapter built and the desired `soffice` on `PATH`.

```sh
node scripts/formula-reader.mjs --tag=text-replace-repeat \
  --output=benchmarks/NEW_REPLACE_REPEAT.json
```

## Rounding to multiples (2026-12-02)

LibreOffice 26.8.2.2 recalculated 22 `CEILING.MATH` and `FLOOR.MATH` cases and agreed on 20. Agreements include decimal exact multiples, negative significance, nonzero mode, zero significance and error propagation. Calc returns 0.3 for `CEILING.MATH(0.1+0.2,0.1)` and saves `FLOOR.MATH(2.9999999999999996)` as `FLOOR.MATH(3)`. OpenSheet preserves the shortest decimal of the evaluated operands and returns 0.4 and 2 respectively. Excel calculation remains unverified. [Reader report](../benchmarks/formula-reader-round-multiple-2026-12-02.json) · [Source XLSX](../benchmarks/formula-reader-round-multiple-2026-12-02.source.xlsx) · [Recalculated XLSX](../benchmarks/formula-reader-round-multiple-2026-12-02.recalculated.xlsx).

The XLSX round trip verifies the `_xlfn.` names before import and after export, with independent cached values invalidated before OpenSheet recalculates. The real Worker cases also check the effect of changing mode on positive and negative rows through undo, redo and reopen. [OOXML function names](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d1b6d44-6fc1-4ecd-8fef-0b27406cc2bf) · [XLSX tests](../tests/interop.test.ts) · [Worker tests](../tests/e2e/formula.spec.ts).

Run with the adapter built and the desired `soffice` on `PATH`.

```sh
node scripts/formula-reader.mjs --tag=round-multiple \
  --output=benchmarks/NEW_ROUND_MULTIPLE.json
```

## Volatile clock formulas (2026-12-02)

LibreOffice 26.8.2.2 recalculated four clock invariants in a 1900 workbook and agreed on all four. The cases check that TODAY is integral, that NOW falls within the current date, and that two NOW calls within one expression agree. A fixed-clock test in Chromium, Firefox and WebKit moves across UTC midnight without changing the workbook revision. It verifies transitive dependents, previously searched text and reopening. Fixed-clock unit tests check both date systems and XLSX formula preservation. The Calc comparison covers expressions evaluated at its own clock and has no absolute timestamp or Excel timezone parity result. [Report](../benchmarks/formula-reader-volatile-clock-2026-12-02.json) · [Source XLSX](../benchmarks/formula-reader-volatile-clock-2026-12-02.source.xlsx) · [Recalculated XLSX](../benchmarks/formula-reader-volatile-clock-2026-12-02.recalculated.xlsx).

```sh
pnpm build
TZ=UTC node scripts/formula-reader.mjs --tag=date-volatile \
  --output=benchmarks/NEW_VOLATILE_CLOCK.json
```

## Truncation, nearest multiples and parity (2026-12-02)

LibreOffice 26.8.2.2 agreed on 31 of 34 cases. Calc rounds opposite-sign MROUND operands to 6 and −6 in the two cases. OpenSheet returns `#NUM!`, following the documented Excel sign rule. Calc also rewrites the literal in `ODD(9007199254740992)` as `9.00719925474099E+015` and caches an even value. OpenSheet returns `#NUM!` because its numeric representation cannot hold the required odd result. Calc and OpenSheet round `MROUND(6.05,0.1)` and `MROUND(7.05,0.1)` to 6.1 and 7.1 respectively. Microsoft gives 6.0 and 7.1 for the same formulas. Direct Excel execution remains pending. [Microsoft MROUND](https://support.microsoft.com/en-us/excel/functions/mround-function).

The XLSX regression recalculates all four functions after invalidating imported caches and checks their exported names. Browser Worker tests edit inputs across zero and check recalculation, undo, redo and reopen. [Report](../benchmarks/formula-reader-trunc-parity-2026-12-02.json) · [Source XLSX](../benchmarks/formula-reader-trunc-parity-2026-12-02.source.xlsx) · [Recalculated XLSX](../benchmarks/formula-reader-trunc-parity-2026-12-02.recalculated.xlsx).

```sh
pnpm build
node scripts/formula-reader.mjs --tag=round-trunc-parity \
  --output=benchmarks/NEW_TRUNC_PARITY.json
```

## FIND and SEARCH (2026-12-02)

LibreOffice 26.8.2.2 recalculated 24 cases and agreed on 22. Agreements include literal matching, Unicode positions across supplementary characters, starts inside the source, wildcard and tilde matching, and errors for invalid starts and absent matches. For `FIND("","abc",3)`, Calc returns `#VALUE!` and OpenSheet returns the valid start position. For `SEARCH("~x","a~xb")`, Calc returns 3 and OpenSheet returns 2 because it treats tilde before a regular letter as literal. Excel calculation remains unverified. [Reader report](../benchmarks/formula-reader-find-search-2026-12-02.json) · [Source XLSX](../benchmarks/formula-reader-find-search-2026-12-02.source.xlsx) · [Recalculated XLSX](../benchmarks/formula-reader-find-search-2026-12-02.recalculated.xlsx).

Pure and Worker tests place two individually successful searches in one expression and verify that the shared work limit produces `#LIMIT!`. The Worker checks that editing to a shorter source restores results, while undo, redo and reopening preserve the expected outcome with zero cache. [Text profile](formulas.md#text-and-boolean-function-profile) · [Worker tests](../tests/e2e/formula.spec.ts).

Run with the adapter built and the desired `soffice` on `PATH`.

```sh
node scripts/formula-reader.mjs --tag=text-search \
  --output=benchmarks/NEW_FIND_SEARCH.json
```

## Logical values in text joins (2026-12-04)

LibreOffice 26.8.2.2 agreed with five of twelve hand-authored `CONCAT` and `TEXTJOIN` cases. In the seven differences, Calc joined logical values as `1` and `0`, while OpenSheet joined them as `TRUE` and `FALSE`. The difference appeared with literals, referenced cells and ranges, comparison results and a logical delimiter. With ordinary text and numeric controls, empty text and the tested referenced error, the two engines agreed. [Report and hashes](../benchmarks/formula-reader-text-join-2026-12-04.json), [source XLSX](../benchmarks/formula-reader-text-join-2026-12-04.source.xlsx), [Calc save](../benchmarks/formula-reader-text-join-2026-12-04.recalculated.xlsx).

XLSX conversion preserves both functions and reports possible logical-text conversion when a text operand or delimiter can be logical. This includes dynamic expressions whose type cannot be resolved from the formula alone. The `TEXTJOIN` ignore-empty argument controls selection and contributes no text. Microsoft documents the argument roles and size limit. The observed logical conversions come from the Calc run. [Microsoft CONCAT](https://support.microsoft.com/en-us/excel/functions/concat-function), [Microsoft TEXTJOIN](https://support.microsoft.com/en-gb/excel/functions/textjoin-function).

Reproduce after building the adapter with a fresh report path.

```sh
node scripts/formula-reader.mjs --tag=text-join-reader --soffice=/path/to/soffice \
  --output=benchmarks/NEW_TEXT_JOIN.json
```

## XLOOKUP in the stable reader corpus (2026-12-04)

The retained LibreOffice 26.8.2.2 corpus agrees with OpenSheet on 19 of its 23 `XLOOKUP` formulas. In the four differences, Calc selected a different duplicate in a descending binary search, treated a Boolean as numeric in two nearest searches, and took the supplied fallback when given a mixed, unsorted binary lookup vector. The OpenSheet outcomes are 21 for the duplicate probe, 0 and 2 for the two nearest probes, and `#VALUE!` for the mixed-vector probe. [Source workbook](../benchmarks/formula-reader-stable-2026-12-03-1900.source.xlsx), [Calc save](../benchmarks/formula-reader-stable-2026-12-03-1900.recalculated.xlsx), [exact results](../benchmarks/formula-reader-stable-2026-12-03-1900.json).

The XLSX adapter now reports possible lookup differences for `XLOOKUP` and preserves the formula. Tests verify all 23 results after expiring the imported caches and check the retained `_xlfn.XLOOKUP` token on export. The browser case starts with Calc's cached duplicate result of 40, recalculates to 21, and verifies that editing the selected result updates the formula through undo and reopen. Microsoft's reference specifies the sorted input requirement for binary modes. Excel execution remains unverified. [Microsoft XLOOKUP](https://support.microsoft.com/en-gb/excel/functions/xlookup-function), [conversion tests](../tests/interop.test.ts), [browser test](../tests/e2e/xlsx-lookup-interop.spec.ts).

## Explicit empty MATCH and VLOOKUP arguments (2026-12-13)

The parser now accepts an explicit empty final argument for MATCH and VLOOKUP. The existing lookup evaluator interprets it as 0 or FALSE. Omitting the entire argument keeps ascending approximate search. The same three cases for each function distinguish first duplicate, a missing exact key and a successful approximate match.

LibreOfficeDev 26.8.0.0.alpha0 recalculated all six expected results and retained each trailing comma in its XLSX save. The adapter tests verify the source and Calc save hashes, expire the formula caches, recalculate the results and check that export retains each original expression. Reproduce with `node scripts/formula-reader.mjs --tag=lookup-empty-legacy-mode --output=NEW.json` after a build with Calc available on `PATH`. Excel and stable Calc execution remain open for these cases. [Report](../benchmarks/opensheet-legacy-lookup-probe-2026-12-13.json), [source XLSX](../benchmarks/opensheet-legacy-lookup-probe-2026-12-13.source.xlsx), [Calc save](../benchmarks/opensheet-legacy-lookup-probe-2026-12-13.recalculated.xlsx), [Microsoft MATCH](https://support.microsoft.com/en-us/excel/functions/match-function), [Microsoft VLOOKUP](https://support.microsoft.com/en-us/excel/functions/vlookup-function).

## Trailing empty XLOOKUP arguments (2026-12-05)

LibreOfficeDev 26.8.0.0.alpha0 recalculated eight fixtures containing omitted lookup arguments. The control preserved all argument separators and agreed in seven cases. It returned `#VALUE!` for `XLOOKUP(2,G1:G5,H1:H5,,,)`, where OpenSheet returned the first matching value, 20. [Control report](../benchmarks/formula-reader-xlookup-omitted-2026-12-05.json), [source XLSX](../benchmarks/formula-reader-xlookup-omitted-2026-12-05.source.xlsx), [Calc save](../benchmarks/formula-reader-xlookup-omitted-2026-12-05.recalculated.xlsx).

Omitting the trailing empty slots in the exported formula gave eight exact agreements in the same reader. The adapter retains interior empty slots needed to reach explicit match or search modes. Chromium, Firefox and WebKit import the control, edit the lookup's result vector, check history and reopen, then inspect the downloaded formula bytes. Excel and stable Calc execution remain unverified for the new probes. [Export report](../benchmarks/formula-reader-xlookup-export-2026-12-05.json), [source XLSX](../benchmarks/formula-reader-xlookup-export-2026-12-05.source.xlsx), [Calc save](../benchmarks/formula-reader-xlookup-export-2026-12-05.recalculated.xlsx), [browser tests](../tests/e2e/xlsx-lookup-interop.spec.ts).

To reproduce the export run, build the adapter and run `node scripts/formula-reader.mjs --date-system=1900 --tag=lookup-omitted-options --output=NEW.json` with the desired `soffice` on `PATH`.

## Scalar type and error predicates (2026-12-05)

LibreOfficeDev 26.8.0.0.alpha0 recalculated 27 scalar predicate cases and agreed on 26. The matching cases cover blank cells, empty text, numeric text, logical text, ordinary errors and nested text searches. Calc rewrote `ISNUMBER(TRUE)` as `ISNUMBER(TRUE())` and returned true. OpenSheet returns false because logical and numeric scalars have distinct types. [Report](../benchmarks/formula-reader-predicates-2026-12-05.json), [source XLSX](../benchmarks/formula-reader-predicates-2026-12-05.source.xlsx), [Calc save](../benchmarks/formula-reader-predicates-2026-12-05.recalculated.xlsx).

Chromium, Firefox and WebKit verify the cases through Worker calculation and reopen. A separate test uses predicates in validation and conditional formatting, checks that numeric text is rejected by a numeric rule, and verifies an edit, undo and redo before reopening. XLSX tests expire the independently supplied caches and check the exported expressions. Excel execution, stable Calc, array operands and reference identity are outside the measured scope. [Browser cases](../tests/e2e/formula.spec.ts), [XLSX tests](../tests/interop.test.ts), [Microsoft IS functions](https://support.microsoft.com/en-us/excel/functions/is-functions).
