# Candidate packaging rehearsal

`0.2.0-dev.0` is an unreleased development candidate. These instructions create local archives for inspection and consumer testing; they do not publish packages or establish stable-release approval.

Build and verify the workspace first, then create one archive per package in an empty output directory:

```sh
pnpm check
mkdir -p artifacts/candidate
for package in adapter-sheetjs core formats formula opensheet plugin-sdk react renderer testing vue; do
  node scripts/pack-candidate.mjs "$package" "$PWD/artifacts/candidate/$package.tgz"
done
```

The script refuses to overwrite an existing archive. It copies each package to a temporary directory, resolves its `workspace:*` dependencies to the corresponding workspace package versions, then runs `pnpm pack` on that copy. It rejects unsupported workspace specifiers and leaves the source manifests unchanged. Build artifacts must already be current; the script does not build them. The output must still be reviewed before any publication decision.

Run `node scripts/release-pack-acceptance.mjs benchmarks/NEW_REPORT.json` to pack each built package twice, compare archive hashes, compare staged archives against direct `pnpm pack` file lists, file contents and parsed manifests, and install all ten archives into an isolated consumer. It requires `pnpm` and `tar` on the path. It checks required licenses, declarations, Worker and CSS files, imports all entry points without browser globals, exercises core/formula/adapter/format APIs and compiles a TypeScript consumer. The consumer uses `--prefer-offline`, may fetch third-party dependencies and retains a lockfile next to the report.

Direct repeated `pnpm pack` runs were observed to reorder workspace dependency keys in `opensheet`'s packed manifest, producing different archive hashes; the [first failed report](../benchmarks/release-pack-candidate-2026-11-12.json) is retained. Repeated staged rehearsals on the same host produced matching hashes for all packages and passed the checks ([first](../benchmarks/release-pack-staged-candidate-final-2026-11-12.json), [repeat](../benchmarks/release-pack-staged-candidate-repeat-2026-11-12.json), [after rebuilding](../benchmarks/release-pack-post-build-candidate-2026-11-12.json), [validated script](../benchmarks/release-pack-validated-candidate-2026-11-12.json)). Two intervening offline consumer attempts failed because the local pnpm store lacked `@types/react`; the successful runs used `--prefer-offline`. These repetitions do not establish cross-platform reproducibility, signatures, provenance attestation or registry publication. Browser integration and upgrade limitations remain documented in [verification](verification.md) and the [changelog](../CHANGELOG.md).

The [independent-directory build harness](../scripts/clean-build-acceptance.mjs) copies package source without `dist` or `node_modules` into two new temporary workspaces, installs from the frozen lockfile, builds all packages and creates staged archives. The [first local run](../benchmarks/clean-build-candidate-2026-11-12.json) and [final repeat](../benchmarks/clean-build-candidate-final-2026-11-12.json) recorded identical input hashes and all ten output hashes; the repeat also hashes the copied lockfile, root configuration, license and build scripts. Those output hashes matched the separately inspected workspace archives. Both builds used the same machine, Node/pnpm and package store, and the copied source came from a dirty worktree. This is not an independent toolchain, clean-commit or cross-platform build and does not replace signed provenance.

The earlier [attachment-fix archives](../artifacts/opensheet-0.2.0-dev.0-attachment-fix/manifest.json) predate the security dependency updates. The current [manifest](../artifacts/opensheet-0.2.0-dev.0-security-fix/manifest.json) and [checksums](../artifacts/opensheet-0.2.0-dev.0-security-fix/SHA256SUMS) accompany ten installable archives. Their hashes match the two [independent-directory builds](../benchmarks/clean-build-security-fix-2026-11-12.json) and the [inspected consumer archives](../benchmarks/release-pack-security-fix-2026-11-12.json). `scripts/create-candidate-artifacts.mjs` creates a new directory only, packs each package and requires each hash to match both build runs and the consumer report; it removes its newly created directory if verification fails. Verify the files again before use with `shasum -a 256 -c SHA256SUMS` from that directory. The manifest records evidence hashes, not signatures or release approval.

After the development-tool security update, two more [independent-directory builds](../benchmarks/clean-build-toolchain-fix-2026-11-12.json) and the [installed-consumer rehearsal](../benchmarks/release-pack-toolchain-fix-2026-11-12.json) produced the same ten archive hashes as the saved candidate. The candidate manifest predates the toolchain update; these later reports record the updated inputs and are not signed provenance.

After adding the SheetJS tarball integrity to the workspace lockfile, another pair of [independent-directory builds](../benchmarks/clean-build-sheetjs-integrity-2026-11-12.json) and [installed-consumer rehearsal](../benchmarks/release-pack-sheetjs-integrity-2026-11-12.json) produced the same ten candidate archive hashes. These builds share one host, toolchain and package store; they do not independently authenticate the downloaded SheetJS archive.

Subsequent playground recovery changes and the core zero-cache search change postdate those reports. The saved application and package hashes therefore do not describe the current tree. The `.tgz` archives are ignored by Git and remain local build artifacts; the committed manifests and checksums are historical evidence, not self-contained packages. Rebuild and recheck the final application, package archives and release evidence before treating this candidate as a release.

After the search change, a fresh [pack-and-consumer rehearsal](../benchmarks/release-pack-search-final-2026-11-12.json) packed and inspected all ten current packages twice and passed the isolated consumer checks. This is a local dirty-tree rehearsal, not a clean-commit or independent-toolchain build; it does not replace the older candidate archives or constitute publication.

Because these candidate package versions are not published to the registry, installing only `opensheet.tgz` cannot be assumed to resolve its internal dependencies. The [local candidate host](../examples/local-candidate/README.md) shows a pnpm override for each required local archive. Its [updated isolated production-host test](../benchmarks/local-candidate-host-security-fix-2026-11-12.json) verifies archive hashes and lockfile paths, a frozen-lockfile reinstall, editor creation, automated keyboard editing, disposal and reopen in Chromium, Firefox and WebKit under a subpath. It also holds a target's readiness pending, deletes it and verifies that the current workbook stays attached. The example does not establish npm/Yarn, strict CSP, SSR or native-keyboard compatibility.

## Package API comparison with 0.1.1 (2026-12-03)

The comparator uses the npm tarballs of all ten `0.1.1` packages and the staged archives of the `0.2.0-dev.0` candidate from `53bac81`. The SHA-512 hashes of the previous archives match npm registry metadata. The comparison found no removed top-level export names or export paths. There are 119 additions and 43 changed declarations across package entrypoints, including re-exported names counted per entrypoint. Vue's minimum peer range moved from `^3.3.0` to `^3.5.42`. The same ten candidate archives passed the isolated installed-package runtime and TypeScript consumer checks. [Archive and API report](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-03.json), [consumer report](../benchmarks/opensheet-api-release-consumer-2026-12-03.json), [consumer lock](../benchmarks/opensheet-api-release-consumer-2026-12-03.consumer-lock.yaml), [npm package history](https://www.npmjs.com/package/@opensheetjs/core?activeTab=versions).

The report includes changed exported declarations and visible class members, peer dependency ranges and declared asset paths. Large declarations use a length and hash. Changes are review signals, including differences in emitted declaration text that can be source-compatible. The comparator cannot establish assignability or behavior across all consumers, and it does not replace the installed-package or historical workbook tests.

Before upgrading, keep a verified independent backup in a format the previous application can read. Upgrade the host Vue version before installing the matching adapter. Start fresh scans after upgrade if the application persisted `CellCursor` objects from 0.1.1. Use `toNativeJSON()` or streaming native export when workbooks contain rules or names and retain the original backup for rollback. [API guide](api.md), [native format boundaries](adr/0001-native-format-versions.md), [changelog](../CHANGELOG.md).

Pack the candidate as above. Use `npm pack NAME@0.1.1 --ignore-scripts --pack-destination PREVIOUS_DIR` for each matching package, then name each archive with its folder name, such as `core.tgz`. Compare the SHA-512 digest with `npm view NAME@0.1.1 dist.integrity` before using it as the baseline. Generate the comparison, review the differences, then pass the reviewed report to subsequent runs.

```sh
node scripts/api-surface-diff.mjs PREVIOUS_DIR CANDIDATE_DIR NEW_REPORT.json
node scripts/api-surface-diff.mjs PREVIOUS_DIR CANDIDATE_DIR NEW_CHECK.json --expect=REVIEWED_REPORT.json
````

A repeat against the reference report passed. Changing the type of `CellCursor.metadataId` in a temporary candidate archive failed the check and retained the new report. Reusing an output path failed and preserved the original report. Archive integrity remains a separate verification step for candidate distribution.

## Reviewed API gate (2026-12-04)

The workspace CI job now compares the candidate archives from the installed-package rehearsal with the reviewed `0.1.1` baseline. The verifier fetches the ten exact published versions from npm with scripts disabled and checks each downloaded archive's SHA-512 against the reviewed report before reading declarations. CI retains the generated API comparison alongside the release consumer report and lockfile. [CI workflow](../.github/workflows/ci.yml).

The updated comparison records 130 added exported names and 43 changed declarations across package entrypoints, including re-exports. It found no removed top-level names or changed export paths. Updates since the previous review include range-scoped cell scans, worksheet tab order and visibility, the guarded schema-6 migration option, range format clearing, direct styles, formula reference spans and fit-to-content measurement helpers. Vue retains the reviewed minimum peer range increase. The gate compares these declaration and peer changes. Source assignability, runtime behavior and historical workbook semantics have separate checks. [Reviewed report](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-04.json).

The local release rehearsal produced the same comparison bytes as the reviewed report. A changed fitted-width declaration in a temporary candidate archive failed and left its observed diff available. A wrong published digest failed before declaration comparison. Reusing the reviewed report's output path failed and preserved its bytes. [Release consumer report](../benchmarks/release-pack-reviewed-api-2026-12-04.json), [consumer lock](../benchmarks/release-pack-reviewed-api-2026-12-04.consumer-lock.yaml).

On 2026-12-05 the reviewed declaration for `CanvasGrid.copyToClipboard` gained an optional `visibleTextOnly` flag. Existing calls keep the full selection and rich HTML when available. The comparator found the same published baseline archives and no other declaration changes from the December 4 review. [Visible-copy review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-05-visible-copy.json), [clipboard API](api.md#text-clipboard-safety).

The Find matching review records the optional `caseSensitive` and `wholeCell` flags on `Workbook.search` in the core package and the umbrella re-export. The ten published archive pins and all other declaration differences match the visible-copy review. [Find matching review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-05-find-matching.json), [search API](api.md#agent-reads-and-commands).

The print settings review keeps the same ten historical archive pins. It records 144 added names and 43 changed declarations against 0.1.1, including re-exports. The changes since the Find review consist of the print options, report and export, worksheet setting accessors, and declarations that expose the optional worksheet metadata. Export paths and peer ranges match the Find review. [Print settings review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-05-print-settings.json).

The print conditional styles review adds a `FileReader` method for bounded style reads and a protected `RangeReader` helper. These two declarations are also visible through the umbrella package. Existing signatures, export paths, peer ranges and historical archive pins match the print settings review. The installed consumer checks a formula-based fill in the standalone print output. [Print conditional styles review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-05-print-conditional-styles.json).

The named-range lookup review adds `Workbook.resolveNamedRange` and records the previously shipped `wholeCell` and `caseSensitive` options on the replacement methods and command schema. The core and umbrella entrypoints expose the same changes. The published archive pins, export paths and peer ranges match the print conditional styles review. [Named-range lookup review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-05-named-range-lookup.json).

The review at `420937c` records the optional range read signal, search visibility and formula-text options, and Paste Special transpose and skip-blanks options. It also records the formula package’s SWITCH export and evaluation metadata. The published baseline, package versions, export paths and peer ranges are unchanged from the named-range lookup review. [Earlier reviewed report](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-420937c.json).

The December 20 review records 155 added names and 43 changed declarations against 0.1.1, counting re-exports. Since the `420937c` review, the declarations add worksheet tab and view methods, four print schemas, the default print margin and SUMPRODUCT support. Worksheet metadata and command schemas include the new settings. The public declaration comparison also records an internal worksheet visibility helper and a change in the emitted ordering of the vertical-alignment union. The historical archive pins, export paths and peer ranges match the earlier review. [Worksheet view review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-20-worksheet-views.json).

The very-hidden worksheet review adds a visibility getter and extends the hide command to preserve the third state. The published archive pins, package versions, export paths and peer ranges match the worksheet view review. The installed consumer checks the two sheet methods and generated workbook schemas. The historical fixture verifies old-reader rejection and successful reexport after clearing the state. [Very hidden worksheet review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-20-very-hidden.json) · [Local rehearsal](../benchmarks/release-very-hidden-2026-12-20.json).

The screen heading review adds the two worksheet heading methods, their command and the native view field. Candidate exports and peer dependencies retain the existing paths and requirements. The historical gate verifies old-reader rejection for hidden headings and successful imports of fresh backups after restoring them. [Screen headings review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-20-screen-headings.json) · [Local rehearsal](../benchmarks/release-screen-headings-2026-12-20.json).

The worksheet zoom review adds the two worksheet zoom methods, an optional renderer session zoom and its getter, and the native zoom field and command. The installed consumer also verifies the applied zoom after XLSX reimport. [Worksheet zoom review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-20-sheet-zoom.json) · [Local rehearsal](../benchmarks/release-sheet-zoom-2026-12-20.json).

The visible replacement review adds optional `visibleOnly` to `Workbook.replaceText`, `Workbook.previewReplaceText` and the `core.cells.replace` command. Existing callers continue to include hidden cells unless they opt in. The editor inherits the Find setting when a query is present. Published archive pins, export paths and peer ranges match the worksheet zoom review. [Visible replacement review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-20-visible-replace.json).

The black-and-white print review adds an optional Boolean to print layout, worksheet metadata and the worksheet print command. The candidate still reads backups and commands that omit the flag. Published archive pins, export paths and peer ranges are unchanged. [Black-and-white print review](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-20-black-white-print.json).

The workbook replacement review adds optional `scope: "visibleWorksheets"` to `Workbook.replaceText`, `Workbook.previewReplaceText` and `core.cells.replace`. Commands that omit scope still target the supplied sheet and optional range. The new scope and a cell range are mutually exclusive. [Current reviewed report](../benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-20-workbook-replace.json).

Run the same gate after building from the repository root.

```sh
node scripts/release-pack-acceptance.mjs benchmarks/NEW_RELEASE.json \
  --api-review=benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-20-workbook-replace.json
```

To review intentional changes, pack the new candidate into a fresh archive directory. Record the comparison to a new file using the existing report's published digest pins.

```sh
node scripts/verify-reviewed-api.mjs REVIEWED_REPORT.json CANDIDATE_DIR NEW_REVIEW.json --record
```

Review the differences and update the migration notes before changing the CI reference. Keep verification mode enabled when applying the gate.

## Installed contract gate (2026-12-04)

The release rehearsal installs all ten archives in a temporary Node consumer. It regenerates the four workbook schemas and command schema from the installed `@opensheetjs/core` and its resolved Zod dependency, then compares each file byte-for-byte with the repository's generated copy. It checks the installed version, manifest schema inventory, JSON schema versions, 36 command names, 31 listed runtime exports and 19 listed `Workbook` methods. The installed TypeScript consumer checks the five listed sheet methods. The manifest now includes the schema-6 named-ranges document. [Release report](../benchmarks/release-pack-installed-contract-2026-12-04.json), [consumer lock](../benchmarks/release-pack-installed-contract-2026-12-04.consumer-lock.yaml).

The rehearsal also runs three negative controls against temporary contract copies. It rejects an omitted named-ranges schema, a declared method missing from the package and an altered command schema. CI runs the same rehearsal after the workspace build and retains the report and consumer lock. The gate covers the listed runtime names and generated JSON schemas. Review declaration changes and native binary upgrade behavior with the package API comparison and historical upgrade evidence. [CI workflow](../.github/workflows/ci.yml), [historical upgrade evidence](../benchmarks/historical-named-copy-head-abort-2026-12-03.json).

## Release rehearsal with print settings (2026-12-05)

Two fresh extractions of `a73b1e1` on one macOS ARM64 host produced the same ten archive hashes as the installed consumer. The older Find review failed against those archives. The updated review matches, and the installed consumer verifies five generated schemas, seven sheet methods, a print range and its scoped XLSX name. Chromium, Firefox and WebKit pass the old-reader checks and 27 installed-browser cases across React, Vue, esbuild, Vite and lazy XLSX. The relocated evidence bundle passes the npm dry run and read-only tag baseline check. All ten candidate versions were absent from the registry during rehearsal. [Evidence](../benchmarks/release-evidence-a73b1e1-2026-12-05.json), [reproduction](#bundled-release-evidence-2026-12-05).

## Installed lookup options (2026-12-13)

The Node consumer now checks six MATCH and VLOOKUP formulas using the installed core, formula and SheetJS adapter archives. The fixture covers the first duplicate and an exact miss with an explicit empty option, plus the last duplicate selected by approximate search when the option is absent. It checks the results before and after conversion through the SheetJS workbook model and compares each exported formula with its original expression. The release report records both result sets. [Installed consumer fixture](../scripts/release-pack-acceptance.mjs).

Two clean macOS arm64 builds of `03f8652` matched all ten installed archives. The current lookup checks, reviewed 0.1.1 API comparison, three historical upgrade and rollback cases, and 27 installed-browser cases passed. After relocation, the bundle passed all ten offline npm dry-runs and the read-only tag baseline check. All ten candidate versions were absent from the registry. The rehearsal rejected a copy whose esbuild report had an extra byte. The evidence is from one host. [Archive and report digests](../benchmarks/release-evidence-03f8652-2026-12-13.json), [reproduction](#bundled-release-evidence-2026-12-05).

## Installed worksheet view compatibility (2026-12-20)

The prior API review failed against the current candidate declarations. After reviewing the changes, the updated comparison matched the installed archives byte for byte. The isolated consumer imports all ten packages, regenerates five schemas with 41 commands and type-checks 15 worksheet methods, including the eight tab and view accessors.

Each historical browser case tests a tab color, hidden gridlines, formula display and hidden zeros separately. In Chromium, Firefox and WebKit, published 0.1.1 rejected both backup formats for each property. The target retained its IndexedDB records, revision, value and redo. After resetting the property, both freshly exported backups imported with the expected historical values. The same rehearsal passed the existing print, schema-6 upgrade and rollback checks and the installed React, Vue, esbuild, Vite and lazy XLSX browser matrix. [Local gate results](../benchmarks/release-worksheet-views-2026-12-20.json) · [Reproduction](#historical-workbook-gate-2026-12-04).

## Historical workbook gate (2026-12-04)

The workspace CI job runs the historical workbook rehearsal against the same candidate core and formula archives that passed the installed consumer. The old consumer installs the published `0.1.1` core and formula archives after verifying both SHA-512 digests against the reviewed API report. The release report binds the historical report by SHA-256, and the `release-consumer` artifact contains the browser results and both historical consumer lockfiles. [CI workflow](../.github/workflows/ci.yml).

Chromium, Firefox and WebKit exercise one historical workbook per engine. The checks cover values, cross-sheet formulas, formatting and history on upgrade, guarded copy to schema 6, transactional aborts, rejection of schema-6 JSON and OSB6 by the old reader, and rollback by reopening the retained source with undo and redo. Physical crashes and in-place downgrades remain outside this gate. [Fixture and assertions](../scripts/historical-upgrade-acceptance.mjs).

The worksheet metadata cases cover saved print settings and, independently, a tab color, hidden gridlines, formula display, hidden zero values, hidden row and column headings, a saved worksheet zoom and very hidden visibility. The candidate verifies each schema-3 JSON and OSB3 backup. Published 0.1.1 rejects each import with `INVALID_ARGUMENT` and preserves the target's IndexedDB records, revision, value and redo. Clearing the tested property in the candidate and exporting fresh backups lets 0.1.1 import the data again from both formats. Keep the original backup to retain the worksheet settings. [Native format policy](adr/0001-native-format-versions.md).

From the repository root, build the workspace and install the Playwright browsers before running the gate with a fresh report path.

```sh
pnpm build
pnpm exec playwright install chromium firefox webkit
node scripts/release-pack-acceptance.mjs benchmarks/NEW_RELEASE.json \
  --api-review=benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-20-workbook-replace.json \
  --historical-upgrade
```

## Browser consumer matrix (2026-12-04)

The workspace CI job installs the staged candidate archives through these consumer paths.

| Consumer | Scenarios |
| --- | --- |
| Node and TypeScript | Import all ten packages, exercise representative APIs and verify installed contracts. |
| Historical core | Restore and upgrade a workbook from 0.1.1 and reopen the retained source in the old reader. |
| React and Vue with Vite | Development, production and hydration for each framework in Chromium, Firefox and WebKit. |
| Plain Vite | Production build under a subpath with strict CSP, keyboard edits, reload, native JSON backup and restore, and recovery from a missing workbook ID in all three browsers. |
| esbuild | Editor with CSS and strict CSP, the headless example with an explicit Worker URL, and the installed workbook command contract in all three browsers. |
| esbuild lazy XLSX | Both the adapter and SheetJS remain outside the initial graph. The three browsers check request timing, strict CSP and two byte-level XLSX round trips with integer formulas, hidden row and column headings, frozen panes and saved zoom. |

Each browser fixture installs into a separate consumer and checks its input archive SHA-256 digests before installation. The release report records the fixture report digests after checking the archive inventories and the complete result matrix. CI retains the reports and lockfiles in the `release-consumer` artifact. The separate Node utility acceptance job step exercises native reads and frozen reinstall. [CI workflow](../.github/workflows/ci.yml), [Node utility scenarios](node-usage.md#verify-installed-packages).

Reproduce by adding `--browser-consumers` to the historical workbook gate command above. For the release notes and upgrade steps, use the [release documentation templates](api-compatibility.md#release-documentation-templates).

## Named-commit rehearsal (2026-12-02)

`clean-build-acceptance.mjs` accepts `--commit=REF`. It resolves the full commit SHA and extracts the committed package build inputs into two fresh directories. The archive excludes working-tree edits and untracked files. Both extractions reject tracked `dist` or `node_modules` entries before installing dependencies. Leaving out `--commit` retains the working-tree copy mode for development probes.

Two extractions of commit `51700562cdfe180131dba3843f1a25f09de29fd7` built byte-identical archives for all ten packages on macOS arm64 with Node 22.19.0 and pnpm 10.22.0. The archives matched the packs inspected and installed in the separate Node/TypeScript consumer. The candidate manifest records the full commit with the build report hash, and all ten archive checksums passed. [Clean build report](../benchmarks/clean-build-5170056-2026-12-02.json) · [Consumer report](../benchmarks/release-pack-5170056-2026-12-02.json) · [Candidate manifest](../artifacts/opensheet-0.2.0-dev.0-5170056/manifest.json) · [Checksums](../artifacts/opensheet-0.2.0-dev.0-5170056/SHA256SUMS).

The isolated production example used the matching archives, generated its lockfile and passed a frozen reinstall. Chromium, Firefox and WebKit passed its edit, replacement and reopen checks. A separate working-tree-mode run still passed and matched the named-commit archive hashes. Negative probes rejected a commit containing tracked build output, an unknown revision, a reused report path and a package hash mismatch. They also confirmed that the existing archive directory survives a repeated creation attempt. [Production host report](../benchmarks/local-candidate-host-5170056-2026-12-02.json).

Reproduce from the repository root with a checkout whose package bytes match the named commit and fresh report paths:

```sh
pnpm build
node scripts/clean-build-acceptance.mjs benchmarks/NEW_CLEAN.json --commit=REF
node scripts/release-pack-acceptance.mjs benchmarks/NEW_CONSUMER.json
node scripts/create-candidate-artifacts.mjs artifacts/NEW_CANDIDATE benchmarks/NEW_CLEAN.json benchmarks/NEW_CONSUMER.json
(cd artifacts/NEW_CANDIDATE && shasum -a 256 -c SHA256SUMS)
node scripts/local-candidate-host-acceptance.mjs benchmarks/NEW_HOST.json artifacts/NEW_CANDIDATE
```

The two macOS builds share the same host, toolchain and pnpm store. The archive manifest and checksums are retained as evidence, and the ignored `.tgz` files can be recreated with the commands above.

## Bundled release evidence (2026-12-05)

Use `--release-evidence` to carry the named build report, installed consumer report, reviewed API comparison, historical upgrade and rollback report, and four browser consumer reports with the candidate archives. Creation checks the gate results and checksums, includes the consumer lockfiles, and compares every archive against both clean builds and the installed consumer. The publication rehearsal rechecks the bundled reports, lockfiles and archive hashes from the candidate directory. The evidence can travel with that directory. Keep the repository checkout available for the named Git commit check.

```sh
pnpm build
node scripts/clean-build-acceptance.mjs benchmarks/NEW_CLEAN.json --commit=REF
node scripts/release-pack-acceptance.mjs benchmarks/NEW_CONSUMER.json \
  --api-review=benchmarks/api-surface-0.1.1-to-0.2.0-dev.0-2026-12-20-workbook-replace.json \
  --historical-upgrade --browser-consumers
node scripts/create-candidate-artifacts.mjs artifacts/NEW_CANDIDATE \
  benchmarks/NEW_CLEAN.json benchmarks/NEW_CONSUMER.json --release-evidence
node scripts/rehearse-candidate-publication.mjs artifacts/NEW_CANDIDATE \
  benchmarks/NEW_REHEARSAL.json --record-tags
```

On `685d4db`, the two macOS arm64 builds matched all ten installed archives. The relocated candidate retained 15 evidence files and passed all ten offline npm dry-runs and the read-only registry tag baseline check. Creation rejected an unnamed build, an omitted browser gate and an altered consumer lockfile. The rehearsal rejected an altered browser report and a second build that disagreed on an archive hash even after updating the manifest's report digest. [Evidence and archive hashes](../benchmarks/release-evidence-685d4db-2026-12-05.json).

Bundling and rehearsal verify the archives named inside each report. The API report must contain the SHA-512 integrity of each actual tarball. The historical report must match the candidate core and formula archives and the reviewed 0.1.1 baseline. Each browser report must match its required package inventory and show the expected browser coverage. A matching report file digest alone cannot establish that the report tested the tarballs in the bundle.

Signing, cross-platform comparison of this commit and release approval are separate release steps.

## Release rehearsal with scoped replacement (2026-12-20)

Two clean macOS arm64 builds of package source commit `0da9653` matched all ten installed archives. The TypeScript and generated schema checks, reviewed API comparison, 0.1.1 upgrade and rollback, and all 27 installed browser cases passed. The updated strict-CSP consumer checks `ADDRESS` and `CHOOSE` results, two visible replacements with the hidden row preserved, and a sparse viewport with all 1,024 positions loaded. Each browser performs two XLSX round trips and reopens the imported workbook. The consumer reads XLSX row metadata with SheetJS's `cellStyles` option, as the playground does. [Archive hashes and observed results](../benchmarks/release-evidence-0da9653-2026-12-20.json).

The relocated bundle retained 15 evidence files. All ten archives passed the offline npm dry run. Both read-only registry checks found all candidate versions absent and zero tag conflicts. Changing one byte in a temporary copy of the adapter archive triggered a SHA-256 mismatch before the test's npm command could run. The rehearsal covers one host. [Reproduction](#bundled-release-evidence-2026-12-05).

## Release rehearsal with worksheet views (2026-12-20)

Two fresh macOS arm64 builds from package source commit `7a77d07` matched all ten installed archives. The updated lazy XLSX browser fixture passed twice per engine under strict CSP, retaining the saved formulas, calculated integers, hidden headings and frozen panes through import and reopen. The installed API comparison, historical upgrades and all 27 installed browser consumer cases passed.

The relocated bundle kept 15 evidence files. All ten archives passed the offline npm dry run. A read-only registry baseline and the later tag recheck both found the candidate versions absent and no tag conflicts. A copy with one changed byte in the adapter archive was rejected at the checksum gate before any dry run. These results cover the named commit on one host. [Archive hashes and results](../benchmarks/release-evidence-7a77d07-2026-12-20.json) · [Reproduction](#bundled-release-evidence-2026-12-05).

## Cross-checking reports in relocated release bundles (2026-12-05)

Two clean macOS arm64 builds of `f247bf2` produced the same ten archives as the installed consumer. The relocated bundle passed the reviewed API comparison, historical checks in Chromium, Firefox and WebKit, and the 27 installed browser cases. All ten archives passed the offline npm dry run. The read-only tag baseline had no conflicts, and all ten candidate versions were absent from the public registry during rehearsal. [Archive and report digests](../benchmarks/release-evidence-f247bf2-2026-12-05.json).

In three temporary copies of the bundle, the API, historical upgrade and framework reports were each replaced with the corresponding passing report from `a73b1e1`. Matching dependent lockfiles moved with the reports, and the enclosing file digests were recalculated. The previous evidence reader accepted each copy. The current rehearsal rejects each at the archive comparison before npm runs. [Reproduction commands](#bundled-release-evidence-2026-12-05).

## Linux x64 comparison (2026-12-02)

On commit `5170056`, all ten archive hashes differed between macOS arm64 and Alpine Linux x64 under Docker emulation on the same Mac. Both environments built from the same 199 input files with Node 22.19.0 and pnpm 10.22.0. Comparing the actual archives to their recorded hashes located one differing byte per archive at offset 9. Each decompressed tar matched byte for byte. [Original comparison](../benchmarks/candidate-cross-platform-5170056-2026-12-02.json) · [Byte comparison](../benchmarks/candidate-gzip-diff-5170056-2026-12-02.json) · [Linux environment](../benchmarks/clean-build-5170056-linux-image-2026-12-02.json).

The staging packer now writes the gzip operating system field as `255`, leaving the compressed payload and trailer intact. It checks the gzip header before applying the change. The package acceptance script checks this field, compares the tar entries against direct pnpm packs and installs the staged archives. [Gzip format specification](https://www.rfc-editor.org/rfc/rfc1952.html#section-2.3.1).

On commit `dbcfdac`, two clean builds per environment matched all ten archive hashes. The regenerated archives passed their checksums and were installed by the isolated Node/TypeScript consumer and the production example. Chromium, Firefox and WebKit passed the example's edit, replacement and reopen checks. The Linux result covers an emulated Alpine x64 environment on the same physical Mac. Independent hardware, Windows, signed provenance and registry publication remain open. [Archive comparison](../benchmarks/candidate-cross-platform-dbcfdac-2026-12-02.json) · [Candidate manifest](../artifacts/opensheet-0.2.0-dev.0-dbcfdac/manifest.json) · [Consumer report](../benchmarks/release-pack-dbcfdac-2026-12-02.json) · [Production host report](../benchmarks/local-candidate-host-dbcfdac-2026-12-02.json).

Run the same named-commit gate in a Linux x64 checkout with Node 22.19.0 and pnpm 10.22.0. Use a clean dependency store for the Linux environment. The comparison takes the two clean-build reports and writes a new report with the source digest and per-package archive hashes.

```sh
node scripts/clean-build-acceptance.mjs benchmarks/NEW_LINUX_BUILD.json --commit=dbcfdac9ce7f90d4221ba428b66b56c46cfdf8f6
node scripts/compare-candidate-builds.mjs \
  benchmarks/clean-build-dbcfdac-macos-2026-12-02.json \
  benchmarks/NEW_LINUX_BUILD.json \
  benchmarks/NEW_COMPARISON.json
```

The comparison requires two passing repetitions per input, an identical full commit and toolchain, and distinct platform/architecture pairs. An archive or source mismatch writes the hashes to the report and exits unsuccessfully. An existing output path is preserved.

## npm publication rehearsal (2026-12-02)

Run from a checkout containing the candidate's named build commit. Pass the verified candidate directory and a new report path.

```sh
node scripts/rehearse-candidate-publication.mjs \
  artifacts/opensheet-0.2.0-dev.0-dbcfdac \
  benchmarks/NEW_PUBLICATION_REHEARSAL.json
```

The script checks the archive set against the named commit, validates the manifest and archive hashes, and derives dependency order from the packed manifests. It checks the staged tarballs with npm's offline, script-disabled dry-run under the `next` tag, then queries public metadata for each exact version. If your network requires a proxy, configure Node to honor it, as with `NODE_USE_ENV_PROXY=1` on the tested Node 22.19.0 setup.

npm 11.6.0 accepted all ten archives from `dbcfdac` and reported the expected SHA-512 integrity for each. The public registry returned HTTP 404 for all ten candidate versions at the time of the check. That observation covers publicly visible versions. Pending stages and publish access require authenticated maintainer checks. The rehearsal performs no registry writes. [Rehearsal report](../benchmarks/publication-rehearsal-dbcfdac-2026-12-02.json).

### Proposed authorization and verification

1. A maintainer records the approved source commit, candidate manifest SHA-256 and prerelease version. Retain the original archives and comparison, consumer and provenance evidence as release records.
2. Use a dedicated, manually dispatched workflow on a GitHub-hosted runner behind a protected release environment. Pin the checkout to the approved commit and compare rebuilt or transferred archive digests to the approved manifest. Give the build job `contents: read`. Give the stage job only `contents: read` and `id-token: write`. Configure npm's trusted publisher for the exact repository, workflow and environment with staging permission and leave direct publishing and dist-tag permissions disabled. Use a pinned npm CLI with staged publishing support (11.15.0 or newer) and Node 22.14.0 or newer. The dry-run above uses a separate, older npm CLI and exercises local archive handling only. [npm trusted publishing](https://docs.npmjs.com/trusted-publishers/) · [npm staged publishing](https://docs.npmjs.com/staged-publishing/).
3. Before staging, verify ownership of each package, inspect pending stages with an authenticated maintainer account, and record each package's existing `next` and `latest` tags with `--record-tags`. Stop on an unrelated stage or tag change. An initial stage for a new package can create a public placeholder, so it belongs in the authorized workflow.
4. Record each stage ID and check the staged archive against the approved digest. A maintainer approves with 2FA in dependency order. Verify each dependency is public and matches its expected integrity before approving its dependents. Use `next` for this prerelease and verify that every `latest` tag retains its recorded value.
5. Download the exact published versions, verify their SHA-256 against the approved archive set and compare the registry's `dist.integrity` to the recorded SHA-512. In an isolated consumer, install the exact versions and run `npm audit signatures`. Also inspect the provenance source and workflow for every version and match them to the approved repository and commit. Keep signature results with the consumer and release reports. [npm provenance verification](https://docs.npmjs.com/viewing-package-provenance/).

### Recovering from an interrupted or failed release

1. Stop approvals and tag changes. Preserve the approved manifest, candidate bytes, stage IDs, workflow logs and pre-release tag report. Re-run the rehearsal with `--verify-registry-signatures --check-tags=BASELINE.json` and query pending stages with an authenticated account. A timeout does not establish whether a write succeeded.
2. For an absent public version, inspect its pending stage. Resume the matching stage after verifying its bytes, or stage the original archive if the version is absent and there is no pending stage. Reject a mismatched pending stage after confirming ownership and recording its ID.
3. For a matching public version, verify the downloaded bytes and provenance and record the step as complete. Continue with outstanding dependencies before their dependents. A public version with conflicting or unverified integrity stops the release. Preserve the evidence and use a new version for corrected archives because a published name and version cannot be reused. [npm unpublish policy](https://docs.npmjs.com/policies/unpublish/).
4. If a broken prerelease reached `next`, an authorized maintainer restores the prior tag value or removes the new tag if it had no prior value. Check the remote tags immediately before the change and use `--check-restored-tags=BASELINE.json` afterward. A tag change leaves exact-version installs possible, so deprecate affected versions when needed and report the replacement version in the release notes. Verify that an isolated consumer can install the restored tags. [npm dist-tags](https://docs.npmjs.com/adding-dist-tags-to-packages/) · [npm deprecation](https://docs.npmjs.com/policies/unpublish/).

Local fault probes covered a matching partial release, a conflicting public digest, a registry outage, an altered archive and a reused report path. The OIDC staging workflow, human approval, signed registry artifacts and tag recovery still require an authorized registry exercise.

### Public registry archive verification (2026-12-05)

The read-only rehearsal marks a published version `present-matching` once the registry metadata matches the approved SHA-512 integrity and the downloaded archive matches the approved byte count and SHA-256. The report records the downloaded digest in `registryArchiveSha256` when it hashes a complete response. An archive that exceeds the approved size stops downloading. A short or altered archive is a conflict and produces a failing exit, even when its metadata still matches. Requests stay on the public registry and reject redirects. Unavailable or partial archive responses halt verification. [Verifier tests](../scripts/candidate-registry.test.mjs).

All ten public 0.1.1 archives matched the reviewed SHA-512 baseline and their independently downloaded SHA-256 values. The full dry run of candidate `dbcfdac` checked all ten local archives and found their `0.2.0-dev.0` versions publicly absent. A simulated response with an approved `dist.integrity` and a one-byte change to the core archive produced `present-conflicting` and exit code 1. [Published archive comparison](../benchmarks/registry-archive-verification-2026-12-05.json) · [Candidate rehearsal](../benchmarks/publication-rehearsal-registry-bytes-2026-12-05.json).

This rehearses the byte check for recovering a partial release. Signature and provenance checks still have their own approval criteria, and staged versions still require authenticated verification. [npm provenance verification](https://docs.npmjs.com/viewing-package-provenance/).

### Public registry signature verification (2026-12-05)

Append `--verify-registry-signatures` to the rehearsal command to verify published versions that pass the archive byte check. For each matching version, the script verifies a P-256 ECDSA signature over the exact package name, version and SHA-512 integrity using a currently valid key from npm's public HTTPS key endpoint. It records the verified key IDs and exits unsuccessfully if any matching package has no verifiable signature. Publicly absent versions have no signature result. Build provenance and the signing workflow require separate verification. [npm signature protocol](https://docs.npmjs.com/cli/v11/commands/npm-audit/#audit-signatures).

All ten reviewed `0.1.1` archives passed the byte and signature checks. A simulated core package with the approved bytes and a signature over a different message caused exit code 1 with `signatureFailure: true`. A separate exact-version installation checked `0.1.1` with npm 11.6.0. The installed tree contained 37 verified registry signatures and 21 verified attestations across its dependencies. Build provenance for individual OpenSheet archives remains to be verified. [Per-package signature evidence](../benchmarks/registry-signature-verification-2026-12-05.json).

Reproduce the npm audit using the frozen public consumer lock.

```sh
audit_dir=$(mktemp -d)
cp benchmarks/registry-signature-consumer-2026-12-05.package-lock.json "$audit_dir/package-lock.json"
jq '.packages[""] + {private: true}' "$audit_dir/package-lock.json" > "$audit_dir/package.json"
npm --prefix "$audit_dir" ci --ignore-scripts --no-audit --no-fund --registry=https://registry.npmjs.org/
npm --prefix "$audit_dir" audit signatures --registry=https://registry.npmjs.org/
```

### Public registry tag recovery (2026-12-05)

Run the rehearsal with `--record-tags` before staging to save `latest` and `next` for every package. A baseline is bound to the source commit, manifest and archive hashes. Recording fails if a candidate version is already public or appears in either tag. `null` records an absent tag.

Use `--check-tags=BASELINE.json` during publication or recovery. It expects `latest` to keep its recorded value. It expects `next` to point at the candidate version for each byte-matching published package and to keep its recorded value for each package whose candidate version is absent. Use `--check-restored-tags=BASELINE.json` after rollback to compare both tags with the baseline even if the candidate versions remain public. Both modes record the baseline digest and return exit code 1 on a mismatch. Each run observes public registry state, so continue to check immediately before any authorized change. [npm dist-tag semantics](https://docs.npmjs.com/cli/v11/commands/npm-dist-tag/).

The live rehearsal captured and rechecked tags for all ten `dbcfdac` packages while their candidate versions were publicly absent. A simulated partial release advanced `next` for one matching package. A simulated move of `latest` produced a conflict and exit code 1. The restored check passed after the mock removed the new `next` tag while leaving its version available. [Live baseline](../benchmarks/publication-tag-baseline-2026-12-05.json) · [Live reconciliation](../benchmarks/publication-tag-reconciliation-2026-12-05.json) · [Tests](../scripts/candidate-registry-tags.test.mjs).
