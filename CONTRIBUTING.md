# Contributing to OpenSheet

We welcome bug fixes, tests, documentation and independent plugins. Read the [API guide](docs/api.md) and [implementation status](docs/implementation-status.md) first. Numbered design documents describe long-term goals, not completed features.

## Development setup

Use Node.js 22+ and pnpm 10.22.0.

```sh
pnpm install --frozen-lockfile
pnpm dev
```

Open http://127.0.0.1:5173. The demo exposes its current public API as `window.opensheet`. Scenes restore their IndexedDB workbooks on refresh; Reset replaces a scene workbook. Download JSON for a portable copy. The Performance Lab uses a separate test database.

```sh
pnpm format
pnpm check
pnpm exec playwright install chromium firefox webkit
pnpm test:e2e
OPENSHEET_BASE_PATH=/opensheet/ pnpm build
pnpm test:pages
pnpm benchmark
pnpm benchmark:browser -- --compare
pnpm preview
```

`pnpm check` checks formatting, types, unit tests, package declarations, consumer imports, schemas and the production demo build. Run browser tests for UI or file integration changes. Run `pnpm build` before the browser benchmark; it measures fixed mixed-data scales in headless Chromium. Pass `--sizes=10000,100000,200000,1000000` to include the million-cell baseline. Use `pnpm benchmark:browser -- --write-baseline` only after reviewing a new baseline. Comparison is meaningful only on the same browser and machine. Benchmarks are diagnostics, not performance guarantees.

For a focused regression, run a specific unit test or browser spec while developing:

```sh
pnpm exec vitest run tests/grid-visible-index.test.ts
pnpm exec playwright test tests/e2e/keyboard-page.spec.ts
```

The browser command runs the configured Chromium, Firefox and WebKit projects. Replace the paths with the tests relevant to your change; run `pnpm check` and the applicable browser coverage before submitting.

## Project structure

- `packages/`: package implementations; public entry points are `src/index.ts`.
- `apps/playground/`: the demo gallery, editable workbooks and browser file processing.
- `examples/`: compile-checked headless and plugin examples.
- `tests/`: unit, property, interoperability and browser tests.
- `scripts/`: builds, schemas, notices, consumer checks and benchmarks.
- `docs/`: API guides, implementation limits and architecture decisions.

The main package is published as `opensheet`; scoped packages use `@opensheetjs/*`. The published 0.1.1 is a development preview; this workspace targets the unreleased 0.2.0-dev.0 candidate. Use workspace dependencies for local development. Do not introduce DOM, network or billing dependencies into the core.

## Making changes

Use a focused branch and include a minimal reproduction for bug fixes. New commands need validation, atomic failure, history and resource-budget coverage. Format changes need synthetic fixtures and round-trip tests. Never include private workbooks or secrets.

Propose public API, snapshot schema or command semantics changes with a design note explaining the problem, compatibility and migration. Modify source schemas, then regenerate with `pnpm build`; do not hand-edit generated schemas or `api-manifest.json`.

Explain any new dependency's necessity, size, license and maintenance. Record breaking 0.x changes in the changelog. Contributions are submitted under Apache-2.0; only contribute material you can license.

For a plugin or example, start with [examples/plugin.ts](examples/plugin.ts) and the [plugin SDK guide](packages/plugin-sdk/README.md). Use public entry points, declare capabilities and dependencies, clean up registered resources on removal, and describe any required host permissions. Plugins are trusted JavaScript, not a sandbox for untrusted code. Add focused lifecycle or behavior tests and keep examples synthetic; explain setup and any external service requirements in the pull request.

## Reproducing and triaging bugs

Start from an empty workbook or identify the exact demo scene. Include the OpenSheet version or commit, the environment, the smallest set of inputs and operations, and the expected and observed result. If the bug requires a saved workbook, create a synthetic example and include the edit, save and reopen steps. Use the **Bug report** form. See the [security policy](SECURITY.md) for private vulnerability reports.

For example, a keyboard navigation report can identify the page, selection, key sequence and resulting selection. [The focused browser spec](tests/e2e/keyboard-page.spec.ts) starts a fresh browser context, arranges frozen and hidden rows, presses Page Down, and checks the active range and viewport. Use the documented browser command to run it from the repository root. For a pure layout report, use the focused unit command above and assert the visible index directly.

In a regression test, assert the observable failure and run the focused command against the affected revision when possible. Then run the same command with the fix. Use a browser spec for focus, clipboard, real Worker or persistence behavior. For an interrupted write, check the saved revision and data after reopening as well as the immediate result.

When triaging, record the revision and environment tested, the outcome of the reproduction, and the impact on the affected workflow. Prioritize data loss and blocked supported workflows ahead of issues with a reliable workaround or cosmetic impact. If reproduction needs more information, name the missing step or artifact. Close with a concrete resolution, such as a verified fix, a linked duplicate, or the reason the behavior is outside the supported scope. An old report can still provide a valid reproduction.

For a first contribution, look for an open issue labeled `good first issue`. A suitable issue has a reproducible example or a clear documentation gap, a bounded change, and a check that a contributor can run locally. If none is open, look for a focused change in the [backlog](TODO.md) and discuss its scope before starting a larger change. Link the issue from the pull request so the reproduction and review stay connected.

## Pull requests

Describe the concrete problem, resulting behavior, validation and remaining limits. Avoid unrelated refactors. Keep sample data synthetic or explicitly redistributable. Follow the issue and PR templates.

## Documentation and branding

Project documentation and demo UI use English. Non-English input fixtures are intentional regression coverage. Keep capability claims aligned with the implementation. Brand assets live in `docs/assets`; the demo serves copies from its public assets directory.

## Pages deployment

The production site uses `/opensheet/` as its Vite base path. `pnpm build` generates `apps/playground/dist`. GitHub Actions validates the project and deploys that artifact from `main` to GitHub Pages; pull requests only run checks. Enable the repository's Pages source as GitHub Actions. No npm publishing workflow is configured.
