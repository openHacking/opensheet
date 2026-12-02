<p align="center"><picture><source media="(prefers-color-scheme: dark)" srcset="docs/assets/logo-dark.svg" /><img src="docs/assets/logo.svg" width="280" alt="OpenSheet" /></picture></p>
<p align="center"><strong>An open spreadsheet. A simple API.</strong></p>
<p align="center">Embed an editable spreadsheet in your app. Work with formulas, extend it with plugins, and turn cells into code.</p>
<p align="center">
<a href="https://github.com/openHacking/opensheet/actions/workflows/ci.yml"><img src="https://github.com/openHacking/opensheet/actions/workflows/ci.yml/badge.svg" alt="CI" /></a>
<a href="LICENSE"><img src="https://img.shields.io/badge/license-Apache--2.0-26a777" alt="Apache 2.0" /></a>
<img src="https://img.shields.io/badge/status-development_preview-64756e" alt="Development preview" />
</p>
<p align="center"><a href="https://openhacking.github.io/opensheet/">Live demos</a> · <a href="docs/api.md">API</a> · <a href="docs/plugins.md">Plugins</a> · <a href="CONTRIBUTING.md">Contributing</a></p>

[![OpenSheet Sales Dashboard with the SUM formula selected, revenue metrics, and a live chart](docs/assets/sales-dashboard.png)](https://openhacking.github.io/opensheet/#sales)

## Try it

Explore six interactive examples, powered by the same OpenSheet API:

| Demo                                                                | What to try                                                                |
| ------------------------------------------------------------------- | -------------------------------------------------------------------------- |
| [All Features](https://openhacking.github.io/opensheet/#features)   | Edit a multi-sheet workbook and try guided exercises for the editor, files, exports and plugins. |
| [Budget Simulator](https://openhacking.github.io/opensheet/#budget) | Change quantities and prices; watch totals and spending indicators update. |
| [Sales Dashboard](https://openhacking.github.io/opensheet/#sales)   | Edit monthly revenue; see live metrics and a revenue chart.                |
| [Project Planner](https://openhacking.github.io/opensheet/#planner) | Adjust task dates and progress; update a project timeline.                 |
| [Performance Lab](https://openhacking.github.io/opensheet/#performance) | Measure the largest editable populated workbook within a storage budget. |
| [Table to Code](https://openhacking.github.io/opensheet/#code)      | Edit cells and export LaTeX, Markdown, HTML, CSV or TSV.                   |

[![OpenSheet Table to Code showing worksheet cells beside their generated Markdown](docs/assets/table-to-code.png)](https://openhacking.github.io/opensheet/#code)

Files are processed in your browser. No account, uploads or telemetry. Edits are committed to IndexedDB; refreshing restores the local workbook. Download JSON for a portable backup. Charts and timelines are demo application components.

## Features

- **Embeddable editor** — a virtualized Canvas grid, DOM cell editor, keyboard navigation, selection, clipboard, frozen panes and zoom.
- **Workbook engine** — multiple sheets, typed values, asynchronous atomic transactions, persistent undo/redo, Worker computation and bounded caches.
- **Formulas and formatting** — arithmetic, relative/absolute and cross-sheet references, common functions, cell styles and merged ranges.
- **File interoperability** — SheetJS adapters, browser Worker imports, compatibility reports and XLSX export.
- **Cells to code** — LaTeX, Markdown, HTML, CSV and TSV generation, plus native binary files and canonical JSON.
- **Extensible by design** — a plugin SDK, React and Vue wrappers, testing helpers and JSON schemas.

## Usage

**This workspace is the unreleased 0.2.0-dev.0 development candidate.** The published 0.1.1 preview can be installed with `npm install opensheet`; it does not include all changes described by this working tree. Use `@opensheetjs/core` for workbooks without an editor. See [Contributing](CONTRIBUTING.md) for workspace setup and the [changelog](CHANGELOG.md) for upgrade boundaries.

```ts
import { createOpenSheet } from 'opensheet';
import 'opensheet/style.css';

// The container must exist and have an explicit height.
const app = createOpenSheet({ container: '#sheet' });
const book = await app.createWorkbook({ sheets: [{ name: 'Sales' }] });
const sheet = book.getSheetByName('Sales')!;

await sheet.range('A1:B3').setValues([
  ['Month', 'Revenue'],
  ['January', 1200],
  ['February', 1800],
]);
await sheet.range('B4').setFormulas([['SUM(B2:B3)']]);

// Release the instance when your component unmounts.
app.dispose();
```

For browser workbooks without a UI, import `createWorkbook` from `@opensheetjs/core`. Framework wrappers use `@opensheetjs/react` and `@opensheetjs/vue`. [Read the API guide](docs/api.md).

## Packages

| Package                                   | Purpose                                                          |
| ----------------------------------------- | ---------------------------------------------------------------- |
| `opensheet`                               | Browser facade, toolbar, formula bar, sheet tabs and plugin host |
| `@opensheetjs/core`                       | Workbook model, commands, transactions, history and schemas      |
| `@opensheetjs/formula`                    | Formula parsing, evaluation and reference transforms             |
| `@opensheetjs/renderer`                   | Canvas grid, DOM editor, input and viewport                      |
| `@opensheetjs/plugin-sdk`                 | Plugin contracts, capabilities, dependencies and cleanup         |
| `@opensheetjs/adapter-sheetjs`            | SheetJS conversion and compatibility reports                     |
| `@opensheetjs/formats`                    | Delimited parsing and table exports                              |
| `@opensheetjs/react` / `@opensheetjs/vue` | Framework lifecycle wrappers                                     |
| `@opensheetjs/testing`                    | Headless workbook and fixture helpers                           |

## Documentation

- [Roadmap](ROADMAP.md), [execution backlog](TODO.md) and [competitive research](docs/competitive-research.md)
- [Getting started](docs/getting-started.md), [API guide](docs/api.md), [Node and headless use](docs/node-usage.md), and [plugin guide](docs/plugins.md)
- [Implementation status and limitations](docs/implementation-status.md), [candidate bundle breakdown](docs/bundle-breakdown.md)
- [Architecture](docs/01-architecture.md) and [data model](docs/02-data-and-commands.md)
- [Verification](docs/verification.md), [changelog](CHANGELOG.md) and [Agent navigation](llms.txt)
- [Workbook schema](schemas/workbook.schema.json) and [command schema](schemas/commands.schema.json)
- [Project preview image for sharing](docs/assets/social-preview.png)

## Current limitations

OpenSheet does not promise lossless Excel compatibility. Complex styles, charts, macros, array formulas and other unsupported file features have explicit limits. Keep native JSON for supported OpenSheet data. Formula evaluation and number formatting cover a subset of Excel behavior. The project has not reached a stable v1 API or completed full performance and assistive-technology validation. Workbooks require browser Workers, IndexedDB, Web Locks and BroadcastChannel. Caches are bounded; explicit complete JSON exports and the SheetJS XLSX boundary can require more memory. See [implementation status](docs/implementation-status.md) and [performance protocol](docs/performance.md).

## Contributing

Bug reports, documentation improvements, tests and independent plugins are welcome. Start with the [contribution guide](CONTRIBUTING.md). Report vulnerabilities through the process in [Security](SECURITY.md), and follow the [Code of Conduct](CODE_OF_CONDUCT.md).

## License

[Apache-2.0](LICENSE). See [third-party notices](THIRD-PARTY-NOTICES.md) for dependency attribution.
