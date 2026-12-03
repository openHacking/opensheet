# Third-party notices

OpenSheet original code is licensed under Apache-2.0. Packages externalize their runtime dependencies; distributed applications must retain the licenses/notices of bundled dependencies.

| Dependency                                                                | Use                                                                               | Declared license                    |
| ------------------------------------------------------------------------- | --------------------------------------------------------------------------------- | ----------------------------------- |
| Immer 11.1.21                                                             | Immutable transactions and history patches                                        | MIT                                 |
| Zod 4.6.6                                                                 | Runtime schemas                                                                   | MIT                                 |
| SheetJS CE 0.20.3                                                         | Playground file parsing/writing; adapter itself has no SheetJS runtime dependency | Apache-2.0                          |
| React 19.2.0 / Vue 3.5.42                                                 | Optional framework adapters and development typechecking                          | MIT                                 |
| Lucide 1.52.0                                                             | Editor and playground icons                                                       | ISC / MIT for Feather-derived icons |
| TypeScript / Vite / Vitest / esbuild / Playwright / fast-check / Prettier | Development, builds and tests                                                     | See installed package LICENSE files |

The playground build checks its versioned notices against the emitted JavaScript module graph for the page and all Workers. The deployed `third-party-licenses.txt` carries the package license texts and any supplied notice files. Hosts that bundle the npm packages manage notices for the dependencies their own builds include. [Playground notices](apps/playground/public/third-party-licenses.txt), [bundle verification](docs/verification.md#playground-dependency-notices-2026-12-03).

The lockfile pins the SheetJS CE archive integrity. The SheetJS license text records Copyright (C) 2012-present SheetJS LLC. [Pinned SheetJS archive](https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz).

No competitor source code, graphics, private workbook data or logos were incorporated. The spreadsheet interface and table-generator workflow are independently implemented.
