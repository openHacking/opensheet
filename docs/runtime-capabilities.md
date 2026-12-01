# Browser runtime capability evidence

The editable workbook's proposed desktop profile requires module Workers, IndexedDB, Web Locks and BroadcastChannel on a non-opaque origin. Playwright Chromium, Firefox and WebKit exercise this profile locally. Playwright WebKit is not native Safari; the versioned release profile and physical-device evidence are not yet approved. Node file/formula utilities are a separate profile described in [Node use](node-usage.md).

On 2026-11-21 the [fresh-server matrix](../benchmarks/runtime-matrix-csp-2026-11-21.json) passed 51 tests with no skips, unexpected failures or flaky results on one macOS arm64 host. The report records browser and Node versions, commit, selected source/test hashes before and after, command, Playwright results and stderr. The worktree contained unrelated staged changes; the tested source files listed in the report did not change during the run. It does not fingerprint every bundled dependency or the served assets and is not a performance or release-device result.

| Boundary | Evidence in the matrix | Scope and remaining gap |
| --- | --- | --- |
| Core work and persistence | [Order workflow](../tests/e2e/order-workload.spec.ts) exercises edits, calculations and native exports in all three engines. | One scripted workload, not all operations or hardware. |
| Opaque and same-origin frames | [Sandbox test](../tests/e2e/opaque-sandbox-capabilities.spec.ts) checks rejected opaque frames and a working trusted frame without changing the parent's data. | Not all sandbox policies or third-party storage configurations. |
| Cross-site frames | [Cross-site workbook test](../tests/e2e/cross-site-workbook.spec.ts) checks isolated scene references and independent reloads, or direct recovery when WebKit exposes the top-level reference to an isolated IndexedDB partition. | Loopback origins, one browser context and an iframe allowed to open a new tab. |
| Worker creation | [Injected denial](../tests/e2e/worker-startup-denial.spec.ts) and [actual CSP/missing asset](../tests/e2e/worker-csp-startup.spec.ts) test errors and reopening saved data. | CSP is tested on the local development server; other policies and browsers remain unverified. |
| IndexedDB | [Malformed main/Worker capability](../tests/e2e/malformed-indexeddb.spec.ts) checks actionable failure, pre-allocation rejection on the main thread, retry and saved values. | Injected faults are not a native private-mode or quota-exhaustion trial. |
| Web Locks | [Malformed/denied Worker lock](../tests/e2e/malformed-web-locks.spec.ts) checks failure and retry; [handover](../tests/e2e/lock-handover.spec.ts) checks contention, failed recovery and takeover. | Lock restrictions are injected; physical interruptions and every scheduling race are not covered. |
| BroadcastChannel | [Startup tests](../tests/e2e/broadcast-channel-startup.spec.ts) check injected denial, cleanup and reopen. | Actual restricted channel contexts remain untested. |

Run `node scripts/runtime-matrix.mjs NEW_REPORT.json` after installing the workspace and Playwright browser dependencies. The harness disables reuse of an existing development server, checks selected file hashes before and after, refuses to overwrite a report and retains Playwright output even on a test failure. If port 5173 is occupied, stop the other server or choose an isolated environment.

### Cross-site workspace storage

The fixture serves the host on `localhost` and the workbook on `127.0.0.1`. It enables third-party storage partitioning explicitly in Chromium and Firefox because Playwright configures browser defaults for automation. In a partitioned embed, a worksheet edit survives reloading the host while the original top-level workbook keeps its separate reference, revision and data. [Chromium storage partitioning](https://privacysandbox.google.com/cookies/storage-partitioning) · [Firefox state partitioning](https://developer.mozilla.org/en-US/docs/Web/Privacy/Guides/State_Partitioning)

The tested WebKit 26.6 build shared the scene's Local Storage reference across the two contexts while using a separate IndexedDB partition. The saved workbook could only be opened at the top level. A cross-origin recovery screen offers **Open workbook directly** and allows backup verification. Recovery can replace a saved reference only after that exact workbook has opened in the frame. The regression submits a valid backup to the embedded recovery and checks that it cannot replace the top-level reference, then verifies the backup and opens the unchanged workbook directly. Run `CI=1 pnpm exec playwright test tests/e2e/cross-site-workbook.spec.ts --workers=1` to repeat the trial. Native Safari, managed browser policies and sandbox configurations that restrict new tabs require their own verification. [WebKit tracking prevention](https://webkit.org/tracking-prevention/)

The GitHub Actions browser suite runs two shards per engine on separate runners. The `check` job requires all six shards and the workspace job, which builds the packages and runs the framework acceptance suite. Playwright discovery assigned all 3,111 cases to exactly one shard each. The previous combined job was cancelled at its 45-minute limit after scheduling 3,048 browser tests and before framework acceptance ran. [CI workflow](../.github/workflows/ci.yml), [timed-out run](https://github.com/openHacking/opensheet/actions/runs/46710329505).

The first sharded run reached framework acceptance. Vite printed its embedded host URL with ANSI styling inside the port number, so the acceptance script never started probing it. The script now strips terminal styling before matching the listener URL and requires a successful HTTP response. [First sharded run](https://github.com/openHacking/opensheet/actions/runs/46720462861), [acceptance script](../scripts/framework-acceptance.mjs).

The run at `df9f86a` passed all six browser shards, the workspace and framework checks, the dependency audit, and the aggregate `check` job. [Completed run](https://github.com/openHacking/opensheet/actions/runs/46721754395).

On Ubuntu 26.04, WebKit shard 1 spent 12 minutes and 12 seconds fetching 131 MB of system packages before starting its tests. Both WebKit shards now use the digest-pinned official Playwright 1.63.0 image, which includes browser binaries and their system libraries. Chromium and Firefox shards retain their host-based setup. Update the image alongside the Playwright lockfile version. [WebKit shard log](https://github.com/openHacking/opensheet/actions/runs/46721754395/job/142908748737), [Playwright Docker documentation](https://playwright.dev/docs/docker).

Both image-based WebKit shards passed at `17fdea4`. They entered the test step 33 and 41 seconds after their runners started, including the image pull and workspace setup. These measurements exclude runner queue time. [Shard 1](https://github.com/openHacking/opensheet/actions/runs/46727599390/job/142929783926), [shard 2](https://github.com/openHacking/opensheet/actions/runs/46727599390/job/142929783970).

On 2026-12-02, headless Playwright Chromium 153.0.8010.12 and Firefox 155.0 on macOS 26.5 arm64 reopened edited workbooks after a reload in real private windows. After closing the browser and relaunching its private window with the same profile directory, the page opened a fresh workbook. Exporting JSON before closing and importing the downloaded file recovered each edit. A regular window reopened its original workbook and value using that same profile directory. Download a backup before ending a private session. The Chromium harness configures the incognito tab's download destination through DevTools. Native Safari and other builds and devices still need separate evidence. [Private-window test](../tests/e2e/private-storage.spec.ts), [Chromium startup flag](https://chromium.googlesource.com/chromium/src/%2B/5a60c8bb002e4573dd0809f4a78d56b4c9720add/chrome/common/chrome_switches.cc), [Firefox command-line parameters](https://firefox-source-docs.mozilla.org/browser/CommandLineParameters.html).

Run `CI=1 pnpm exec playwright test tests/e2e/private-storage.spec.ts --project=chromium --project=firefox` to repeat the private-window trial with a fresh local server.

### Firefox site-data denial

The [site-data denial test](../tests/e2e/blocked-site-storage.spec.ts) saves two edits in a disposable Firefox profile and relaunches that profile with `network.cookie.cookieBehavior` set to `2` (`BEHAVIOR_REJECT`). It checks Firefox's native `SecurityError` for access to the saved scene reference, the recovery screen and a retry while the policy is still in force. The workspace must stay closed and start no workbook Worker. Relaunching the same profile with site data allowed must reopen the same workbook and revision, retain both edits, and preserve Undo, Redo and reload. [Firefox policy values](https://searchfox.org/firefox-main/source/netwerk/cookie/nsICookieService.idl#152-160) · [Firefox site-data settings](https://support.mozilla.org/en-US/kb/block-websites-storing-cookies-site-data-firefox)

On 2026-12-02, the case passed on Playwright 1.63.0's headless Firefox 155.0 on macOS 26.5 arm64. Run `CI=1 pnpm exec playwright test tests/e2e/blocked-site-storage.spec.ts --project=firefox --workers=1` to exercise the top-level playground URL on a fresh local server. The case covers Firefox's restriction on access to the saved scene reference. Other browser policies and embedded storage configurations require their own runs.

### Native Safari private-window trial

Safari 26.5 on macOS 26.5 (25F71) arm64 was tested manually against `852fd76` at `http://127.0.0.1:5417/#budget`. Start the fixture with `pnpm dev --port 5417 --strictPort` and create separate normal and private Safari windows at that URL. The following values were observed in the formula bar and the selected cell.

| Step | Observed result |
| --- | --- |
| Set A1 to `safari-regular-5417` in the normal window, then open the same URL in a private window. | The normal window showed Saved locally. The private window showed the original A1 value, `Item`. |
| Set private A1 to `safari-private-5417` and reload that window. | The private edit was present and marked Saved locally. |
| Close that window and open the URL in a new private window. Reload the normal window separately. | The new private A1 was `Item`. The normal A1 retained `safari-regular-5417`. |
| Import the Chromium trial's downloaded `private-workbook.opensheet.json` in a new Safari private window, then reload and select L40. | Safari reported Imported locally · Saved and L40 showed `private session` before and after reload. |

Safari prompted for download permission when Export JSON was selected. The prompt was cancelled, so the trial establishes only private storage behavior and recovery from the Chromium backup. [Apple's Safari Private Browsing guide](https://support.apple.com/en-gb/guide/safari/ibrw1069/mac).

The earlier [first](../benchmarks/runtime-matrix-2026-11-21.json) and [fresh-server](../benchmarks/runtime-matrix-fresh-2026-11-21.json) runs each passed 45 tests. Their `scope` text incorrectly says CSP was included: those commands did not include the CSP test. The first also allowed server reuse. They are retained as historical runs and must not be used as CSP evidence. An earlier harness attempt lost its test output after a wrong source-file path caused post-run fingerprinting to fail; a second attempt failed before testing because of a missing import. Neither attempt counts as a pass.

Feature presence and successful initialization do not guarantee future quota, persistence across eviction, continuous permissions or storage durability after hardware failure. Keep separately verified backups. QA-01 remains open for broader restricted contexts and the full agreed environment matrix.
