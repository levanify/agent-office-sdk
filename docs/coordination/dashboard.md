# Integration dashboard

Snapshot 2026-12-20T18:04:48+08:00 · local main `7d884261` · **Customer distribution on hold**

The [ownership registry](owners.json) assigns one primary and named contributors to each ID. [Session contracts](README.md) define dependencies. Local session IDs, live test logs and credentials stay outside Git.

| Inventory | Specified | Unassessed | Missing | Partial | Implemented | Linked cases passed | All automated surfaces passed | Integration receipts | Native receipts | Performance receipts | Ready |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| roadmap | 406 | 333 | 0 | 73 | 0 | 0 | 0 | 0 | 1 | 0 | 0 |
| expanded | 1447 | 778 | 0 | 669 | 0 | 0 | 0 | 0 | 38 | 0 | 0 |

The 406 roadmap entries are included in expanded. The static audit found 94 implemented, 56 partial and 256 missing. Current verification counts exclude historical passes. A receipt records only its measured scope. No complete integration, native or production qualification is claimed.

The original 241 are tracked independently. The previous release run at `f340017f` passed 6,860 tests. It left 71 Office comparisons and 84 owner reviews open. Current release verification remains pending.

## Workstreams

| Worktree suffix | Branch | Head | Original / expanded | Current | Submitted | Integrated units |
| --- | --- | --- | ---: | --- | --- | --- |
| sheets | codex/sheets-calculation | 569f27bc | 55 / 702 | GAUSS, PHI, STANDARDIZE, NORMDIST, NORMINV, NORMSINV | 779427e9 | none |
| charts | codex/charts-decks | 22f6612c | 28 / 252 | TC02 | 83a850fa | BINDING-1, TC01, TC03, TC10, TC11, TC12, TC13, TC14 |
| addins | codex/office-addins | afb7d9a7 | 0 / 49 | XL04 | b1d1ed53 | EXCEL-ADOPTCHART, EXCEL-APPLYCHARTEDIT, EXCEL-BINDRANGE, EXCEL-DETACH, EXCEL-INSERTCHART, EXCEL-INSPECTSELECTION, EXCEL-LISTBINDINGS, EXCEL-PREVIEWPUBLISH, EXCEL-PUBLISH, EXCEL-RECONCILE, EXCEL-REFRESH, EXCEL-RELINK, EXCEL-REVERT, HOST-2204, HOST-2205, HOST-2206, HOST-2207, HOST-2208, HOST-2214, HOST-2215, HOST-2216, HOST-2217, HOST-2218, HOST-2219, HOST-2225, HOST-2226, HOST-2227, HOST-2228, HOST-2229, HOST-2230, HOST-2231, HOST-2232, HOST-2238, HOST-2239, HOST-2240, HOST-2241, HOST-2242, HOST-2243, POWERPOINT-INSPECT, POWERPOINT-REFRESH, POWERPOINT-REPAIR, POWERPOINT-SELECT, XL01, XL02, XL03, XL04, XL05, XL06, XL07 |
| documents | codex/documents-pdf | 9502d451 | 9 / 226 | DO-08 | 00966f66 | DO-01, DO-18 |
| boards | codex/boards-tables | 1e7fb195 | 0 / 144 | RT-23 | 2e1e9d57 | BO-01, BO-02, BO-06, BO-26, BO-43, RT-01, RT-41, RT-50, RT-51 |
| platform | codex/platform-agents | 8b52efa0 | 99 / 49 | WORK-K1 | 4905163b | ACTION-EDIT, ACTION-UNDO, CHAT-CHART, CHAT-CREATE, CHAT-EDIT, CHAT-INSPECT, SDK-FORMULAS, SDK-LOCAL-BATCH, SDK-LOCAL-EVENTS, WORK-K1, WORK-K2 |

Submitted revisions are branch-local. Integration requires review, preserved failure evidence and rerunning the cases on main. Each suffix denotes a sibling of agent-office-sdk. The main coordinator owns 50 original and 25 expanded entries.

### sheets

regression · 702 expanded IDs on hold. Next action — All twelve normal tests passed including the two previously incorrect modern formulas. Verify workbook and existing calculation regressions.

- Latest local test report — Gaussian error functions 8 red at 7b2f379bf8b774bf6614a1b4a0462314dca28a72 then 8 passed. 827 passed, lint and server types clean. 374 registrations.
- Dependencies — 38 early IDs still require integration replay due to .data.ts tables in the original red commit. 35 now link their precise unchanged calculator assertion directly. For GCD, LCM, MULTINOMIAL, unchanged client cases have raw Error refusals. The calculator case changed to check a 256-argument parse refusal instead of an impossible cell error. Replay packages/sheet/src/calculator/integer-aggregates.test.ts prior to product integration. No fabricated assertion or gate relaxation. · Six unchanged native red assertions at 6a28134775a96fac5db210cde2d0f8a40f46d425 reference native-counts.data.ts directly. Fixture digests included in tests. Factory fixturesOf spelling still needs main coordination.

### charts

implementation · 252 expanded IDs on hold. Next action — Use native percentage display, reset normalization and fix reports

- Latest local test report — 3 red then 3 green. 188 cases passed across 23 files including browser, SDK, HTTP and MCP. Branch lint and server types passed.
- Dependencies — No blocker reported

### addins

verification · 49 expanded IDs on hold. Next action — Verify typed package lint and regression after refresh history change

- Latest local test report — 1/1 scoped refresh on actual Vite pane and synthetic host
- Dependencies — Main: aggregate claims and run pnpm check · Main: queue isolated native Office Mac, Windows, web and large benchmarks · Platform: live lease and discovery over HTTP and MCP, no tenant access

### documents

verifying · 226 expanded IDs on hold. Next action — 4/4 proofread cases passed including DOCX XML / reopen, stale and unauthorized requests. Lint, types and regression checks next.

- Latest local test report — DO-07 four failed before, 4/4 passed after, 82/82 with regressions. Chrome DOCX menu 2, 4, 6 words. Lint and browser, server and engine types passed.
- Dependencies — Workspace PDF lockfile with main · fixturesOf currently recognizes only packages/checks/src imports. PDF tests import ./physical-page.cases.ts directly.

### boards

verifying · 144 expanded IDs on hold. Next action — Run both suites and strict types. Snapshot changes limited to connector order and outline validation. Main still owns catch corrections.

- Latest local test report — 6/6 unchanged diagram and outline cases passed together.
- Dependencies — Main to aggregate partial cases and verify workspace integration · Shared K2 providers, access and transport integration pending

### platform

Auditing delayed response handling in typed transport · 49 expanded IDs on hold. Next action — Check disposal and sign-in changes between response headers and error-body decoding. No access policy change.

- Latest local test report — Strict server types, all eleven changed TS files lint and git diff --check passed. PostgreSQL connection termination warning in first 42-case and 16-case runs with exit zero, no warning on 42-case rerun. Cause unverified. All sessions reaped.
- Dependencies — No blocker reported

## Shared resources

Run one focused worker per checkout through the shared local scheduler. It admits a second job only at normal memory pressure and low load. Queue full checks and native Office automation through main. Reap terminated commands, close owned temporary services when unused and preserve shared services.

The GitHub setup session owns its isolated public checkout and CI. No local integration result is a published release.
