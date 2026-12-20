# Integration dashboard

Snapshot 2026-12-20T20:45:43+08:00 · local main `e870ec78` · **Customer distribution on hold**

The [ownership registry](owners.json) assigns one primary and named contributors to each ID. [Session contracts](README.md) define dependencies. Local session IDs, live test logs and credentials stay outside Git.

| Inventory | Specified | Unassessed | Missing | Partial | Implemented | Linked cases passed | All automated surfaces passed | Integration receipts | Native receipts | Performance receipts | Ready |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| roadmap | 406 | 317 | 0 | 89 | 0 | 0 | 0 | 0 | 1 | 0 | 0 |
| expanded | 1449 | 704 | 0 | 745 | 0 | 0 | 0 | 0 | 44 | 0 | 0 |

The 406 roadmap entries are included in expanded. The static audit found 94 implemented, 56 partial and 256 missing. Current verification counts exclude historical passes. A receipt records only its measured scope. No complete integration, native or production qualification is claimed.

The original 241 are tracked independently. The previous release run at `f340017f` passed 6,860 tests. It left 71 Office comparisons and 84 owner reviews open. Current release verification remains pending.

## Workstreams

| Worktree suffix | Branch | Head | Original / expanded | Current | Submitted | Integrated units |
| --- | --- | --- | ---: | --- | --- | --- |
| sheets | codex/sheets-calculation | e1f62064 | 55 / 702 | Gamma and Poisson distributions | 6e3cbd52 | FN-ACOS, FN-ACOSH, FN-ACOT, FN-ACOTH, FN-ARABIC, FN-ASIN, FN-ASINH, FN-ATAN, FN-ATAN2, FN-ATANH, FN-CEILING_PRECISE, FN-COMBIN, FN-COMBINA, FN-COS, FN-COSH, FN-COT, FN-COTH, FN-CSC, FN-CSCH, FN-DEGREES, FN-DELTA, FN-ERF, FN-ERFC, FN-ERFC_PRECISE, FN-ERF_PRECISE, FN-EVEN, FN-FACT, FN-FACTDOUBLE, FN-FLOOR_PRECISE, FN-GCD, FN-GESTEP, FN-IMCOTH, FN-IMLOG, FN-IMTANH, FN-ISO_CEILING, FN-LCM, FN-MDETERM, FN-MULTINOMIAL, FN-MUNIT, FN-ODD, FN-PERMUT, FN-PERMUTATIONA, FN-RADIANS, FN-ROMAN, FN-ROUNDBANK, FN-SEC, FN-SECH, FN-SERIESSUM, FN-SIN, FN-SINH, FN-SQRTPI, FN-SUMX2MY2, FN-SUMX2PY2, FN-SUMXMY2, FN-TAN, FN-TANH, WORK-F1 |
| charts | codex/charts-decks | 925bbe03 | 28 / 252 | TC09 | df915fc7 | BINDING-1, TC01, TC03, TC10, TC11, TC12, TC13, TC14 |
| addins | codex/office-addins | a492fa15 | 0 / 49 | HOST-2218 | 16afc027 | EXCEL-ADOPTCHART, EXCEL-APPLYCHARTEDIT, EXCEL-BINDRANGE, EXCEL-DETACH, EXCEL-INSERTCHART, EXCEL-INSPECTSELECTION, EXCEL-LISTBINDINGS, EXCEL-PREVIEWPUBLISH, EXCEL-PUBLISH, EXCEL-RECONCILE, EXCEL-REFRESH, EXCEL-RELINK, EXCEL-REVERT, HOST-2204, HOST-2205, HOST-2206, HOST-2207, HOST-2208, HOST-2214, HOST-2215, HOST-2216, HOST-2217, HOST-2218, HOST-2219, HOST-2225, HOST-2226, HOST-2227, HOST-2228, HOST-2229, HOST-2230, HOST-2231, HOST-2232, HOST-2238, HOST-2239, HOST-2240, HOST-2241, HOST-2242, HOST-2243, POWERPOINT-INSPECT, POWERPOINT-REFRESH, POWERPOINT-REPAIR, POWERPOINT-SELECT, XL01, XL02, XL03, XL04, XL05, XL06, XL07 |
| documents | codex/documents-pdf | 9273e795 | 9 / 228 | DO-15 | 18e5eb14 | DO-01, DO-02, DO-03, DO-04, DO-05, DO-06, DO-07, DO-08, DO-18, DO-22, DO-48, DO-60, PD-01, PD-02, PD-03, PD-04, PD-05, PD-06 |
| boards | codex/boards-tables | 77a1f20a | 0 / 144 | BO-18 | 02cdca5d | BO-01, BO-02, BO-06, BO-26, BO-43, RT-01, RT-41, RT-50, RT-51 |
| platform | codex/platform-agents | c464edc2 | 99 / 49 | WORK-K1 / T22 | c17af8b9 | ACTION-EDIT, ACTION-UNDO, CHAT-CHART, CHAT-CREATE, CHAT-EDIT, CHAT-INSPECT, SDK-FORMULAS, SDK-LOCAL-BATCH, SDK-LOCAL-EVENTS, WORK-K1, WORK-K2 |

Submitted revisions are branch-local. Integration requires review, preserved failure evidence and rerunning the cases on main. Each suffix denotes a sibling of agent-office-sdk. The main coordinator owns 50 original and 25 expanded entries.

### sheets

implementing · 702 expanded IDs on hold. Next action — Eight red at e1f6206402905e5612184c7087af20dc034d481e. Implement lower series, upper continued fraction and large-shape behavior.

- Latest local test report — 7 failures at f482bf1bd4b4bdf83d02d4e9644b47b5a1708552 then 7 passed. Lint flagged an extra digit on a constant, same binary value retained. 858 focused tests passed twice, final lint and types clean. 413 registrations.
- Dependencies — Main independently replaying original 38 as specified in earlyReplay.

### charts

Four TC09 cases failed on absent percentage base reporting and missing panel field. Red 925bbe0343e024276325b97ec736c2684bec83eb · 252 expanded IDs on hold. Next action — Share area eligibility and optional target between panel and inspection, rerun exact two files.

- Latest local test report — H11 unchanged 80 chains and all 5 focused cases passed at 0b84aac2. 260 cases in 35 files, branch lint and strict server types clean.
- Dependencies — No blocker reported

### addins

lint · 49 expanded IDs on hold. Next action — Make asynchronous state checks explicit for typed lint

- Latest local test report — Strict types passed. Package lint identified nine boolean and asynchronous narrowing diagnostics.
- Dependencies — Main: refresh pnpm-lock.yaml for new @office/deck workspace:* devDependency in packages/office-addins, aggregate claims and run pnpm check · Main: queue isolated native Office Mac, Windows, web and large benchmarks · Platform: live lease and discovery over HTTP and MCP, no tenant access

### documents

verifying · 228 expanded IDs on hold. Next action — Grouped updates reused the first heading ID for a contents entry. Test collision-aware ID allocation and structural field boundaries on the original DOCX.

- Latest local test report — DO-10 2 failures plus clipboard whitespace failure before. Four passed after and 113/113 regressions. Types, lint and two Chrome DOM and DOCX round trips passed.
- Dependencies — No blocker reported

### boards

verifying · 144 expanded IDs on hold. Next action — Rerun after replacing numeric fallback with an explicit same-row tie in spatial sorting

- Latest local test report — Both strict projects passed. Oxlint strict-boolean-expressions reports one comparator in embedded.ts.
- Dependencies — Main to aggregate partial cases and verify workspace integration · Shared K2 providers, access and transport integration pending

### platform

MCP open lifecycle green 2/2. Waiting for changed-file lint, focused related checks and strict types. · 49 expanded IDs on hold. Next action — Attach browser evidence to WORK-K1. Retain c17af8b9 as last verified checkpoint until review.

- Latest local test report — Corrected red fixtures 5/5 green, fixed references and permission removal 3/3 green. 59/59 in 16 files including browser, HTTP, MCP, export, reopen, undo and compatibility. Server and browser strict types and lint green. git diff --check, source and case hashes and red file byte equality verified.
- Dependencies — No blocker reported

## Shared resources

Run one focused worker per checkout through the shared local scheduler. It admits a second job only at normal memory pressure and low load. Queue full checks and native Office automation through main. Reap terminated commands, close owned temporary services when unused and preserve shared services.

The GitHub setup session owns its isolated public checkout and CI. No local integration result is a published release.
