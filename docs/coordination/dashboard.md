# Integration dashboard

Snapshot 2026-12-20T19:16:28+08:00 · local main `aa169d21` · **Customer distribution on hold**

The [ownership registry](owners.json) assigns one primary and named contributors to each ID. [Session contracts](README.md) define dependencies. Local session IDs, live test logs and credentials stay outside Git.

| Inventory | Specified | Unassessed | Missing | Partial | Implemented | Linked cases passed | All automated surfaces passed | Integration receipts | Native receipts | Performance receipts | Ready |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| roadmap | 406 | 333 | 0 | 73 | 0 | 0 | 0 | 0 | 1 | 0 | 0 |
| expanded | 1447 | 720 | 0 | 727 | 0 | 0 | 0 | 0 | 44 | 0 | 0 |

The 406 roadmap entries are included in expanded. The static audit found 94 implemented, 56 partial and 256 missing. Current verification counts exclude historical passes. A receipt records only its measured scope. No complete integration, native or production qualification is claimed.

The original 241 are tracked independently. The previous release run at `f340017f` passed 6,860 tests. It left 71 Office comparisons and 84 owner reviews open. Current release verification remains pending.

## Workstreams

| Worktree suffix | Branch | Head | Original / expanded | Current | Submitted | Integrated units |
| --- | --- | --- | ---: | --- | --- | --- |
| sheets | codex/sheets-calculation | 0e14c5c3 | 55 / 702 | Paired statistics and linear predictions | f1cad3fa | FN-ACOS, FN-ACOSH, FN-ACOT, FN-ACOTH, FN-ARABIC, FN-ASIN, FN-ASINH, FN-ATAN, FN-ATAN2, FN-ATANH, FN-CEILING_PRECISE, FN-COMBIN, FN-COMBINA, FN-COS, FN-COSH, FN-COT, FN-COTH, FN-CSC, FN-CSCH, FN-DEGREES, FN-DELTA, FN-ERF, FN-ERFC, FN-ERFC_PRECISE, FN-ERF_PRECISE, FN-EVEN, FN-FACT, FN-FACTDOUBLE, FN-FLOOR_PRECISE, FN-GCD, FN-GESTEP, FN-IMCOTH, FN-IMLOG, FN-IMTANH, FN-ISO_CEILING, FN-LCM, FN-MDETERM, FN-MULTINOMIAL, FN-MUNIT, FN-ODD, FN-PERMUT, FN-PERMUTATIONA, FN-RADIANS, FN-ROMAN, FN-ROUNDBANK, FN-SEC, FN-SECH, FN-SERIESSUM, FN-SIN, FN-SINH, FN-SQRTPI, FN-SUMX2MY2, FN-SUMX2PY2, FN-SUMXMY2, FN-TAN, FN-TANH, WORK-F1 |
| charts | codex/charts-decks | cef5ce70 | 28 / 252 | TC04 | efe56e42 | BINDING-1, TC01, TC03, TC10, TC11, TC12, TC13, TC14 |
| addins | codex/office-addins | b6b94885 | 0 / 49 | HOST-2228 | 43c19ae2 | EXCEL-ADOPTCHART, EXCEL-APPLYCHARTEDIT, EXCEL-BINDRANGE, EXCEL-DETACH, EXCEL-INSERTCHART, EXCEL-INSPECTSELECTION, EXCEL-LISTBINDINGS, EXCEL-PREVIEWPUBLISH, EXCEL-PUBLISH, EXCEL-RECONCILE, EXCEL-REFRESH, EXCEL-RELINK, EXCEL-REVERT, HOST-2204, HOST-2205, HOST-2206, HOST-2207, HOST-2208, HOST-2214, HOST-2215, HOST-2216, HOST-2217, HOST-2218, HOST-2219, HOST-2225, HOST-2226, HOST-2227, HOST-2228, HOST-2229, HOST-2230, HOST-2231, HOST-2232, HOST-2238, HOST-2239, HOST-2240, HOST-2241, HOST-2242, HOST-2243, POWERPOINT-INSPECT, POWERPOINT-REFRESH, POWERPOINT-REPAIR, POWERPOINT-SELECT, XL01, XL02, XL03, XL04, XL05, XL06, XL07 |
| documents | codex/documents-pdf | f28da6f9 | 9 / 226 | DO-09 | 44c00640 | DO-01, DO-18 |
| boards | codex/boards-tables | 3c9b244a | 0 / 144 | RT-20 | 1c2c2d30 | BO-01, BO-02, BO-06, BO-26, BO-43, RT-01, RT-41, RT-50, RT-51 |
| platform | codex/platform-agents | bf817aa3 | 99 / 49 | WORK-K1 / WORK-K2 | 3e4512b0 | ACTION-EDIT, ACTION-UNDO, CHAT-CHART, CHAT-CREATE, CHAT-EDIT, CHAT-INSPECT, SDK-FORMULAS, SDK-LOCAL-BATCH, SDK-LOCAL-EVENTS, WORK-K1, WORK-K2 |

Submitted revisions are branch-local. Integration requires review, preserved failure evidence and rerunning the cases on main. Each suffix denotes a sibling of agent-office-sdk. The main coordinator owns 50 original and 25 expanded entries.

### sheets

regression · 702 expanded IDs on hold. Next action — 15 paired statistics tests passed. Verify original function fixtures and adjacent paired, sample and rank tests plus scoped lint and strict server types.

- Latest local test report — 15 red at b10f7c407f046d9618634d36e2f1e5ad39388f19 then 15 passed. 865/866 exposed legacy PERCENTRANK regression. 2 failures at 998331c9761bc4c9d1f275fbf8fb4e3fc4dc58ce then 18/18, 15/15 and 866/866 passed. Scoped lint and types clean. 403 registrations.
- Dependencies — Main independently replaying original 38 as specified in earlyReplay.

### charts

implementation · 252 expanded IDs on hold. Next action — Apply validated line settings by bridge role and share the panel controls

- Latest local test report — 5 failed then passed. 238/238 across 30 files. Static checks passed.
- Dependencies — No blocker reported

### addins

verification · 49 expanded IDs on hold. Next action — Check prior stage interruptions and native visibility handling

- Latest local test report — Reopened the prior model after loss before and after reveal. Moved candidate preserved.
- Dependencies — Main: refresh pnpm-lock.yaml for new @office/deck workspace:* devDependency in packages/office-addins, aggregate claims and run pnpm check · Main: queue isolated native Office Mac, Windows, web and large benchmarks · Platform: live lease and discovery over HTTP and MCP, no tenant access

### documents

offline-install · 226 expanded IDs on hold. Next action — Main authorized uncommitted offline lock refresh. DO-09 exported DOCX and SVG matched all four horizontal alignments, 4/3/4 inherited bars.

- Latest local test report — DO-08 4 failed before, 4 passed after, 106 focused cases passed after merge. Serial types and focused lint clean after offline links.
- Dependencies — PDF lockfile entry with main, frozen install failed without it. Four unrelated merged package links restored offline.

### boards

verifying · 144 expanded IDs on hold. Next action — After current job, generate approved offline worktree lock, inspect workspace-only diff and install frozen offline. Leave lock unstaged.

- Latest local test report — 3/3 Kanban cases green, typed package lint passed.
- Dependencies — Main to aggregate partial cases and verify workspace integration · Shared K2 providers, access and transport integration pending

### platform

Verified merged K1/K2 checkpoint. Ready for main review. · 49 expanded IDs on hold. Next action — Main review and aggregation of WORK-K1 / WORK-K2. Coordinate local-only board and records provider boundaries before enabling server kinds.

- Latest local test report — Before merge 62/62 connection checks. K2 discovery 21/21, recovery 42/42 twice, rendering 38/38, related coverage 15/15, registration 16/16 then 3/3. Overlapping cases. Two zero-exit runs emitted PostgreSQL connection termination warnings, no warning after merge.
- Dependencies — No blocker reported

## Shared resources

Run one focused worker per checkout through the shared local scheduler. It admits a second job only at normal memory pressure and low load. Queue full checks and native Office automation through main. Reap terminated commands, close owned temporary services when unused and preserve shared services.

The GitHub setup session owns its isolated public checkout and CI. No local integration result is a published release.
