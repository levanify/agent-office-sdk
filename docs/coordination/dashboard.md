# Integration dashboard

Snapshot 2026-12-20T16:51:14+08:00 · local main `878e7073` · **Customer distribution on hold**

The [ownership registry](owners.json) assigns one primary and named contributors to each ID. [Session contracts](README.md) define dependencies. Local session IDs, live test logs and credentials stay outside Git.

| Inventory | Specified | Unassessed | Missing | Partial | Implemented | Linked cases passed | All automated surfaces passed | Integration receipts | Native receipts | Performance receipts | Ready |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| roadmap | 406 | 342 | 0 | 64 | 0 | 0 | 0 | 0 | 1 | 0 | 0 |
| expanded | 1438 | 846 | 0 | 592 | 0 | 0 | 0 | 0 | 38 | 0 | 0 |

The 406 roadmap entries are included in expanded. The static audit found 94 implemented, 56 partial and 256 missing. Current verification counts exclude historical passes. A receipt records only its measured scope. No complete integration, native or production qualification is claimed.

The original 241 are tracked independently. The previous release run at `f340017f` passed 6,860 tests. It left 71 Office comparisons and 84 owner reviews open. Current release verification remains pending.

## Workstreams

| Worktree suffix | Branch | Head | Original / expanded | Current | Submitted | Integrated units |
| --- | --- | --- | ---: | --- | --- | --- |
| sheets | codex/sheets-calculation | 75335cb3 | 55 / 702 | EVEN, ODD, CEILING.PRECISE, ISO.CEILING, FLOOR.PRECISE, RADIANS, DEGREES, SQRTPI | 2ca34d02 | none |
| charts | codex/charts-decks | 7964f7b8 | 28 / 252 | BINDING-1 | ddc7b5f1 | TC03 |
| addins | codex/office-addins | 7e8ca739 | 0 / 49 | XL02 | a0f536d6 | none |
| documents | codex/documents-pdf | fc1e1df3 | 9 / 226 | DO-48 | 73c7d8d8 | DO-01, DO-18 |
| boards | codex/boards-tables | 80808ccd | 0 / 135 | BO-01 | 92279948 | none |
| platform | codex/platform-agents | 8bd58e4b | 99 / 49 | CHAT-INSPECT / CHAT-EDIT | 6221e2fe | none |

Submitted revisions are branch-local. Integration requires review, preserved failure evidence and rerunning the cases on main. Each suffix denotes a sibling of agent-office-sdk. The main coordinator owns 50 original and 25 expanded entries.

### sheets

regression · 702 expanded IDs on hold. Next action — Run unfiltered cases, lint and server types sequentially through the scheduler

- Latest local test report — 13 expected failures at f132eab1895fe26d1564dad81f4180f35aa6649a then 13 passed
- Dependencies — No blocker reported

### charts

verifying · 252 expanded IDs on hold. Next action — Verify category ID refresh, rotation, invalid mappings and same-source replacement

- Latest local test report — Cross-host lint and server types passed
- Dependencies — No blocker reported

### addins

verification · 49 expanded IDs on hold. Next action — Scheduled tsc, tests and Oxlint

- Latest local test report — Shared structural preview 38 issues before, zero after
- Dependencies — Main: register office-addins layers and lockfile, aggregate claims and run pnpm check · Main: queue isolated native Office Mac, Windows, web and large benchmarks · Platform: live lease and discovery over HTTP and MCP, no tenant access

### documents

red · 226 expanded IDs on hold. Next action — Honor lock before refreshing placeholders

- Latest local test report — DO-60 1 failed before, 2 passed after, 66 with regressions, server types and lint passed
- Dependencies — No blocker reported

### boards

fixing · 135 expanded IDs on hold. Next action — Correct geometry and structural checks

- Latest local test report — Four assertion failures captured at 80808ccd
- Dependencies — Main to register board/table layers, lockfile and aggregate partial cases · Shared K2 providers, access and transport integration pending

### platform

first batch ready for integration, continuing · 49 expanded IDs on hold. Next action — Check existing-file address resolution, run final SDK and browser regressions

- Latest local test report — 28 regression cases passed, final rerun pending
- Dependencies — No blocker reported

## Shared resources

Run one focused worker per checkout through the shared local scheduler. It admits a second job only at normal memory pressure and low load. Queue full checks and native Office automation through main. Reap terminated commands, close owned temporary services when unused and preserve shared services.

The GitHub setup session owns its isolated public checkout and CI. No local integration result is a published release.
