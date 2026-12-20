# Integration dashboard

Snapshot 2026-12-20T20:31:47+08:00 · local main `b824843a` · **Customer distribution on hold**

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
| sheets | codex/sheets-calculation | f482bf1b | 55 / 702 | Gamma and its logarithm | 5962cada | FN-ACOS, FN-ACOSH, FN-ACOT, FN-ACOTH, FN-ARABIC, FN-ASIN, FN-ASINH, FN-ATAN, FN-ATAN2, FN-ATANH, FN-CEILING_PRECISE, FN-COMBIN, FN-COMBINA, FN-COS, FN-COSH, FN-COT, FN-COTH, FN-CSC, FN-CSCH, FN-DEGREES, FN-DELTA, FN-ERF, FN-ERFC, FN-ERFC_PRECISE, FN-ERF_PRECISE, FN-EVEN, FN-FACT, FN-FACTDOUBLE, FN-FLOOR_PRECISE, FN-GCD, FN-GESTEP, FN-IMCOTH, FN-IMLOG, FN-IMTANH, FN-ISO_CEILING, FN-LCM, FN-MDETERM, FN-MULTINOMIAL, FN-MUNIT, FN-ODD, FN-PERMUT, FN-PERMUTATIONA, FN-RADIANS, FN-ROMAN, FN-ROUNDBANK, FN-SEC, FN-SECH, FN-SERIESSUM, FN-SIN, FN-SINH, FN-SQRTPI, FN-SUMX2MY2, FN-SUMX2PY2, FN-SUMXMY2, FN-TAN, FN-TANH, WORK-F1 |
| charts | codex/charts-decks | 3b728439 | 28 / 252 | OFFICE-1 | efe56e42 | BINDING-1, TC01, TC03, TC10, TC11, TC12, TC13, TC14 |
| addins | codex/office-addins | 16afc027 | 0 / 49 | HOST-2218 | 16afc027 | EXCEL-ADOPTCHART, EXCEL-APPLYCHARTEDIT, EXCEL-BINDRANGE, EXCEL-DETACH, EXCEL-INSERTCHART, EXCEL-INSPECTSELECTION, EXCEL-LISTBINDINGS, EXCEL-PREVIEWPUBLISH, EXCEL-PUBLISH, EXCEL-RECONCILE, EXCEL-REFRESH, EXCEL-RELINK, EXCEL-REVERT, HOST-2204, HOST-2205, HOST-2206, HOST-2207, HOST-2208, HOST-2214, HOST-2215, HOST-2216, HOST-2217, HOST-2218, HOST-2219, HOST-2225, HOST-2226, HOST-2227, HOST-2228, HOST-2229, HOST-2230, HOST-2231, HOST-2232, HOST-2238, HOST-2239, HOST-2240, HOST-2241, HOST-2242, HOST-2243, POWERPOINT-INSPECT, POWERPOINT-REFRESH, POWERPOINT-REPAIR, POWERPOINT-SELECT, XL01, XL02, XL03, XL04, XL05, XL06, XL07 |
| documents | codex/documents-pdf | 3d910fbf | 9 / 226 | DO-10 | 90c39b2d | DO-01, DO-18 |
| boards | codex/boards-tables | 441e5d99 | 0 / 144 | RT-21 | 0676322e | BO-01, BO-02, BO-06, BO-26, BO-43, RT-01, RT-41, RT-50, RT-51 |
| platform | codex/platform-agents | 498cb749 | 99 / 49 | CHAT-INSPECT / CHAT-EDIT / CHAT-CREATE / CHAT-CHART / WORK-K1 | pending | ACTION-EDIT, ACTION-UNDO, CHAT-CHART, CHAT-CREATE, CHAT-EDIT, CHAT-INSPECT, SDK-FORMULAS, SDK-LOCAL-BATCH, SDK-LOCAL-EVENTS, WORK-K1, WORK-K2 |

Submitted revisions are branch-local. Integration requires review, preserved failure evidence and rerunning the cases on main. Each suffix denotes a sibling of agent-office-sdk. The main coordinator owns 50 original and 25 expanded entries.

### sheets

implementing · 702 expanded IDs on hold. Next action — 7 failures at f482bf1bd4b4bdf83d02d4e9644b47b5a1708552. Implement bounded log gamma and negative reflection.

- Latest local test report — 10 red at 4b44b00163adc85cce140b69b489c03c50b276f1 then 10 passed. 874 passed in 13 files, scoped lint and types clean. 410 registrations.
- Dependencies — Main independently replaying original 38 as specified in earlyReplay.

### charts

Merged 03df193d224d96c77b31644583d17e0b8fd4be77 to test generation 12 against unchanged H11 before any further product work · 252 expanded IDs on hold. Next action — Check H11 and five focused cases, then remove duplicate export work when redundant.

- Latest local test report — 5 failed then passed. 238/238 across 30 files. Static checks passed.
- Dependencies — No blocker reported

### addins

contract · 49 expanded IDs on hold. Next action — Verify connected binding event reconciliation and session disposal

- Latest local test report — 55/55 Vitest cases in 25 files, strict TypeScript and all package lint passed.
- Dependencies — Main: refresh pnpm-lock.yaml for new @office/deck workspace:* devDependency in packages/office-addins, aggregate claims and run pnpm check · Main: queue isolated native Office Mac, Windows, web and large benchmarks · Platform: live lease and discovery over HTTP and MCP, no tenant access

### documents

verifying · 226 expanded IDs on hold. Next action — Both Chrome copies match after two DOCX imports, including trailing breaks. Check strict types, lint and prior cases before publishing the DO-10 proof.

- Latest local test report — DO-09 2 failed before, 3 passed after and 109/109 regressions. All strict types, lint, DOCX, SVG and all four alignment anchors passed. Frozen offline install succeeded.
- Dependencies — No blocker reported

### boards

verifying · 144 expanded IDs on hold. Next action — Repeat focused types and regressions for 441e5d99, then refresh the nine original mappings and schedule evidence

- Latest local test report — Shared date schema fixed both findings. All 21 own rules and type-aware Oxlint passed.
- Dependencies — Main to aggregate partial cases and verify workspace integration · Shared K2 providers, access and transport integration pending

### platform

5/5 corrected interrupt tests passed unchanged. Chat and SDK product checkpoint 498cb749fe468bc99be712a905e689e0def9be1a. Rechecking lint, regression and types in sequence. · 49 expanded IDs on hold. Next action — Publish five local evidence records after verification. Check MCP host lifecycle separately.

- Latest local test report — 5/5 corrected fixtures and 3/3 fixed selection. Repeat integrated focused run and types pending.
- Dependencies — No blocker reported

## Shared resources

Run one focused worker per checkout through the shared local scheduler. It admits a second job only at normal memory pressure and low load. Queue full checks and native Office automation through main. Reap terminated commands, close owned temporary services when unused and preserve shared services.

The GitHub setup session owns its isolated public checkout and CI. No local integration result is a published release.
