# Integration dashboard

Snapshot 2026-12-21T00:56:36+08:00 · integration candidate `f5439304` · **Customer distribution on hold**

The [ownership registry](owners.json) assigns one primary and named contributors to each ID. [Session contracts](README.md) define dependencies. Local session IDs, live test logs and credentials stay outside Git.

| Inventory | Specified | Unassessed | Missing | Partial | Implemented | Linked cases passed | All automated surfaces passed | Integration receipts | Native receipts | Performance receipts | Ready |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| roadmap | 406 | 196 | 0 | 210 | 0 | 0 | 0 | 0 | 1 | 0 | 0 |
| expanded | 1492 | 453 | 0 | 1039 | 0 | 0 | 0 | 0 | 44 | 0 | 0 |

The 406 roadmap entries are included in expanded. The static audit found 94 implemented, 56 partial and 256 missing. Current verification counts exclude historical passes. A receipt records only its measured scope. No complete integration, native or production qualification is claimed.

The original 241 are tracked independently. The previous release run at `f340017f` passed 6,860 tests. It left 71 Office comparisons and 84 owner reviews open. Current release verification remains pending.

## Workstreams

| Worktree suffix | Branch | Head | Original / expanded | Current | Submitted | Integrated units |
| --- | --- | --- | ---: | --- | --- | --- |
| sheets | codex/sheets-calculation | 853edfd8 | 55 / 702 | Sheets integration handoff | 853edfd8 | FN-ACOS, FN-ACOSH, FN-ACOT, FN-ACOTH, FN-AGGREGATE, FN-ARABIC, FN-ARRAYTOTEXT, FN-ASIN, FN-ASINH, FN-ATAN, FN-ATAN2, FN-ATANH, FN-AVEDEV, FN-AVERAGE_WEIGHTED, FN-BETADIST, FN-BETAINV, FN-BETA_DIST, FN-BETA_INV, FN-BINOMDIST, FN-BINOM_DIST, FN-BINOM_DIST_RANGE, FN-BINOM_INV, FN-CEILING_PRECISE, FN-CHIDIST, FN-CHIINV, FN-CHISQ_DIST, FN-CHISQ_DIST_RT, FN-CHISQ_INV, FN-CHISQ_INV_RT, FN-CHISQ_TEST, FN-CHITEST, FN-COMBIN, FN-COMBINA, FN-CONFIDENCE, FN-CONFIDENCE_NORM, FN-CONFIDENCE_T, FN-CORREL, FN-COS, FN-COSH, FN-COT, FN-COTH, FN-COVAR, FN-COVARIANCE_P, FN-COVARIANCE_S, FN-CRITBINOM, FN-CSC, FN-CSCH, FN-DAVERAGE, FN-DCOUNT, FN-DCOUNTA, FN-DEGREES, FN-DELTA, FN-DEVSQ, FN-DGET, FN-DMAX, FN-DMIN, FN-DPRODUCT, FN-DSTDEV, FN-DSTDEVP, FN-DSUM, FN-DVAR, FN-DVARP, FN-ERF, FN-ERFC, FN-ERFC_PRECISE, FN-ERF_PRECISE, FN-EVEN, FN-EXPONDIST, FN-EXPON_DIST, FN-FACT, FN-FACTDOUBLE, FN-FDIST, FN-FINV, FN-FISHER, FN-FISHERINV, FN-FLOOR_PRECISE, FN-FORECAST, FN-FORECAST_LINEAR, FN-FREQUENCY, FN-FTEST, FN-F_DIST, FN-F_DIST_RT, FN-F_INV, FN-F_INV_RT, FN-F_TEST, FN-GAMMA, FN-GAMMADIST, FN-GAMMAINV, FN-GAMMALN, FN-GAMMALN_PRECISE, FN-GAMMA_DIST, FN-GAMMA_INV, FN-GAUSS, FN-GCD, FN-GESTEP, FN-HYPGEOMDIST, FN-HYPGEOM_DIST, FN-IMCOTH, FN-IMLOG, FN-IMTANH, FN-INTERCEPT, FN-ISBETWEEN, FN-ISO_CEILING, FN-KURT, FN-LCM, FN-LOGINV, FN-LOGNORMDIST, FN-LOGNORM_DIST, FN-LOGNORM_INV, FN-MARGINOFERROR, FN-MDETERM, FN-MEDIAN, FN-MODE_MULT, FN-MODE_SNGL, FN-MULTINOMIAL, FN-MUNIT, FN-NEGBINOMDIST, FN-NEGBINOM_DIST, FN-NORMDIST, FN-NORMINV, FN-NORMSINV, FN-NORM_DIST, FN-NORM_INV, FN-ODD, FN-PEARSON, FN-PERCENTILE, FN-PERCENTILE_EXC, FN-PERCENTILE_INC, FN-PERCENTRANK, FN-PERCENTRANK_EXC, FN-PERCENTRANK_INC, FN-PERMUT, FN-PERMUTATIONA, FN-PHI, FN-POISSON, FN-POISSON_DIST, FN-PROB, FN-QUARTILE, FN-QUARTILE_EXC, FN-QUARTILE_INC, FN-RADIANS, FN-RANK_AVG, FN-ROMAN, FN-ROUNDBANK, FN-RSQ, FN-SEC, FN-SECH, FN-SERIESSUM, FN-SHEET, FN-SHEETS, FN-SIN, FN-SINH, FN-SKEW, FN-SKEW_P, FN-SLOPE, FN-SQRTPI, FN-STANDARDIZE, FN-STDEV, FN-STDEVA, FN-STDEVP, FN-STDEVPA, FN-STDEV_P, FN-STDEV_S, FN-STEYX, FN-SUMX2MY2, FN-SUMX2PY2, FN-SUMXMY2, FN-TAN, FN-TANH, FN-TDIST, FN-TINV, FN-TRIMMEAN, FN-TTEST, FN-T_DIST, FN-T_DIST_2T, FN-T_DIST_RT, FN-T_INV, FN-T_INV_2T, FN-T_TEST, FN-VALUETOTEXT, FN-VAR, FN-VARA, FN-VARP, FN-VARPA, FN-VAR_P, FN-VAR_S, FN-WEIBULL, FN-WEIBULL_DIST, FN-ZTEST, FN-Z_TEST, WORK-F1 |
| charts | codex/charts-decks | 1222a8b6 | 28 / 252 | TC15 | 1222a8b6 | BINDING-1, OFFICE-1, TC01, TC02, TC03, TC04, TC05, TC06, TC07, TC08, TC09, TC10, TC11, TC12, TC13, TC14, TC15 |
| addins | codex/office-addins | a925ad8e | 0 / 49 | XL07 | a925ad8e | EXCEL-ADOPTCHART, EXCEL-APPLYCHARTEDIT, EXCEL-BINDRANGE, EXCEL-DETACH, EXCEL-INSERTCHART, EXCEL-INSPECTSELECTION, EXCEL-LISTBINDINGS, EXCEL-PREVIEWPUBLISH, EXCEL-PUBLISH, EXCEL-RECONCILE, EXCEL-REFRESH, EXCEL-RELINK, EXCEL-REVERT, HOST-2204, HOST-2205, HOST-2206, HOST-2207, HOST-2208, HOST-2214, HOST-2215, HOST-2216, HOST-2217, HOST-2218, HOST-2219, HOST-2225, HOST-2226, HOST-2227, HOST-2228, HOST-2229, HOST-2230, HOST-2231, HOST-2232, HOST-2238, HOST-2239, HOST-2240, HOST-2241, HOST-2242, HOST-2243, POWERPOINT-INSPECT, POWERPOINT-REFRESH, POWERPOINT-REPAIR, POWERPOINT-SELECT, XL01, XL02, XL03, XL04, XL05, XL06, XL07 |
| documents | codex/documents-pdf | 2c4e2fff | 9 / 228 | PD-14/PD-15 | 2c4e2fff | DO-01, DO-02, DO-03, DO-04, DO-05, DO-06, DO-07, DO-08, DO-09, DO-10, DO-11, DO-12, DO-13, DO-14, DO-15, DO-16, DO-17, DO-18, DO-19, DO-20, DO-21, DO-22, DO-23, DO-24, DO-48, DO-60, PD-01, PD-02, PD-03, PD-04, PD-05, PD-06, PD-07, PD-08, PD-09, PD-10, PD-11, PD-12, PD-12-EXT, PD-13, PD-14, PD-15 |
| boards | codex/boards-tables | 99ae6200 | 0 / 187 | BO-45,BO-46,BO-48 | 99ae6200 | BO-01, BO-02, BO-03, BO-04, BO-05, BO-06, BO-07, BO-07-EXT, BO-08, BO-09, BO-10, BO-11, BO-12, BO-13, BO-14, BO-15, BO-16, BO-17, BO-18, BO-19, BO-19-EXT, BO-20, BO-21, BO-22, BO-23, BO-24, BO-25, BO-26, BO-27, BO-28, BO-29, BO-31, BO-32, BO-34, BO-35, BO-38, BO-39, BO-40, BO-40-EXT, BO-41, BO-43, BO-44, BO-45, BO-46, BO-47, BO-48, BO-51, RT-01, RT-02, RT-03, RT-04, RT-05, RT-06, RT-07, RT-08, RT-09, RT-10, RT-11, RT-12, RT-13, RT-14, RT-15, RT-15-EXT, RT-16, RT-16-EXT, RT-17, RT-17-EXT, RT-18, RT-19, RT-20, RT-21, RT-22, RT-23, RT-24, RT-25, RT-26, RT-27, RT-28, RT-28-EXT, RT-29, RT-29-EXT, RT-30, RT-30-EXT, RT-31, RT-32, RT-33, RT-34, RT-35, RT-36, RT-37, RT-38, RT-38-EXT, RT-39, RT-39-EXT, RT-40, RT-41, RT-42, RT-43, RT-44, RT-45, RT-46, RT-47, RT-48, RT-49, RT-50, RT-51, RT-52, RT-53, RT-54, RT-55, RT-56, RT-57, RT-58, RT-59, RT-60, RT-61, RT-62, RT-63 |
| platform | codex/platform-agents | d2b08b73 | 99 / 49 | CHAT-CREATE / CHAT-CHART / CHAT-INSPECT / CHAT-EDIT / WORK-K1 / ACTION-UNDO | d2b08b73 | ACTION-EDIT, ACTION-UNDO, CHAT-CHART, CHAT-CREATE, CHAT-EDIT, CHAT-INSPECT, SDK-FORMULAS, SDK-LOCAL-BATCH, SDK-LOCAL-EVENTS, WORK-K1, WORK-K2 |

Submitted revisions are branch-local. Integration requires review, preserved failure evidence and rerunning the cases on main. Each suffix denotes a sibling of agent-office-sdk. An integrated unit can still have open requirements. The cycle restarts only actionable workstreams after verification.

### sheets

ready for integration · 702 expanded IDs on hold. Next action — Hold this clean branch. Main integrates the verified revision, reconciles N22 references, aggregates evidence and runs shared gates before coordinating the next batch.

- Latest local test report — 191/191 Sheets records have an unchanged red file at a recorded revision. All specification, test, direct fixture and source digests verified. No mismatches. Integration inventory at .local/evidence/integration-inventory.json.
- Dependencies — No local integration blocker. Release gates remain with Main, including native N22 differences and the 54 of 1200 financial reference conflicts. See incompatibleReferences, queue and requiredSharedChanges.

### charts

contract · 252 expanded IDs on hold. Next action — Calendar labels and presentation. Main to coordinate dedicated in-place window command trials.

- Latest local test report — Fiscal 4/4 failed before, then passed. Latest regression passed 42/42 in 12 files including all 14 timeline cases. Browser and server types, lint and proof audit clean.
- Dependencies — No blocker reported

### addins

ready_for_integration · 49 expanded IDs on hold. Next action — Integrate a925ad8e with the workspace lock and aggregate 49 partial records. Run the integrated check. Queue XL01–03 and XL06 on isolated native Office before qualification.

- Latest local test report — 115/115 in 46 files, strict TypeScript, 21 lint rules and typed Oxlint passed.
- Dependencies — Main: refresh pnpm-lock.yaml for new @office/deck workspace:* devDependency in packages/office-addins, aggregate claims and run pnpm check · Main: queue isolated native Office Mac, Windows, web and large benchmarks · Platform: live lease and discovery over HTTP and MCP, no tenant access · Charts: public composition and managed rendering contracts beyond current public Draw primitives. Main: trusted workbook and chart authorities, allowed deployment and lifecycle test profiles.

### documents

ready for integration · 228 expanded IDs on hold. Next action — Hold at this verified revision for local integration by Main. Await next coordinated batch.

- Latest local test report — Handoff at 2c4e2fff322b43e57e8db88962212bc03dd123dc verified 42 partial records, original immutable red cases, log digests, 106 current sources, 127 distinct test titles and 8 fixtures. See .local/evidence/handoff-documents.log.
- Dependencies — No blocker reported

### boards

ready_for_integration · 187 expanded IDs on hold. Next action — Main to integrate the exact readyCommit, regenerate workspace links, aggregate evidence and run the coordinated full gates. Await next batch from Main.

- Latest local test report — Final output-all report 211/211 in 57 files, zero skipped or failed. Strict engines and tests, 21 structural lint rules and typed Oxlint clean. Five local integration trials passed. All 118 records verified against executed titles and digests. Original nine mappings additive. 49 new test files and zero changes to baseline BO/RT test files since c154ce95. git diff --check clean.
- Dependencies — No local handoff blockers. Main must aggregate proof and regenerate combined lock before integrated checks. · Shared provider registration, grants, transport, storage and editor integration require Main and platform. Live providers, native Office and large benchmarks were not run in this tree.

### platform

Verified through d2b08b73, ready for main integration. Clean platform branch. All scheduled jobs reaped. · 49 expanded IDs on hold. Next action — Main to aggregate six updated partial records and run integrated gates. Pending coordination on packaged workbook lifecycle and provider registration. Follow up on refused retry and access change in active MCP session.

- Latest local test report — Checked source and test digests, red test byte equality across six receipts, git diff --check aa169d21 and branch ancestry. Local ephemeral HTTP/MCP and Chrome with deterministic Responses. No real provider requests.
- Dependencies — No blocker reported

## Shared resources

Run one focused worker per checkout through the shared local scheduler. It admits a second job only at normal memory pressure and low load. Queue full checks and native Office automation through main. Reap terminated commands, close owned temporary services when unused and preserve shared services.

The GitHub setup session owns its isolated public checkout and CI. No local integration result is a published release.

## Live local catalogue

Run `bun run features` from a clean checkout to generate `.local/factory/features.html`. Open that file locally to filter by product, V1 scope, implementation, category or linked test result. Select a feature to see acceptance, linked requirements and missing evidence. Original IDs and roadmap IDs can describe overlapping behavior. Each ID is counted once within its own inventory. The current V1 scope and its deferred boundary are in [the baseline](../coverage/v1.md).

Tests appear as passed only when the exact clean revision has a matching `bun run ready customers --run --all` receipt. The release decision also requires all applicable evidence. Only enter a version in [the publication record](../coverage/released.json) after its actual release. A GitHub source merge is insufficient.
