# Product coverage

The original [assessment](baseline.csv) is a static code audit at e70b653. It lists the original scenarios, product and code references, public paths, remaining work and scope for all 406 IDs. The [working ledger](progress.csv) joins by ID. Keep implementation, each tested surface and release qualification separate. Record a run below with its commit, changed paths, fixtures, observations, limitations and next work. Link its identifier in the ledger. A previous result does not qualify a changed build.

## G1 · 0c5b21c

On macOS with Node 22.23.4, the public contract check reported 13 actions, 181 edits and 188 history steps, zero breaks and zero review changes. Compared with e70b653, the changes were in local chat, its guide and launch command, generated asset discovery and a test of draft visibility. No deployed artifact engine changed. The local GPT-6.2 Sol chat proved creation, opening, follow-up, undo and downloads on synthetic data. Existing file inspection and editing from chat remain open. The local suite passed 6,315 tests across 487 files. No native or commercial parity follows from these results.

The baseline has 94 implemented, 56 partial and 256 missing operations. The separate [241-capability release record](../status.md) holds 71 for Office and 84 for owner review. Preserve both holds. No customer release. The plan and chart companion are in the local visualization folder ending in 01a28f87-7409-7ec2-9519-e5b0dbfb738a. Resume with section 15, then the product waves and appendices C, E, F and G.

## Current work

The original 241-capability record and the expanded 406-feature scope are separate. Follow the working ledger for implementation and verification. R1–R4 have focused evidence below. Next test DC03 source replacement, expansion of linked ranges and automatic refresh. Continue the source permission checks and the independent board, record and PDF identity proofs. Native Office save and reimport remain open.

### R1 · F11 · 206f1c6 → 9eee9ea

The generated XLSX in `what-a-download-says.test.ts` reproduced confirmation of input 501. After the repair only 500 inputs received approval. B501 and B502 remained stale. The sheet calculator, confirmation edit and writer, server edit and download actions, core fields and React papers and download dialog changed. All 22 focused tests passed, including `copies-to-refresh.test.ts` and `numbers-that-still-hold.test.ts`. Public compatibility passed. Inspection reuses a single export within a server process for up to 100,000 warnings. Larger lists use the original export path. Selection applies to the displayed page. Multi-page selections, issuing bytes only after review and native Excel evidence remain open.

### R2 · L05 · 2e5d518 → d24e5ff

The 61st dependency and 2,001st formula were omitted. The sheet read and trace panel, public fetch reply and server fetch now retain an ordered traversal and report a continuation, including for an empty filtered page. All 39 focused tests passed across `complete-trace.test.ts`, `sources-of-ranges.test.ts` and `where-numbers-come-from.test.ts`. Continuations are local to a server process, expire after five minutes and reject changed revisions and filter changes. The 4,096-visit budget does not yet limit initial collection of large sparse ranges. CLI, watch lists and a generated graph comparison remain open.

### R3 and R4 · U09 · 567e0bb → ecd5f47

A format-only change from 0.125 to 12.5% was absent. A second accessible draft file with no conflicts was invisible and React discarded comparison item 501. The sheet reader now compares presentation separately from values. Core and server fetch and merge, React papers, draft and comparison views carry revision pairs, a review fingerprint and progressive results. The 49 focused tests passed, including what-agents-read, drafts-over-files and while-others-change-it. The contract check flagged a closed list of trace reasons. The open reply vocabulary now passes. Grouping, independent documents, batched conflict details and three-file concurrency evidence are still outstanding.

### X1 · F06 · 128164f → 2a14f3c

The page-scores CLI returned zero for each of three incorrect comparisons. The new page-release test generates actual PPTX and reference PDF files locally. With RELEASE=yes and REFERENCE pointing to a reference directory, an identical slide succeeds and each of a missing page, exchanged numbers and absent reference fails even after a match. Seven tests across page-release and page-score passed. The --release flag is equivalent. Diagnostic comparisons still work with LibreOffice. Exact scores are required until native repeat-render tolerances are established. The supplied synthetic PDFs do not prove Office fidelity.

### Calculation baseline

Replaying the saved synthetic Excel workbook arrays.xlsx with the functions command and --answers --all reproduced 15,534 matches and 222 disagreements in 15,756 calls across 253 functions. The full comparison is local. Open groups by function and number of differences follow.

- Platform and formatting, CHAR 57, CODE 2, TEXT 17, DOLLAR 2, NUMBERVALUE 3, CONCATENATE 2, CONCAT 1 and SEARCH 1.
- Lookup and references, HLOOKUP 38, VLOOKUP 1, INDEX 10, XLOOKUP 9, XMATCH 2, ADDRESS 6 and TYPE 1.
- Boolean and numeric coercion, XOR 12, OR 10, AND 6, MOD 10, ISEVEN 2, ISODD 1 and QUOTIENT 2.
- Statistics, AGGREGATE 12, MODE 2, HARMEAN 1, QUARTILE 1, QUARTILE.INC 1 and PERCENTRANK 1.
- Dates and financial calculations, VDB 2, COUPDAYS 2, DATE 1, WORKDAY 1, DATEDIF 1, IRR 1 and XIRR 1.

Next verify consent-based chat reads and revisions, then independent calculation fixtures and the package consumer. Keep the Office and owner gates closed.

### CHAT · U03 U04 U05 · 5b879fa → c16ec54

The server selection-chat, OpenAI request builder, example agent and chat handler, React chat and guide changed. Use the open editor’s selection. Read and edit modes apply to one message and reset to private. Only values and relative indexes go to the model. All writes use the existing Office agent, seen evidence, base revision and grouped undo. No automatic document uploads. At most 200 items or 24,000 value characters, with no formula replacement or speaker notes.

Seven selection and generation tests passed. In local Chrome, GPT-6.2 Sol returned 52 for the selected synthetic cell. Changing it to 62 moved the calculated total from 135 to 145. Undo restored 135. The browser connected only to local ports 4300 and 4101. Separate live tests changed the first title in an existing synthetic document and slide deck, verified the same file through HTTP, preserved other items and restored the originals through undo. This is local app evidence, without MCP or distribution qualification.

The first broad check ran while the contract and tests were being edited and reported 6,314 passes and seven failures. All seven passed in the 66-test rerun. Use a fresh complete build for a release decision.

### F1 · N05 · acf3b33 → f7d0695, 84d34c0 → bc5fb9f, 829c2f3 → 1d83c31

The native-boundaries tests, calculator reference tables, dates, logic, statistics, lookup, parity and remainder calculations changed. The 15,756-call replay went from 222 differences to 196, 151 and 103 respectively. No previous matching call changed to a mismatch. The latest focused run passed 669 cases. For overlapping checks with different Excel and LibreOffice answers the same expression now uses the saved native Excel value. Synthetic Excel probes independently exercised error precedence, argument bounds and mixed-type lookups. The native probe of MODE with a quoted number returned #N/A. The previous published example expected #VALUE!.

### F1 · N05 · 0c0d6df and character-set implementation

Calculation settings, formula dependencies, CHAR and CODE, editor choices, snapshot schema and the functions runner changed. The default is Windows 1252. With --character-set mac-roman the same saved Excel for Mac workbook gave 15,712 matches and 44 differences. The 59 character differences are explained by the selected platform. The 1,100 focused tests passed including isolated workbook selection, snapshot, replay and undo. Types and lint passed. The contract reports zero breaks and three review items for stored characterSet in setCalculation and the before and after settings in putBack. Older owners cannot read those changes. Hold distribution and mixed-version use. Next work covers text conversion, financial and array behavior, then the package consumer.

### F1 · N05 and N24 · 0872195 and 3547d57

The saved Mac Excel replay now agrees on 15,735 of 15,756 calls. Rounding, text conversions and external sheet names account for the improvement since abdca36. The calculator selection passed 696 tests. There are still 21 differences and no TODAY or NOW calls in this fixture. A separate nesting test expected a reference error even when the lookup key was absent. Excel returned error type 7 for the missing key and type 4 for the present key with a bad column. Both expectations now run in the 28 passing nesting and native-boundary cases. The contract comparison flags three reverse compatibility reviews for the new character set in recorded edits and undo.

### R4 · C09 · 39ec7a8

The finance workflow exposed a difference in the comparison fingerprint across transports. Review IDs now follow the existing opaque ID convention. The focused transport and review cases passed. The separate checkout run could not use the database owned by this checkout or all of the private reference files. Discard its result for release purposes and run the full suite in the main checkout.

### K1 · SH-83 · 6a2a796 → 91a654a and d0a1453

The sheet entry point and sdk/workbook-session.ts now expose local sessions, typed edits, stable range handles, recalculation, snapshot comparison, Office exchange, undo, redo and disposal. Three workbook-session cases passed, including 40 listener lifetimes, failed-batch rollback and a selected row moving and being deleted. After building the eight archives, node packaging/workbook-consumer.mjs installed four in isolation, compiled a valid customer and rejected a misspelled operation and a bad address type. Node, Chrome DOM and React agreed on the SVG and the total of 15. Reopening the XLSX preserved 15 and undo restored 6. The browser used 12 keyed React mounts. The local session trusts its host. Remote authorization, retry, cross-file proposals, other file types and memory budgets remain open.

### K2 · SH-83 and SH-73 · 1af088d → 6a4642f and 12f48cd → b2443a4

Core fileFormats drives React creation, labels, upload filtering and the Office format lists. ServedType permits absent providers. Two capabilities cases verify all 15 extensions and a provider-free fixture. An authorized read-only agent can inspect registered capabilities in fetch with what set to edits. The 14 tests in capabilities and sheet-through-server passed. The eight archives built and the isolated workbook consumer passed again. Contract comparison reported zero breaks and three review items from F1. Extension recognition alone cannot establish Office fidelity. Live client negotiation, transport parity for discovery, new engines and replay across versions still need evidence.

### S3 · SH-49 · f334249 → 9f9085e and 2d78464

The sheet setPivot edit, pivot-report aggregation, sheet-parts schema, recorded steps, change footprints and Tables panel support one named table, two stable axis fields, one measure and manual refresh. Sum, count, average, minimum and maximum are implemented. Sum has the strongest evidence. Blank groups sort last. A deleted field requires replacement. Refresh refuses collisions. The UI test in packages/checks/run/pivot-editor.mjs creates 42, refreshes to 44 after a source change, removes and undoes. The served spreadsheet tests create through both HTTP and MCP, retry across transports, check a read-only agent, reject direct writes and undo. The default service's production announcement gate remains in effect.

A local Node trial used 25 regions, four quarters, three fields and five single-value changes per workbook. Each total matched a separately accumulated sum. At 500, 5,000 and 20,000 rows, median refresh took 2.83, 3.18 and 9.11 ms and full XLSX export took 28.31, 63.83 and 153.82 ms. These are single-process observations under load with warm caches. They do not qualify a release. Input is limited to 100,000 rows and 10,000 output cells. Filters, multi-field axes, dates, drill-through, stale indicators and incremental refresh remain open.

### S3 / X1 · SH-49 · 4c9fcda → cdb3333 and 9eab1ed → 8f21e9b

The XLSX writer adds cache definitions, records, relationships, pivot definitions and workbook references for eligible full copies. The pivot-session test confirms one cache serves two summaries, numbers-only output contains no cache and imported results remain protected. Excel for Mac 16.118 recognized one pivot and Refresh All changed the total from 35 to 46 after one input moved from 7 to 18. It added a header row. The regression showed three failures, then the updated layout passed 389 tests in four files plus the browser workflow. All eight archives and the customer trial passed again.

Native validation remains open. Excel left the saved bytes unchanged during this experiment, so the updated header positions and an Excel-saved reimport still require proof. The current writer can omit a native definition for unsupported source shapes or stale axes. Surface that condition before export and avoid orphaned caches. Imported definitions retain the original file protections. Reauthoring them, refreshing in other Excel releases and release-to-release history compatibility remain open. The contract check now records zero breaks and five review items, two related to pivot history. No release promises were changed.

### I1 · SH-56 SH-63 SL-51 DO-57 · 0673f9f

The quarterly-report server test generates two regions and three quarters, makes a pivot and linked-range column chart in a draft, links a slide and a paragraph, introduces another editor's conflicting change, reviews all three files, merges once, retries the same request, exports and reimports all three formats through the service, and undoes the single publication. It passed. The model total and both linked texts agreed at 107. Undo restored the concurrent value 18. Dedicated pivot chart controls, a cited PDF, inaccessible and stale sources, revised delegation, native Office resave, overflow repair and the full browser and agent evaluation are still outstanding.

### Release regression run · 0673f9f

The stable checkout passed rules, types, lint and the known-gap check. Vitest ran 6,376 tests across 496 files in 874.33 seconds. Five failed. Chat downloaded 185,294 compressed bytes against the 185,000 limit, one historical workbook had four calculation differences, search p95 reached 533 ms, the example workbook lacked the pivot example's inputs, and the Excel round trip lost the pivot definition. An earlier run with concurrent file changes is excluded. All five checks passed in subsequent focused runs. The revised full run is tracked separately.

### U09 / F1 · SH-31 SH-32 SH-33 SH-83 · 62fb55d → e44dd2b

The React workspace loads the file screen and its review controls when a file opens. The independent Chrome load check passed without raising either transfer limit. Native-boundaries and literal-arguments tests reproduced three failures before the calculation fixes. Changes cover calculator/desktop, file/calculation-settings, model/workbook, values/desk, truths, regression and the MODE and VDB functions. Preserve the Excel 15 calculation family for literal treatment, fit one predictor with centered products and distinguish a missing factor from a skipped argument. Public workbook comparisons passed for both sources. Version-specific evidence covers calculation IDs 152511 and 191029. Other builds need separate evidence.

Mac Roman replay against the saved Excel fixture matched 15,739 of 15,756 calls across 253 functions. The 17 open results cover DATEDIF, eight lookup spills, VDB, IRR, XIRR, two COUPDAYS results, TYPE, TREND and CONCAT. TODAY and NOW require clock-controlled trials. This is not a Windows result.

### S3 / S4 / X1 · SH-49 SH-50 SH-73 · 40f97a6 → 1e5eb1b

The SDK, outline, trace, editor and Office writer use model/pivot-report and pivot-status to check source data. A changed report blocks native export until refreshed. A numbers-only file is an explicit static copy. Pivot rows have stable keys and the SDK checks pagination against the revision. HTTP and MCP can fetch a current or stale outline and trace a total in pages. The test verifies that changed source data yields no false attribution. The editor showed a concurrent-edit refusal before a deliberate retry. Grouped dates use the workbook date system and rows can be ordered by subtotal. Native date groups and subtotal ordering are explicitly refused.

The original sample had no Summary sheet or Sales table. The server example fixture now prepares both. The file reader recovers editable native definitions only when the generated XML, relationship parts, refreshed cells and cache data reproduce. The workbook comparison resolves a source to its sheet name because the writer can assign a new ID. The two-report test reopened zero definitions before the fix. It now refreshes both, reopens again, removes both and checks for orphaned references. Changing a foreign XML attribute leaves the original protected. A native Excel save may change these bytes. Excel-saved reimport and support for unrecognized extensions remain open.

Focused checks passed 93 save and pivot cases, 591 checks covering the edit and server workflows, then all 13 transport tests after adding the group and order assertions. The Chrome script passed creation, contribution links, refresh, removal, undo, a conflicting source change, quarterly headers and subtotal ordering. The separate search run found 99 of 100 in the first five, p95 369 ms. Keep the half-second limit and retest under load.

### Candidate packages · K1 / X1 · 1e5eb1b

Eight local archives and one ARM64 server bundle built. The clean consumer repeated the workbook exercise in Node, browser JavaScript and React. The isolated server trial passed 70 of 70 and the backup and restore trial passed 21 of 21, including a damaged backup, old key rejection and deletion after restore. The library inventory counted 126 packages. These results apply only to this build. Nothing has been published. The contract checker reported zero breaking changes and seven changes needing review, including the two legacy calculation settings in undo history.

### F1 / S4 · SH-31 SH-51 SH-52 SH-53 SH-56 · 163a1b2 → 5fdf6b8

The clean installation trial had opened local chat at port 4300. The example in the customer guide and packaging/follow-guide now use 4310 and 4311. All five steps passed at 01a3ddc with chat still running. The full check at 1e5eb1b passed rules, types, lint and known gaps. One of 6,387 tests failed. Search found 99 of 100 expected answers in the top five but p95 reached 926 ms against the load-adjusted limit of 824 ms. A separate run measured 408 ms.

The native-boundaries test reproduced the wrong straight-line switch over a fractional lifetime. values/depreciation uses the remaining life at that switch. The saved Excel replay now matches 15,740 of 15,756 results. Sixteen remain open.

The pivot-session test and sheet-through-server now exercise setPivot, pivot-report, pivot-measures, pivot-status, outline and the typed workbook session. The 43 focused tests passed. These cover member types, ties, running totals, shares, zero denominators, cross-year inclusive dates, paged contributors, HTTP and MCP, undo, save and reopen. In Chrome, pivot-editor exercised the panel and pivot-analysis, including changing and clearing the shared member selection and date window. One pivot owns both filters. A second pivot follows its stable cell identity. An obstructed refresh leaves both reports unchanged.

The range chart reflects selected data, but its fixed extent may include totals after a range shrinks. Native export refuses shared filters, date groups and projected measures. Static values remain available separately. Neither native slicer round trips nor hierarchy calculations are proven.

### Search · T07 / P11 · 5b681ef

The first version of migration 043 matched indexed entries within the organisation and then checked membership in the visible files. This candidate was rejected. The remaining role and freshness checks are unchanged. The test database returned identical results for 12 queries over 10,000 files. Two runs with the old plan took 3,196 and 3,161 ms in total. The new plan took 790 and 800 ms. The search and separation suites passed all nine tests. The search benchmark found 99 of 100 in the first five with 118 ms p95.

### S4 · SH-54 SH-56 · through 30c93b7

The formula parser, pivot-formula, pivot-expression, pivot-report, pivot-status and trace now distinguish arithmetic over each source row from arithmetic over each subtotal. Only source fields may be referenced, and every input appears in the trace. A computed margin survived a field rename and a snapshot reopen. There is no general calculated member hierarchy.

The chart-step and table-from-cells code resizes an existing chart on refresh, using the pivot body without totals. setPivot stores the chart ID and checks both updates before writing. chart-edits and delete-shapes require detaching before changing the source or deleting. One chart can follow each pivot. Selecting no plottable rows requires detaching. The pivot-session and sheet-through-server tests passed 28 cases. Another 75 checks included swapped axes and chart persistence. Chrome passed creation, drill, refresh, shared filtering, clearing, chart resizing and a calculated measure. The [agent guide](../guide/agents.md#analyze-a-table) example passed in the workbook-session test, including numbers-only export. Native chart and calculated measure export remain blocked.

### F1 array tests · SH-34 SH-38 SH-39

The lookup functions and values/reshape now implement CHOOSECOLS, CHOOSEROWS, EXPAND, WRAPCOLS and WRAPROWS. The 81 focused checks included an XLSX round trip followed by an input change. AREAS and FORMULATEXT passed a further 66 focused checks, including a formula edit that leaves the value unchanged. The spill and transport suites passed 25 checks including a blocked SORT/UNIQUE/FILTER result, clearing, resize, dependent dimensions and sum, and undo. Counts overlap. The local LibreOffice comparison returned #NAME? on all 90 additional reshape calls. The 15,756 saved Excel calls predate these additions. Neither is native evidence for the new functions.

### Release regression · 5b681ef and the revised search

The full run passed 6,390 of 6,392 checks, with types, lint, rules and known gaps green. G05 detected different work for hidden data and missing data. R07 exited during the idle editor test. The revised 043 builds a lookup for the permitted IDs before the text search and filters inside the scan. The function avoids a primary-key walk through hidden matches. No access or timing assertion changed. The focused run passed 11 of 11 including both prior failures and search p95 at 124 ms with 99 of 100 in the top five. The editor failure did not recur and its cause is unconfirmed.


### F1 · SH-33 and SH-38 · Spill metadata · dc4645b → cf4e88e

A native Excel comparison produced eight false spill errors for VLOOKUP and HLOOKUP. The original test repeated the same wrong code. A five-cell XLSX in read-cells.test.ts first inverted both expected errors. After changing rich-errors.ts to use [Excel spill code 8](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7a27b5fb-48a8-4a1c-b67a-2ca5edc07514), all 22 reader cases passed. The unchanged saved Mac Excel workbook now matches 15,748 of 15,756 calls. DATEDIF, IRR, XIRR, two COUPDAYS results, TYPE, a tiny TREND residual and CONCAT remain different. The XIRR fixture has a tested mathematical root of 10% while Excel returned nearly zero. Keep the distinction visible.

The functions runner and function-calls/reshape.mjs add a separate 98-call comparison via `node packages/checks/run/functions.mjs reshape --workbook <path>`. The original saved comparison still produces identical output. LibreOffice agreed on seven calls, differed on a multi-cell FORMULATEXT and returned #NAME? on 90 reshape calls. This does not establish Excel parity. Native recalculation and saved evidence are outstanding.

### S4 · SH-61 and SH-62 · Payments and scenarios · b134749 → 521406b

The scenario-session, sheet-through-server and scenario-editor checks cover Goal Seek and named cases. A bounded monthly payment solve found principal 2,100 for payment 175 over 12 periods at zero interest. Both HTTP and MCP refused 300 under the 3,000 limit, preserved the prior solve and undid back to 1,200. The typed session also exported and reopened the accepted result. Chrome exercised Goal Seek and undo.

The sheet scenario edit, part changes, step inverses, model, outline, workbook session, tables panel and XLSX reader and writer now capture, compare, restore and remove named inputs. Two-variable results match direct arithmetic. Deleting one input column marked the table and its report out of date. Undo recovered the report. Viewer and sheet protection checks refused writes. Chrome passed capture, comparison after another edit, restore, undo and removal. The focused run passed 42 checks and the final SDK file passed six. The server examples passed too.

Numeric cases with names up to 32 characters survived SDK XLSX reimport. A foreign scenario with a comment originally allowed a row shift that could retarget its inputs. The workbook now includes such scenarios in its existing unsupported-content check, preserving them for Excel while still allowing unrelated value edits. Other input types require a numbers-only export or case removal. No desktop re-save proof. The contract check showed zero breaks and nine changes for human review.

### Packaging · 90305d4

Built eight package archives and an ARM64 server bundle locally and recorded SHA-256 digests. The installed consumer passed Node, DOM, React, SVG, Office reopen, undo and events. The server passed 70 smoke, 21 backup and restore and five installation guide checks. This run predates named scenarios and the spill fix.

The full 90305d4 run passed rules, types, lint, known gaps and 6,409 of 6,410 tests. Search and idle editor tests passed. N02 failed at seed 14, edit 18. A two-sheet regression in names-changed.test.ts reproduced stale FORMULATEXT after a rename without a numeric change. Registering the sheet name dependency in calculator/facts.ts fixed both cases. All 17 focused checks passed at eb7beb4.

### F1 · SH-40 · Seeded matrix generation

RANDARRAY uses the calculator's supplied random stream. setCalculation accepts a bounded integer seed. The new generated-matrices cases first failed on both shapes. Workbook-session and sheet-through-server showed that the scalar draw cache dropped five cells of a six-value spill on undo and when resetting a seed. Evaluation now regenerates matrix draws deterministically. All 705 checks in seven files passed, including explicit refresh, undo, SDK XLSX export and reopen and HTTP/MCP seed reuse. The 4,000,000 cell block budget and worksheet dimensions apply. Native Excel can recalculate with different values. Independent desktop proof and editor controls are outstanding. The public contract comparison now reports 11 changes requiring review and zero breaking changes.

### F1 · SH-40 and SH-41 · Fixed arrays, seeds and exact undo

The public setArrayFormula edit, shared formula-block writer, new Formulas dialog and calculation settings support whole-range creation and replacement, partial-write refusal, ordinary write protection, a 10,000-cell edit limit and an explicit random seed. Chrome exercised both seed and array replacement. The SDK reopened a fixed 2×2 XLSX, rejected a partial write and recalculated from changed inputs. HTTP and MCP exercised discovery, permission denial, retry and undo.

Both a replaced scalar and the first cell of a replaced array lost their prior result after immediate server undo. calculator/settle.ts now leaves restored cells intact when the new formula's temporary missing result follows its inverse. The 209 focused checks in nine files include both reproducers, scalar dependents, server replay, loops, temporary rollback, merges, public examples and sensitivity tables. Types and lint passed. The contract comparison still requires 11 decisions.

### DC01–02 · SL-32, SL-33 and SH-55

The [chart register](charts.csv) tracks families, compositions, controls, workflows, bindings, refresh, export alternatives, work packages and gates against Appendix C. Use `node packages/checks/run/chart-specimens.mjs <folder>` to generate waterfall, Mekko and Gantt experiments. Each contains two native source column plots with embedded XLSX data, one callout and a grouped drawing of the specialized plot. The SDK reopened and resaved those parts. LibreOffice produced three pages per deck. Visual checks caught and corrected the Gantt tick positions. The drawings do not implement the chart solvers or live refresh. Desktop PowerPoint save, data edits, metadata return and native specialized chart fidelity are unverified.

A table source was refused for an existing bubble and the Chrome test could not find X values. The Decks file-link dialog and point-links now handle groups, X, Y, size and optional label ranges, with a five-point sample per group from a consistent revision. Chrome linked three points through the local server and read their labels and sizes from the saved deck. The linked-charts, linked-bubbles and quarterly-report files passed 26 tests. HTTP and MCP created the linked deck, updated a size from 90 to 125, retained manual colour and labels in the downloaded PPTX and restored the earlier size on undo. The three hosts refused an unconfirmed label change, then updated and undid the confirmed change. Preview does not pin the subsequent write to that revision. Sorting, per-point identity, desktop round trips and performance at scale remain open.

### Package evidence · 4057e82

All eight package archives and the ARM64 bundle built locally. The installed consumer, license inventory of 126 libraries, 70 smoke checks, 21 restore checks and five guide checks passed. Recorded nine digests. This revision predates the fixed array and point-link work.

### D4 · DO-49 · Publication citations

The new setBibliographySource edit uses source keys on Word content controls. The Insert menu and public operation support author-year and bracketed-key styles. Two paragraphs cite one source. Updating its author and title changed both citations and the one entry. Reopening the downloaded DOCX in the SDK preserved the controls, and citing the same source in the same paragraph did not duplicate it. Cross-transport undo restored the original. Chrome passed the insert, server and redrawing check. Eight tests passed across bibliography, examples, source tracing and document editor inputs. This is limited to body paragraphs. The source key and formatted entry travel in the document. Word's own bibliography manager, structured source browsing and deletion are outstanding. Use the existing citeSource operation for provenance.

### DC03 · SL-32 and SL-33 · ccb4be5 → c29ea68 and 1280244 → bced1f2

The chart source, link feeds, chart refresh and Decks point dialog now support an optional ID range for each linked group. A source revision supplied after preview must still match. The first test rejected both input fields. The repaired engine refused blank and duplicate IDs. A sheet sort, size change and refresh moved a red point and its custom label together between two companies with identical names. The HTTP and MCP test checked their individual indices inside a downloaded PPTX before, after and on undo. Chrome previewed the IDs. This covers an explicit ID range, without growth, automatic remapping or a native PowerPoint save.

The chart refresh benchmark in packages/checks/run/chart-refresh.mjs writes and reopens decks containing 1, 10 and 100 three-point charts. One run with 100 charts sharing five ranges took 1,000 provider reads and 327,000 serialized bytes before correction. Scope reuse to the same update, source, address and prior revision. After correction, shared reads were 5 for all three counts. Separate sources took 5, 50 and 500 reads. For 100 charts the shared result was 1,635 bytes, 247.4 ms refresh and 48.7 ms export. Separate sources took 163,500 bytes, 175 ms refresh and 48.7 ms export. The measurement includes provider serialization and excludes network and drawing. It establishes no timing threshold. All 56 focused tests passed including a read after access was removed. Large sparse and dense rendering, frame and input timings remain open.

The contract check at 4363a9b counted zero breaking differences and 214 manual reviews. Of these, 203 point to the same new ids feed value on different history paths. The old reader lacks this role. A reader-first release and migration checks remain outstanding. No approvals were recorded for contract changes.

### Cross-edit checks · 4057e82 → 4363a9b

The full suite at 4057e82 passed 6,422 of 6,425 checks. All three failures named setScenario. The shared spreadsheet success and refusal fixtures now include scenarios and fixed arrays. The document collaboration probe showed the original paragraph refused with locked while a fresh entry could be created after undo under a different ID. The test now distinguishes those cases.

### Verification · 76ab4f6

The 383 cross-edit fixtures passed. The full check reported 6464 passed (6464). Eight packages built. The separate Linux ARM64 bundle contained 7,041 application and dependency files. The independent Node, DOM and React workbook consumer passed. The installation, backup and user-guide tests passed 70, 21 and 5 checks respectively. These results predate L1 and the new document and deck sessions.

### L1 · DO-60 and DO-67 · Tracked suggestions

The document setText and setTextStyle edits originally refused the tracked option. The new model/tracked-text.ts uses each request's author, time and IDs. The Review panel suggests insertions, replacements, deletions, bold and italics. In tracked-authoring.test.ts, the second author’s deletion was rejected independently, the first author’s insertion accepted and bold reverted in an imported DOCX. Chrome passed the three W07 workflows, including the original ten-change document. Existing fields, overlapping changes and cross-paragraph suggestions are restricted. Desktop Word verification remains open.

The previous DOCX reopen test for DO-49 and the quarterly reporting trial used sendBack without asNew. A failing ID assertion showed the server correctly recognized its own export. That did not prove import. The shared importCopy fixture in changed-in-office.ts now requires distinct IDs. Fresh XLSX, PPTX and DOCX imports passed, including source updates and review by HTTP and MCP. The document and registry run passed 139 tests in nine files before the SDK refactor.

### K1 and K2 · DO-67, SL-55, SL-56 and SH-83

The core local session now owns revision events, atomic edit batches, undo, redo and disposal. The public documents and decks factories support creation, snapshots, Office import and export, inspection, comparison and rendered pages. The engine tests passed nine cases, including an invalid second edit that rolled back the entire batch. The archive consumer installed the workbook alone first. A second offline install added doc and deck. The standalone TypeScript test rejected malformed document and slide input and a document-only command on a deck. Node imported both Office files and reviewed a suggestion. This is a local SDK for bytes supplied by the caller. Remote sessions, role checks at the service boundary and full parity remain separate.

For BO-01, RT-01 and PD-01, format-availability.test.ts verifies that unsupported file creation is absent from MCP discovery and refused over both transports. These negative cases are no evidence of board, records or PDF editing.

### Customer gate · 656cf4b → dd17619

The customer run recorded 6,468 passes and one C05 failure across 506 files. The original 241 lines split into 85 proven, one open, 71 requiring Office and 84 awaiting the owner. The contract test found the SDK used an unpublished refusal for empty batches and missing undo history. The new workbook-session.test.ts case also failed. Core changes/local-session.ts now returns invalid as the service does. All 11 cases in the two session files and contracts/one-word.test.ts passed after the fix. This focused result does not replace the customer run.

### T4 presenter · SL-46, SL-47 and SL-48 · de66fe8 → 9cf21e4

In deck/src/editor, PresentationSession controls the show started by the presenter, with visible slide IDs and ordered revisions. Presenter, toolbar and draw/editor/hooks/audience-window.ts split the speaker display from the audience canvas. The three editor harnesses now use openFixture so the browser can open windows. Chrome passed both D12 trials including privacy, blanking, pause, end, full screen and navigation. W07 review and spreadsheet keys passed. presentation-session.test.ts rejected hidden slides, stale commands and control outside an active show. The control channel is local to the host. Remote authorization, reconnection, expiry and multi-monitor verification are open.

### K2 catalog and K2 objects · SH-02, SH-83 and SL-47 · 2146d08 → 0660112

Use fetch with what=capabilities, an installed kind or file ID, and optionally one operation ID in place. The server uses the edit registry and the service rename validator, which limits titles to 255 characters. The earlier engine schema said 500. Operation access describes role and read-only restrictions. Validation, live state and approval checks still apply at execution. Use what=object with a file ID and an optional place for stable cell addresses, values, formats or visible text. The sheet, document and deck readers also serve local SDK calls. Server cursors expire and are bound to the caller, query and file revision.

The 31 tests in seven files covered both transports, the three SDKs, large replies and access. In inspect-objects.test.ts the same ID resolved to A3 after insertion above A2. Notes were visible to the editor and absent for the viewer. The contract reported zero breaks and 217 reviews. The approval file is unchanged. Object projections still need authored and inherited details, links, providers and available verbs for each subtype.

### F2 coupon dates · SH-42 · 82b446f → 7524687

The same saved Mac Excel workbook now matched 15,752 of 15,756 answers. Calculator cases and formulas/finance cover IRR with errors in the range and COUPDAYS with a nominal end date beyond February. Formulas/information/type.ts and calculator/desktop.ts preserve arrays in dynamic formulas and intersect ranges in plain formulas. Four tests failed before the fixes and the full pair of calculator test files passed 668 cases afterwards. DATEDIF, XIRR, TREND and CONCAT each still differ once. The XIRR solver has an independent residual check. No Windows or fresh Excel claim.

### F3 engineering · SH-43 · f61ba68 → fb955df

The sheet formula registry, help and values modules now support CONVERT and ten complex-number functions. Formula and server tests first failed 12 cases, then passed all 64 including recalculation through HTTP and MCP and a fresh XLSX import. The separate engineering.mjs reference workbook contains 299 calls. LibreOffice matched 216, the harness classified 62 as known differences and 21 others differed. These involve incompatible units, force constants, zero phase, mixed suffixes and signed zero. Verify against Excel before claiming parity. See the Microsoft [unit list](https://support.microsoft.com/en-us/excel/functions/convert-function) and [complex input rules](https://support.microsoft.com/en-us/excel/functions/complex-function).

### Local packaging · 5bf906e → 8a30c0e

Eight archives and the Linux ARM64 image built. Browser and Node consumers, 70 smoke, 21 restore and five guide checks passed. The full suite passed 6,485 of 6,487. The idle sheet test still used the old fixture loader and the collaboration test matched two presentation buttons. After updating both callers all 12 tests in those files passed. That build predates the work below.

### F3 complex · SH-43 · 9706853 → 1391cf2

The engineering formulas, calculator and help now include powers, roots, logarithms and trigonometry. The calculator and server engineering tests went from 17 failures to 80 passes including a new XLSX import. Across 1,344 comparisons with Python cmath the maximum scaled difference was 4.89e-15, within 1e-12. The enlarged function-calls/engineering.mjs workbook has 747 calls. LibreOffice matched 386, classified 116 as known differences and returned 224 unknown names among the remaining 245 differences. Mac and Windows Excel still need to run this workbook. Angles beyond a million radians fall back.

### T4 remote · SL-46–49 · 553fbdf → 0919ba0

The core presentation contract, server session and fetch actions, deck presenter and draw audience hooks support opt-in control for the presenter's own connected agents. The presenter confirms the observed slide. A single pending command, sequence checks and a 30-second lease limit replay and stale updates. The state is process-local. Restarts lose the session and control needs routing to the same process. Control is separate from local chat. No notes or marks are added to the deck by the show.

The 221-test regression included roles, expiry, concurrent commands and formulas. After adding pen, erase and laser, the receipt test exposed saved coordinates. Only a live read now returns the points. All 74 service, SDK and contract tests passed. D12 in deck-editor-panels.mjs exercised local pen and laser. In deck-through-server.mjs two signed-in Chrome clients verified opt-in, slide confirmation, laser position, withdrawal and unchanged history. The compatibility check compared the published 13 actions with zero breaks and 218 changes needing review. The installed deck exposes a fourteenth action, session.

### Local packaging · 07e4520

The full check reported 2 failed | 6505 passed (6507) tests and 2 failed | 510 passed (512) files. Eight archives and a Linux ARM64 image containing 7,090 files built. Browser and Node consumers, 70 smoke tests, 21 restore tests and five guide checks passed. The licensing inventory counted 126 libraries. The build predates the following changes.

### T4 timings · SL-38 and SL-50 · 5276ec6 → 86e7316

The deck transition model, setSlide, slide panel, outline, presenter and presentation contract support native advance times, three speeds, fade, push and wipe. Playback is opt-in. Play stops at the end or an untimed slide. Loop wraps to the first visible slide. Navigation cancels the alarm. A pause keeps the remaining delay. Controls are live and timing is taken at show start. No saved loop range yet.

Two tests first rejected play and setSlide. The 81-test run passed for presenter, remote, saved-again, presentation-control and compatibility. Chrome deck-editor-panels D06 and D12 confirmed motion suppression, a 1,000 ms animation with motion enabled, pause past deadline, resume and manual interruption. The Node SDK reopened a generated PPTX, and undo and redo changed the outline. No PowerPoint round trip yet.

### F4 QUERY · SH-35 · ce06d56 → 9b7aee1

The lookup function, table-query evaluator, registry and editor help implement SELECT, typed filters joined by AND, GROUP BY, ORDER BY and LIMIT. One optional header row, A or Col1 relative references, SUM, COUNT, AVG, MIN and MAX are supported. The expression is restricted to 4,096 characters and 512 tokens. This is an extension. Use a numbers-only copy for recipients without QUERY. Full XLSX copies reopened in this SDK.

The calculator and service initially rejected QUERY. Four SQLite differences showed that COUNT ignored text. It now counts non-null inputs. The 701-test run included 20 SQLite cases in query-cases.data.ts, every-function, enough-answers and sheet-query across HTTP and MCP. The reference used SQLite SELECT with FROM deals inserted before WHERE on the same six rows. The Excel thresholds are unchanged for Excel functions. The sheet-editor query scenario observed a rank change and undo. Ten engine runs over 100,000 rows and 100 groups matched an independent sum in 11–19 ms each, excluding import, UI and transport.

### F4 registration · SH-48 · 13ef626 → 879ad5d

Use Names → Register function or setName with signature. The workbook stores a typed LAMBDA under AO_Package_Function_v1. Only parameters, constants, comparisons, arithmetic and a short allowlist of deterministic calls are allowed. The body is limited to 512 characters, 128 tokens and eight scalar inputs. Registration requires workbook edit access. It does not provide central provider approval, network access, code loading or array signatures.

The initial service test refused signature. After registration, deleting the version first produced a missing state. It now returns #NAME? and undo restores the number. A 215-test regression covered the service, names, calculator and contract. Two Chrome runs of sheet-editor register showed 21.75 for 7.25 times 3. All 12 typed workbook and document/deck session tests passed, including an imported XLSX in which reranking a QUERY changed the function result to 43.5. Compatibility reported zero breaks and 220 changes for review.

### TC04–05 · SL-32 and SL-33 · e9c8f88

Four tests first showed missing opening totals across document, slide and sheet charts. The bridge solver now reconstructs 100 from +30, −5, −15 and a closing 110. These are separate changes. Refreshing the link with a closing 120 updated the opening to 110 and undo restored it. Chart reads explain computed totals and report contradictory inputs. In the chart panel the totals option describes the blank-cell rule.

A stronger test of the XLSX itself caught a zero opening still in the chart cache after the read result was correct. The generated data sheet now solves in reverse from the next numeric total. After this correction all 209 chart tests in 19 files passed. A subsequent replay check required preserving the original warnings and recognizing the opening column when reloading older sheets. After that change the 92 focused chart tests passed. The XLSX case checked the cached 95, the untouched blank input, the forward calculation, missing anchors and reopening. Multi-segment steps, split flows, editable connectors, horizontal transitions and native Office trials remain open.

### T4 images · SL-64 · 6a43b0c

The download action, picture painter, workbench and React menu offer individual slide JPEG and PNG exports. Tests first rejected JPEG and returned 600 pixels for a requested 1,200. The corrected renderer passed both sizes for each format. The access, service, rendering and contract regression passed 116 tests. Chrome deck-through-server R01 downloaded and decoded a JPEG at 960 × 540 and PNG at 1,920 × 1,080. This does not verify identical appearance in Office. The original React download interface and existing setFinanceParts replay were preserved after four compatibility failures. The comparison now reports zero breaks and 220 changes for review.

### T4 print · SL-61 through SL-64 · 71d8023

The core download schema, server action and workbench, deck page layout and React downloads now support ordered selections, explicit hidden-slide handling, two, four or six slides per sheet, speaker pages and image archives. The server limits a ZIP to 32 slides and 48 MiB of image data. The existing full PDF includes hidden slides. The slide inspector and setPrintMaster edit control running headers, footers and handout density. Deck model, read and layout code use separate PowerPoint master parts. Speaker PDFs and master inspection require edit rights.

Before these changes the server refused slides and setPrintMaster. All 17 cases in checks/src/server/decks.test.ts then passed, including reader access, editor undo and reopening both master parts. Chrome downloaded all six outputs from the synthetic three-slide deck. Poppler reported 612 × 792 pt pages with embedded Liberation Sans. A two-up master yielded two handout pages, a four-up override one. Neither contained the private notes. The speaker PDF yielded five pages with 95 numbered lines in order and running text on each page. The archive passed unzip verification. These checks do not certify imported templates, rich notes, internal links or application re-saves. Desktop Office checks remain on hold.

### TC06–07 · SL-32 · a55ce37

The draw chart module calculates proportional stacks. The deck edit addMekko makes an editable group of native shapes. The dialog accepts tab-separated cells and simple comma-separated values. The SDK, HTTP and MCP support independent widths, ordering, a combined Other category and horizontal layout. The two product examples passed in draw/src/charts/mekko.test.ts and checks/src/server/decks.test.ts, 21 cases total. Widths 2 and 3 with unit values 5 and 10 gave 8. Percentage stacks occupied 40% and 60% of the width, with first segment areas 30% and 10%. The HTTP and MCP exercise covered reopening the exported PPTX and undo. The Chrome D04 paste scenario blocked a ragged paste, accepted the corrected one and showed the two category widths and mean. These shapes are static. Source binding, ridges, automatic recomputation after manual changes and PowerPoint re-save remain unverified or missing.

### Release checks · 3721571

The previous full check passed 6,505 of 6,507. The board task lacked a consent assertion for the session action. The idle check passed on its own. The two files passed together after 3721571. The customer run at 3721571 passed 6,520 of 6,521 cases across 514 files. L01 and P04 stayed open because the sharing confirmation case exceeded 30 seconds. All seven tests in files-in-our-app.test.ts passed on immediate rerun. That rerun does not replace the customer result. There were 85 proven rows, 71 pending Office and 83 pending owner review. Local archives and the ARM64 image passed 70 smoke, 21 restore and five guide checks. These packages precede T4 printing and TC06–07.

### TC02/08/09 · SL-32, SL-33 and SH-55 · 362e0ab and 29917df

The draw chart scales and axis descriptions now leave a gap and explain a zero percentage denominator. The former output included a zero label. The chart panel and setChartStyle allow Office defaults, aligned gaps or bounded interpolation for area series. Estimated points carry no labels. The Office extension records this choice, but Office can display blanks as zero. Explicit percentage bases remain open.

The draw checks passed 51 tests across seven files. The linked area case in checks/src/server/decks.test.ts changed a source from 30 to 42, refreshed and retained the setting, inspected the Office XML, generated a PDF and exercised MCP editing and HTTP undo. Native Office rendering remains unverified.

### S1 · SH-02 and SH-10 · 612d1b6 and 2ae6fff

Sheet axis.ts and rotate-axes.ts move adjacent blocks of permanent keys. The first trial allowed a validation area and SUM(A1:B1) to split. The checks now refuse broken ranges. The sheet edit set-text-style.ts and read/cell-reply.ts support independent runs within one text cell. The format panel uses the selected substring. Overlap preserves the surrounding runs.

All 13 workbook-session tests passed after the guard change. They cover stable handles, calculations, names, refusal, undo, redo, exported workbooks and Unicode boundaries. Chrome in files-in-our-app.test.ts moved a column and applied bold to a selection. MCP reversed the column move and cleared a style while preserving adjacent italics. Check drawing anchors, hyperlinks, native Excel and moves past the final column separately.

### S1 · SH-01, SH-03–08, SH-11–13 and SH-65 · 7c8341c

All five cases in checks/src/engines/authoring.test.ts passed on SDK workbooks and XLSX output. They cover independent sheet copies, recalculation and order, sizing, cell spans, panes, nested outlines, pasting by attribute, bidirectional fill, text direction, formats and a note. These checks cover only the exercised examples.

### Release checks · 9831bf2

Types and lint passed. The full run passed 6,524 of 6,530 tests in 515 files. Two browser cases found overlapping PDF choices. Four tests reported missing controls or fixtures for deck edits. The local package build produced eight archives and a Linux ARM64 image. The package checks passed 70 smoke, 21 restore and five guide cases. These results precede the S1 changes.

The fixes in 0daa7ac, ff2ea27 and c3274ed restored one PDF choice and added edit builders and exhaustive fixtures. A refused move across a region became a separate negative case. A valid move now exercises history. The focused rerun passed 1,226 of 1,227. After correcting the expectation that moving a row has no typing target, all five spreadsheet collaboration cases passed. The full check still needs to run again.

### S1 · SH-09 · 03013d82 → 2dc98c7

The former SDK ignored the filter and HTTP refused find. WorkbookSession.objects and fetch now share a filter in sheet/src/read/objects.ts over populated cells, including formulas, raw results and displayed numbers. The existing global search index keeps its exclusion of calculated numbers. HTTP and MCP continuation tokens include the query, role, place and revision.

All 43 focused checks passed across workbook-session, inspect-objects, what-agents-read and what-viewers-reach. A sparse workbook search found a result at row 999999. Two replacements recalculated 25% to 50% and undo restored 25%. A viewer retrieved a calculated result. A changed filter or revision invalidated the prior service page. The local SDK caller must check the revision before reusing positions. Dense-sheet cost and full editor parity remain open.

### S1 · SH-14 · c8852e7 → 72b112b

An SDK call initially failed because the sheet had no addPicture. Sheets and Decks now use draw/src/pictures/uploaded-picture.ts and picture-size.ts. The sheet drawing edit accepts an authorized upload, a cell or an existing picture, an accessible description and optionally size and name. The recording and undo modules retain the image bytes. One replacement keeps the other drawing intact. Snapshot restore, XLSX export and reimport, deleting the second image, undo and redo are covered by workbook-session.test.ts. The browser added a PNG at D4 and MCP moved it to D6. HTTP checked the address. Two writers choosing the same automatic name originally collided. Each insertion now assigns the next available name during application. The simultaneous editing test passed.

Pictures float over cells. Native in-cell images and sorting them with a row are still open. Verify replacement of cropped or recoloured imported pictures separately. The current replacement retains the anchor and creates new picture markup.

### S1 · SH-15 · 8ffc43f → 573c2ab

Sheet addShape, placeOnSheet and deleteShapes use changing/sheet-shapes.ts, model/shape-text.ts and file/write-drawings.ts. The writer preserves shape IDs referenced by connector ends. The SDK, HTTP and MCP can inspect text through the outline. Files-in-our-app drew a rectangle and diamond in Chrome, changed the text over HTTP and connected both shapes over MCP. The SDK case exported, reopened, moved, relabelled, checked endpoint IDs and geometry, undid and redid the move, then removed one endpoint. The wider run passed 1,170 of 1,171. The simultaneous insertion case exposed a name collision and required allocating names and native IDs at application time. All 13 targeted checks passed on rerun.

Only straight connections from right to left between supported shapes have this placement behavior. Rotation, extra ports, automatic routing, grid changes and desktop Excel remain open. Replacing text replaces its paragraph formatting.

### Release checks · 80968ee → 779355c

All static checks passed. The full run passed 6,571 of 6,574 in 516 files. The chart proof expected a continuous area even where all observed values were zero. The independent expected geometry now requires a gap there. Examples now use the sheet names in the test workbook. The new picture example leaves the name to the engine because an existing chart already owns Logo. The compact type printer keeps the complete fields and examples, while removing spaces in multi-edit syntax. For 73 spreadsheet edits the listing measured 45,706 characters against a limit of 46,000. All 15 tests in the three affected suites passed, including 250 generated charts. The 80968ee package build passed 70 smoke, 21 restore and five guide checks.

The local packages at 779355c passed 70 smoke checks, 21 restore checks and 5 guide checks. The earlier three failing suites passed all 15 focused cases after repair. The full check on 779355c passed 6,603 of 6,604 tests. The R07 caret check failed. Lint also found a redundant conditional in takes-in-words.ts.

### S2 · SH-21 and SH-23

The SDK initially rejected a fill criterion. Sheet changing/sorting.ts and changing/filtering.ts now resolve saved colours using model/plain-colour.ts. The editor exposes both choices. File filters and table writers emit differential styles. In checks/src/engines/authoring.test.ts, sorting tied fills by rank retained the order after XLSX reimport. Font ordering in reverse and undo passed. Hidden rows 3 and 5 became 2, 4 and 5 after changing the range or table filter to a font colour. Reopen, clear and undo passed. The related run passed 784 tests in 13 files. Check the browser and service workflows, conditional colours and native Excel separately.

### S2 · SH-25

The SDK initially rejected the checkbox rule. Sheet input-rule-input.ts, file/input-rules.ts, read/cell-reply.ts and the editor now share custom text pairs. The XLSX includes a validation list and ignorable checkbox metadata. SDK authoring covered an empty cell, reimport, COUNTIF, undo and a rejected ambiguous pair. In beside-chat/files-in-our-app.test.ts, MCP configured Done and Pending, Chrome toggled twice and HTTP observed 0 → 1 → 0. MCP read the checked state. The focused run passed 65 tests in 5 files. Static checks passed after assigning the optional checkbox field to all cell states. The contract comparison reported zero breaks and 241 items for owner review. Native Office retention and numeric and Boolean pairs are open.

### S2 · SH-27 · b593b8d → cc95331

The initial preview returned source cells without proposed values. Sheet model/split-fields.ts now produces the same plan for read/objects.ts, edits/cells/split-text.ts and editor/dialogs.tsx. A single column can split in place or into another column starting on the same row. The limit is 10,000 fields. Only literal text and blanks are accepted. The SDK test in authoring.test.ts verified escaped quotes, embedded delimiters, blank fields, leading zeroes, formula-like literals, refusal before overwriting, undo and reopening an XLSX. The edit and collaboration suites passed 391 tests, including retries, role checks, saving and replays. Two browser and service cases passed in files-in-our-app.test.ts. HTTP and MCP returned the same collisions and an MCP edit wrote to empty cells beside the original. A separate isolated server simulated the announced command for Chrome. The current customer registry intentionally omits unannounced edits. The default Data menu will omit splitText until its release announcement. Do not count it as generally available.

### Release checks · 8fd7087 and 6b45ac7

One catalog test failed at 46,242 characters against the 46,000 limit. The formatter in server/src/actions/takes-in-words.ts now names shorter repeated descriptions and avoids a redundant branch. The example now addresses the Revenue sheet in the sample file. Both suites passed 14 tests. Types and lint passed on changed TypeScript files. The idle caret case in checks/run/sheet-editor-speed.mjs reproduced alone. The old fixed click reached E14 and the formatted input was 7%. Selecting E13 by name and checking its identity before measuring produced 7 passes with no threshold change. The caret required 0.9 ms per second and no drawing calls in that run.

### Local package checks · 073f720

The SDK consumer passed on Node, DOM and React, including undo and Office round trips. The Linux ARM64 server image passed contents checks. The packaged application passed 70 smoke, 21 restore and 5 guide cases locally. The loopback chat page returned HTTP 200. The registered contract excludes new edits until a subsequent announcement.

### S2 · SH-26

The preview originally returned individual cells. The model in sheet/src/model/duplicate-rows.ts now identifies duplicate rows from case-aware literal keys. The editor in dialogs.tsx uses the same plan as objects.ts and delete-rows.ts. Deletion uses the existing reversible row operation and its conflict and protection checks. The 426-test run included authoring, collaboration, browser, edit and catalog checks. Text 1 and number 1 remained distinct. A blank second key matched another blank. Undo restored row IDs and an adjusted reference went from C8 to C6 and back. The browser showed the matches and the service agreed on the same IDs over HTTP and MCP. The test reopened the surviving value in the SDK. Affected rows with adjacent cells outside the chosen rectangle and formula keys were refused.

The local test harness copied temporary React contract output while another check removed it. The app build in checks/src/beside-chat/built-pages.ts now excludes that transient directory. An uncached app build with a non-copyable entry in the temporary directory produced an index of 1,128 bytes. Contract comparison reported no breaks and 242 items for owner review.

### S2 · SH-24

Both setCells and copyCells initially rejected the validate option. With validate true the sheet calculator now tries proposed values together in calculator/calculate.ts and calculator/input-rules.ts. It evaluates custom formulas before committing and restores trial state on refusal. The external and internal clipboard paths request validation where rules exist. The authoring case reported B2, A3 and B4 in one refusal and kept the original values and dependent sums intact. A valid correction updated the sums and undo restored them. In files-in-our-app.test.ts, MCP created the rule, Chrome showed E4 and E5 together and HTTP confirmed unchanged values before a corrected paste. The associated calculator, edit, paste, agent and catalog run passed 425 cases. A separate browser and reply run passed 11 cases. A paste containing formulas in a selection with stop rules currently requires paste as values. Existing direct agent writes without validate retain their warning behavior. The contract has zero reported breaks and 243 review items.

### S2 range regressions · SH-16–20, SH-28–30

The public workbook SDK tests in checks/src/engines/authoring.test.ts passed all 14 cases. The new cases use XLSX bytes and reimport. They verify the winning conditional colour and stop flag, bar, icon and gradient records, a two-key sort, a date serial threshold intersecting a team list and clearing it, TRIM around punctuation and leading zeroes, and striped table growth under a filter. Renaming Qty to Units updated current-row and whole-column formulas. The total grew from 8 to 15 and returned to 8 after undo. Recheck the outstanding native Office and interactive cases listed by ID.

The integrated editor and workbook regression run passed 123 tests in 11 files. The conditional scale timing case measured 1.6 ms to adjust one change and 119 ms to recompute the full scale on this Mac.

The full pnpm check at 073f720 passed all static checks and 6,625 of 6,626 tests in 516 files. The existing S09 A01 sheet rename test failed for splitText. The destination was compared with the current sheet name even when the same request renamed it. Resolve an explicitly named destination against permanent sheet identity before planning the fields.

The destination fix in 34c03ad passed all 83 rename and workbook authoring tests.

### S2 · SH-22 · 84f3b60 → 3653204

The first SDK call returned cells without filtering. Sheet calculator/filtering.ts now shares predicates between saved shared filters and private read projections. The server binds object cursors to the private criteria. SDK reads paged through East while West returned its own row identities. A live data change updated the results. Worksheet and table XML were unchanged by the reads.

Two account sessions in files-in-our-app.test.ts read the same file over HTTP and MCP. Both saved Mine in the browser. Two steps down from the header reached D7 for East and D8 for West. After reloading the tab and clearing one view, that account reached D6 while the other still reached D8. The selected cell initially remained D5 even when it became hidden. SheetView now moves focus to a visible cell and the same test passed again. Lint and all three type checks passed.

Named editor views are scoped to the tab, user, workbook and sheet. They use session storage and must be reapplied after reload. The editor currently creates a single exact-value predicate. Agents supply the predicates at read time. There is no account-wide synchronisation. Next work on SH-59 inline trends and SH-69 through SH-71 workbook, sheet and range restrictions. Keep release approval and real Office checks open.

### S2 · SH-59

The edit, cell inspector, renderer, editor and workbook writer live under `packages/sheet/src`. See `edits/data/set-sparkline.ts`, `read/cell-reply.ts`, `layout/sparklines.ts`, `editor/sparkline-dialog.tsx` and `file/sparklines.ts`. The optional cell field lives in `packages/core/src/define/fields.ts`. Keeping the binding on explicit object reads restored compatibility with saved replies. The combined edit descriptions in `packages/server/src/actions/takes-in-words.ts` now omit repeated spacing.

The initial test found no authoring edit. The two inline-trends tests under `packages/checks/src/engines` and `beside-chat` cover live shared scales, gaps, zero and span, line and bar variants, XLSX reopen, undo, browser authoring and removal, HTTP object inspection and MCP edits. Seven tests passed with the service suite. Separately, 490 tests passed across eight files including saved histories, operation examples, conflicts and reply budgets. The runs overlap. Native Excel rendering remains unverified. Editing part of a group can split its shared scale. The browser test used a local server announcing the edit.

### S2 · SH-69–71

`packages/sheet/src/edits/sheets/protect-workbook.ts` adds a separate editor-controlled structure policy. Sheet operations, undo steps, snapshots, XLSX I/O, cell inspection and `editor/model-dialogs.tsx` use it. The test initially reported that protectWorkbook was unknown. A protected sheet with an editable destination also accepted a pivot without permission. The common output check in `edits/tables/set-pivot.ts` now consults the destination sheet for each pivot. The permission matrix reproduced the write, then passed after the check was added.

The spreadsheet engine and browser tests named `protection.test.ts` exercise a batch containing both editable and locked cells, copy and fill, save and reopen, tab actions, HTTP and MCP refusals, editor unlock and naming conflicts. Workbook structure is an editing guard. XLSX exports restrict all tab actions when a policy is active. The app retains individual exceptions in its own snapshot. File roles still apply. Per-person range grants, independent desktop Office checks and selection restrictions remain open. Neither new edit was added to the owner-controlled announcement list.

### Verification · c6089bf → 4a4c213

At c6089bf the local packages passed 70 smoke, 21 restore and 5 guide checks. The customer gate passed 6,633 of 6,635 tests across 516 files. C07 in `files-in-our-app.test.ts` timed out after 30 seconds and R07 in `at-rest.test.ts` after 120 seconds. Both passed in a separate single-worker run in 65.13 seconds, with the same timeouts. The recorded gate stays red with 85 proven lines, 71 waiting on Office, 83 waiting on the owner and 2 open.

The inline trend commits span b51544d through 5c5f117. The protection commits span 0c6d68e through 4a4c213. The combined focused run on the candidate passed 516 tests across 10 files in 160.06 seconds including an Excel-managed lock fixture, 13 worksheet action checks, the linked pivot refusal and the browser test. Lint and all three type checks passed. The contract comparison found zero breaking changes and 250 items for review. The 406-row ledger now has one implemented row, 85 partial and 320 unassessed. These are implementation assessments. No release qualification is implied.

### S2 · SH-70 · editor selection

`packages/checks/src/beside-chat/selection-rules.test.ts` reproduced the move from B2 into a locked B3 with only unlocked cells selectable. `packages/sheet/src/editor/sheet-view.ts` now checks selection requests through `selection-rules.ts`. Large rectangular selections count inherited styles and sparse overrides. The browser stayed at B2. With the opposite rule it stayed at C2. Both this test and the structure editor test passed, including mixed selections of 13,000 cells. Initial focus, pointer dragging and changes to the policy during selection still need coverage.

Next continue SH-49 pivot field placement and source-range handling. Keep the remaining S2 gaps on their individual rows.

### S3 and S4 · SH-49 SH-50 SH-52 SH-56

The initial SDK edit refused moveTo as unknown. `packages/sheet/src/edits/tables/set-pivot.ts` now moves a report and its filter links in one operation. `editor/pivot-panel.tsx` supports changing fields, swapping axes by keyboard and dragging a field to a selector. Chrome initially dispatched a mouse press and release without starting a drag. Explicit drag styling in `editor/editor.css` made the same browser interaction work. `packages/checks/src/beside-chat/pivot-placement.test.ts` verifies both axes, overlapping placement, the cleared area, totals after HTTP and MCP moves, a range-based report and a switch from sum to average.

A plain range was originally refused as an unknown table. `model/pivot-source.ts` now resolves a bounded rectangle using permanent row and column keys. `model/pivot-status.ts`, `file/read-pivots.ts`, `file/write-pivots.ts` and `editor/pivot-analysis.tsx` use the same source. The range-pivot and pivot-session engine fixtures cover a shared native cache for two views, no extra Excel table, independent freshness of sum and count, rename, overlap, undo and reimport. Inputs require unique literal text headings. The range limit is 500,000 cells and 100,000 data rows. Outputs are limited to 10,000 cells.

`model/recent-pivots.ts` keeps up to four reports per source sheet. `model/pivot-report.ts` checks the configuration, axes and touched source fields. A changed field rebuilds a report. Partial updates within an affected group remain open. A local timing exercise used 20,000 rows, 20 teams and four quarters, with 15 inspections per state. Median repeated current inspection dropped from 12.00 to 0.07 ms. The first inspection after a source change took 14.65 ms and correctly returned stale. The pivot-refresh test compares 24 seeded edit steps against independent sums and counts and fresh sessions. It also covers recalculated inputs, heading changes, distinct sheets and undo. These local timings are not a release benchmark.

`formulas/lookup/getpivotdata.ts` and `calculator/pivot-value.ts` add field and member reads for the supported single-measure row and column layout. The earlier fixture refused to write the formula. The new one checks subtotals, missing fields, sorting, filter changes, refresh, XLSX reopen, removal and undo. The [Microsoft function reference](https://support.microsoft.com/en-us/excel/functions/getpivotdata-function) describes the argument order and visible-result requirement. Multiple matching reports and arbitrary third-party pivot layouts remain unsupported. No new independent Excel verdict was recorded.

### S3 placement · candidate verification

The integrated focused run passed 1,224 tests in 15 files in 109.84 seconds. It included formula answer sets, public workbook edits, history reopen, service examples and the placement browser workflow. Lint, three type checks and the contract comparison passed with zero breaks and 250 review items. The preceding a62c355 packages passed 70 smoke, 21 restore and 5 guide checks.

### S4 · SH-50 SH-52 SH-53

The timeline test could not find a slider. The two controls in `editor/pivot-analysis.tsx` step through distinct dates from the source with the keyboard. The browser and engine `pivot-dates.test.ts` fixtures apply a window across December 2024 and January 2025. The [Excel date systems](https://support.microsoft.com/en-us/excel/date-systems-in-excel) differ by 1,462 days. Both fixtures returned a total of 24 and a linked count of two, then restored all four rows. The 1904 test also verifies drill-through to C3 and C4. This is an app control. Native Excel timeline export remains open.

The integrated pivot candidate ran `packages/checks/src/engines/{pivot-session,pivot-refresh,pivot-values,range-pivot}.test.ts`, the placement browser, calculator suites, operation catalog, service conflict and history tests. Date controllers were added afterward and passed the separate two-test run. Next qualify SH-36, SH-37, SH-44 and SH-45 against workbook exchange.

### F1 · SH-36 SH-37 SH-44 SH-45

The engine and browser `named-calculations.test.ts` fixtures cover nested LET, MAP, REDUCE and SCAN, function calls after XLSX exchange and a change of input, sheet shadowing, rename, deletion, undo, and iteration settings. Two seven-step cycles returned 1.984375 and 7. The existing loop tests also exercise alternate starting points. The first import test found no SDK method. The browser initially enabled Add for a duplicate.

`sdk/workbook-session.ts` and `read/named-functions.ts` list ordinary visible LAMBDAs and import a chosen definition with a sheet map. The `setName` edit can now refuse creation when a local or workbook name already exists in the requested scope. The Names panel uses it after an inline collision check. The service test refused a case-insensitive duplicate in HTTP and MCP. Editing the existing function changed the calculated result from 20 to 30. In the SDK fixture, the new sheet supplied 17 instead of 5. The result was 25. An extra argument produced #VALUE! and undo restored the preceding definition.

The combined focused run passed 517 tests in 11 files in 79.50 seconds. Types and lint passed. The contract check found zero breaking changes and 251 items requiring review. This import is for two sessions already open through the SDK. It does not recursively import dependencies, copy typed registrations, or support three-dimensional references. Full programmatic import over HTTP and MCP and independent desktop Excel validation remain open.

### F4 · SH-47 workbook sources

At a62c355, before the pivot, name and link changes above and below, `pnpm check` passed 6,671 tests in 521 files in 1,842.3 seconds along with rules, types, lint and known gaps. That result does not replace the customer gate.

The first mapped edit failed on an unknown rangeMap. The sheet edit in `edits/data/set-outside-links.ts` and mapping in `changing/outside-books.ts` now resolve direct external cell references against accessible local sources. The 19 cases in `changing/awkward-cells.test.ts` include a moved rectangle, coverage, conflicting rectangles, unconfirmed and missing values, failed refresh and undo. The focused run passed 513 tests in eight files. In `checks/src/beside-chat/workbook-source.test.ts`, MCP remapped an imported XLSX reference to C6. HTTP read 57 and 58, refreshed after a source edit and MCP read 81 and 82. Types and lint passed. The contract check found zero breaks and 252 review items.

Automatic jobs, mixed external formulas and independent Office validation remain open. Only eligible local artifacts are resolved. There is no external network fetch.

### F4 · SH-47 editor and SDK

The initial SDK test failed because the session had no sources method. The report now uses the same revision and location logic as refresh, with a distinct unconfirmed state for old results or changed labels. See `draw/src/changing/following.ts` and `sheet/src/sdk/workbook-session.ts`. The 17 cases in `checks/src/engines/workbook-session.test.ts` cover a saved snapshot, a missing source, an offline read with unchanged revision and value, refresh from 12 to 28, undo and disposal.

In the editor, the first browser run could not find Add mapping. The new controls in `sheet/src/editor/file-dialogs.tsx` and `raw-edits.ts` share rectangle validation from `changing/outside-books.ts` and the limit in `edits/data/set-outside-links.ts`. The browser and changing tests passed 20 cases across two files. Chrome refused two cells for a single original cell and MCP saw 57 and 58 after the corrected selection. The browser exercised a test server with edits announced locally. No production announcement was changed.

### C1 · SH-60 linear fit and errors

The original setSeries rejected both keys. New inputs in `draw/src/edits/chart/set-series.ts` and `charts/change-look.ts` write native [trendline](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.trendline) and [error bar](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.errorbars) elements through `charts/series-analysis.ts`. The value domain includes interval endpoints in `chart-scales.ts` and `plot-space.ts`. Rendering in `draw-chart.ts` and `draw-axes.ts` keeps the source index through empty observations. The read description and panel live in `chart-says.ts`, `editor/chart-panel/chart-facts.ts` and `series-part.tsx`.

The first reorder kept the old interval sequence. The fixes in `change-data.ts` and `placed-cells.ts` follow point IDs on a reorder or source deletion. New points get zero paired amounts. A repeat fit initially replaced unrelated imported fits and their captions. After the fix, 26 cases in `draw-chart.test.ts` passed including the imported exponential and labelled linear fits, geometry, missing points, unsupported series and clearing. The combined panel and rendering run before that last regression passed 35 cases. The first catalog run measured 46,030 against the 46,000 limit. Shorter series descriptions restored the check, with all 44 cases in that run passing.

In `checks/src/beside-chat/chart-analysis.test.ts`, a double click opened the chart in Chrome. The editor refused incomplete pairs and saved valid ones. The downloaded spreadsheet contained the native trendline and custom amounts. MCP changed these to 7 percent and HTTP cleared both settings. This was a local announced test server. Desktop Office results are pending. The fit is linear and supports unstacked ordinary series and scatter plots. The errors are numeric amounts along the value axis. Source-cell ranges, other error models, prediction intervals and non-linear fit editing remain open. An imported error type that cannot be drawn is reported in the preview.

The SDK case in `checks/src/engines/chart-analysis.test.ts` checks that a rejected pair leaves the original XML untouched, undo and redo recover the exact chart XML and the edited XLSX can be reopened. A broad run passed 264 of 265 tests during the change to imported trends. With the fix and the SDK case, the repeat passed 266 of 266 across 25 files in 163.60 seconds. The three type checks and lint passed. The contract check identified zero breaking changes and 267 review items.

### C2 · SH-58 sample distributions

The pure SDK entry point `distributionOf` in `draw/src/charts/distribution.ts` and `draw/src/public.ts` takes an unsorted sample, numeric bin count or explicit upper bounds, and a median inclusion rule. It reports excluded observations, interval counts, stable cumulative shares, quartiles, whiskers and outliers. The independent scan in `distribution.test.ts` compares every interval for 80 sparse inputs. Other vectors cover duplicate endpoints, signed data, a singleton, invalid limits and odd-sized samples under both quartile policies.

The shared path in `draw/src/changing/charts-made.ts` and `edits/chart/add-chart.ts` turns a single local sample into a native column or combination chart. Sheet controls in `editor/further-dialogs.tsx` and `raw-edits.ts` label the snapshot and reject invalid limits. The first Chrome test could not select Histogram. With that control, `checks/src/beside-chat/distribution.test.ts` exported counts of 2, 1 and 3. MCP added a Pareto snapshot. Editing the sample through HTTP left both exports unchanged. A separate slide test checks counts 5, 4 and 3 and cumulative percentages 41.7, 75 and 100. The first spacing test found a 50 percent column gap. Histograms now use zero gap.

Snapshots deliberately keep the calculated counts, with no source link. Full live updates, categorical Pareto thresholds in CP04, a true box plot, native chart extensions and desktop verification remain open. Next work on SH-58 and CP04 should track identity when categories change order.

The repeated distribution suite passed 52 cases across six files in 48.27 seconds. Lint and all three type targets passed. The contract reported zero breaking changes and 277 items requiring review.

### Release check · 3635c4d

The customer run passed 6,687 of 6,688 tests across 530 files. N22 failed again in the isolated public workbook check. The Apache POI fixture 54436.xlsx stored 3 in A14, but the new GETPIVOTDATA path classified the result as saved. This is a single-axis native pivot. No expected answers or exceptions were changed. The release record shows 86 proven, one open, 70 awaiting Office and 84 awaiting owner review. The packages at this revision passed 70 smoke, 21 restore and 5 guide cases.

### N22 · SH-49 imported single-axis reports · 2cc0b74 → 5b2c50f

The root cause was the difference between SDK-owned two-axis tables and preserved Excel tables. The latter have no editable pivot model. In the new `checks/src/engines/pivot-values.test.ts` case, all five fresh formulas had no calculated answer. The reader in `sheet/src/file/read-pivots.ts` now recognizes an unambiguous two-column layout from the workbook relationship, field definitions and visible row items. The metadata in `model/sheet-parts.ts` leaves the foreign parts intact. The evaluator in `calculator/pivot-value.ts` checks the report shape, caption, field and visible member and reads the displayed cell. The stored Office cache remains under Excel's control. Other foreign layouts still need Office.

The same public Apache POI and Open XML SDK checks passed. The five new answers were 12, 15, two reference errors and 3 after both SDK and XLSX reopening. The final focused run passed 44 cases across six files in 6.45 seconds. Lint and types passed. The contract review has 278 items and zero breaking changes. No reference answer, timeout or approval file changed.

### CP04 · SL-32, SL-33, SH-55 · Ranked amounts

The original categorical input failed with an unknown Pareto option. Draw now handles ranking in `charts/pareto.ts`, records the definition in `memory.ts` and reads it on reopening. Chart creation, `setChartData` and `linked-charts.ts` use the same ranking. Decks accepts pasted data in the chart dialog. This feature is separate from the binned snapshots in Sheets.

In `pareto.test.ts` the sorted amounts 5, 3 and 2 gave 50%, 80% and 100%. Changing amounts to 6, 2 and 2 moved the formatted category. The browser case checked the editor and native PPTX parts. The server case `linked-pareto.test.ts` exercised HTTP, MCP, refresh, invalid input and undo. The wider run passed 239 tests across 27 files. Contract comparison found zero breaks and 281 changes awaiting review. An Office edit of the embedded workbook does not recompute ranks. Changing the threshold requires recreating the chart. PowerPoint return and desktop validation remain open.

### Customer gate · 5b2c50f

All 6,701 tests in 534 files passed with four workers, including the N22 public workbook check. The release command exited 3. Of 241 capabilities, 86 were proven, 71 still needed desktop Office and 84 needed owner review. No test lines were open. The eight local packages passed 70 smoke, 21 restore and five guide checks. These results precede the changes to ranked categories and chart selection. The separate saved Excel formula comparisons and the expanded feature ledger still apply.

### DC04 · SL-32 and SH-55 · Chart selection

The drawing test found no selection regions. Sheets also chose the first point for a double-click on the second. Draw now exposes point keys, series identities, axis and geometry in `charts/chart-targets.ts` and `draw-chart.ts`. The regions come from the same layout used for bars, lines, areas, dots, bubbles and sectors. The Decks page and pointer and the Sheets drawing cache and pointer resolve local coordinates before opening the shared panel. `chart-facts.ts` reads the full category list. Point 201 was previously lost at the agent preview limit.

The six-file run passed 40 tests. `draw-chart.test.ts` checked painted rectangles, axes, dot overlap and ring centres. `chart-facts.test.ts` verified point 201. In `beside-chat/chart-targets.test.ts`, Chrome located the painted orange bar on each editor canvas. The test double-clicked it and edited its label, then checked the second point of the Cost series in native XLSX and PPTX XML. Local types and lint passed. These cases cover ordinary marks. Labels, scales, multi-selection and native Office editing remain unverified. Next, add keyboard navigation between related marks and visual feedback on both canvases.

### Chart interaction and chat · SH-55, SL-32

Both editors initially kept the second point active after a request to move left. The shared chart panel now has `chart-focus.ts` and both editors route Option or Alt plus arrows to adjacent points and series. The selected region is painted using the chart's local transform. The browser test uses the bar colour in the rendered canvas, changes the selection with keys and verifies the target of a native point label. Multiple selected marks, free label placement and scale selection remain open.

The responses schema previously rejected a chart in a slide or workbook. In `app/src/server`, `openai-chat.ts` validates literal series and turns charts into native edits. The server binds an OpenAI transport to its private key. The test site supplies synthetic Responses API replies at that same boundary. `selection-chat.ts` and `example-agent.ts` use existing request, seen and revision checks. The named spreadsheet chart failed when requested as cell content. The server now reads its unique drawing outline, resolves the internal ID and permits a plain title. The selected chart preview is bounded. The user authorizes each selection turn.

The 12-file run passed 88 tests. `checks/src/beside-chat/chart-creation.test.ts` drove Chrome through both downloads, a slide chart title edit, an unchanged read of a spreadsheet chart, a title edit and undo. The other slide's text and the other file's new title were absent from the respective selected prompts. These are synthetic model replies with a real local server. The live model has not been retested with the expanded schema. Creation covers one category chart per workbook and text or category chart slides. Chat edits of chart data, styling, links and other selected objects remain incomplete.

### F2 · SH-42 · Twenty additional finance functions

The first 14 names failed 16 tests. After registration, 714 calculator tests passed. The last six failed eight tests across the focused runs. A terminal depreciation installment repeated in the next period. A separate wire test found a one-unit floating-point difference for a fractional dollar quote. The quote conversion now rounds its scaled numerator to spreadsheet precision. The declining-balance method stops after the terminal installment. Iteration charges the calculation budget.

The function registry in `sheet/src/calculator/finance.ts` now includes all twenty names in Appendix B. Each implementation is in `sheet/src/formulas/finance`. Shared term, coupon, fractional-price and depreciation calculations live in `sheet/src/values`. The editor lists arguments in `editor/function-help.data.ts`. The 97 LibreOffice cases in `finance-examples.data.ts` were calculated from synthetic XLSX data. First irregular coupon results use separate published examples and zero-yield cash flows. In the final focused run, 820 tests passed in seven files. `checks/src/server/investment-functions.test.ts` took all twenty through a typed SDK export, server import, MCP fetch and change, HTTP fetch and download and local reimport. Its follow-up undo case also passed.

Microsoft references for [first coupon prices](https://support.microsoft.com/en-au/excel/functions/oddfprice-function), [first coupon yields](https://support.microsoft.com/en-us/excel/functions/oddfyield-function), [last coupon yields](https://support.microsoft.com/en-us/excel/functions/oddlyield-function), [declining depreciation](https://support.microsoft.com/en-us/excel/functions/amordegrc-function), [variable rate schedules](https://support.microsoft.com/en-us/excel/functions/fvschedule-function) and [fractional quotes](https://support.microsoft.com/en-us/excel/functions/dollarde-function) informed validation.

No new desktop Excel evidence is implied. The earlier Mac workbook still matches 15,752 of 15,756 calls and lacks these twenty names. DATEDIF, XIRR, TREND and CONCAT remain open. Replacing the DATEDIF start-year rule with the last anniversary would fix one case and introduce three other mismatches in the same fixture. Keep that change out. The next comparison needs month-end coupon conventions, actual/actual odd periods, longer Treasury bills, irregular first coupons and depreciation after nominal life. LibreOffice returned errors on the first coupon examples. It also ignored text in a variable-rate schedule, unlike the documented Excel error.

### F2 and N22 · Independent comparisons

The synthetic workbook in `.local/verification/finance-grid.xlsx` has 60 calls for each of the 20 functions. The local SDK created, exported and reopened all 1,200 values without a change in 922 ms on this Mac. The workbook is 47,450 bytes. A plain conversion in LibreOffice reused saved values. After removing all 1,200 formula caches in a separate copy and forcing an independent calculation, 949 results matched within a relative or absolute tolerance of 1e-9. LibreOffice returned errors on all 120 ODDFPRICE and ODDFYIELD trials. There were 131 numerical differences.

| Functions | Differences | What needs verification in Excel |
| --- | ---: | --- |
| TBILLEQ | 54 | Calendar days versus 30/360, especially the longer bills. See the [Microsoft calculation](https://support.microsoft.com/en-us/excel/functions/tbilleq-function). |
| ACCRINTM, INTRATE, RECEIVED, PRICEDISC | 10 each | Multiyear actual/actual and month ends |
| ODDLPRICE, ODDLYIELD | 18 each | Fractional coupon periods, month ends and leap years |
| AMORDEGRC | 1 | Period 5 for an asset with a nominal life of four years |

The public comparison `node packages/checks/run/functions-public.mjs` examined 709 Excel-saved workbooks. It found zero unexplained differences but failed the minimum sample gate for 55 names. The list comprises the 20 new finance functions, CONVERT and 25 complex-number functions, AREAS, FORMULATEXT, GETPIVOTDATA, CHOOSECOLS, CHOOSEROWS, WRAPCOLS, WRAPROWS, EXPAND and RANDARRAY. No saved formula answers or thresholds changed. Desktop checks must use an independently recalculated file, with each disagreement assessed before adding evidence.

## Build evidence before the finance promotion

At 4e13584 all 6,711 tests in 539 files passed in 2,054 seconds with rules, types, lint and known gap checks. Eight local archives passed consumer checks and the application passed 70 smoke, 21 restore and five guide checks. Later chart selection, chat and finance work has separate focused evidence. Keep customer distribution on hold. See the 4e13584 logs in .local/verification.
