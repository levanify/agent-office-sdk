# Expanded verification record

Customer distribution is on hold. The [standard](standard.md) and [specification index](specifications.json) govern the expanded release. The original [CSV](baseline.csv) remains a static assessment of e70b653. The [implementation diary](progress.csv) and [chart audit](charts.csv) are preserved through a80a2ab. The original 241-capability release process retains its independent human decisions.

## Evidence ledger

Use the ID in [claims](claims.json) to find implementation files, case titles, test files, surfaces, hashes and receipts. The live report in `.local/factory/expanded.json` lists every ID and the missing requirements for that candidate. `bun run ready customers --all` lists remaining IDs even when the last full run belongs to an earlier build. Lack of a mapping means the work still needs assessment. A partial mapping identifies available behavior and leaves unresolved obligations visible.

| Scope | Inventory | Interpretation |
| --- | ---: | --- |
| Benchmark and additional | 281 + 125 | 210 partial IDs on the round 16 candidate. See the [dashboard](../coordination/dashboard.md) for branch-specific work. |
| Extensions | 36 | Independent obligations under the original product IDs. |
| Shared groups | 15 | GROUP-U01 through GROUP-U15 avoid collisions with the original test prefixes. |
| Formula names | 529 | Original 237, unmatched 291 and QUERY. Comparisons use the reference identifiers with underscores. |
| Plot entries | 43 | B01 through B43. Each variant has a separate entry. |
| Chart tasks and controls | 72 | Includes TC, CP and DC rows, link, refresh and interoperability requirements. |
| Add-in and companion | 49 | Host workflows, commands, prototypes and XL01 through XL07. |
| Registered edits | 243 | Spreadsheet 76, document 58, deck 55, board 33, records 19 and PDF 2. All have named cases. |
| Lifecycle | 14 | Session joined the original 13 actions. Input and output schemas are fingerprinted. |
| Local SDK sessions and font measurement | 3 | SDK-LOCAL-EVENTS, SDK-LOCAL-BATCH and DRAW-FONT-METRICS track focused corrections separately from their parents. |
| Formula discovery and entry | 3 | SDK-FORMULAS, EDITOR-FORMULAS and EDITOR-FORMULA-CARET link the catalog, editor and focus restoration. |
| Blocked arrays | 1 | XLSX-SPILL-ERROR tracks native value metadata and dimensions under SH-38 and SH-39. |
| Other | 78 | 60 work packages, six route contracts, four chat workflows and eight reliability gates. |

## Reproduction and evidence

At 4e13584 the full check passed 6,711 cases in 539 files. The a80a2ab candidate passed rules, types, lint and gap checks. Its full run passed 6,738 of 6,739 cases in 542 files. Chart creation timed out waiting for Quarterly sales. The same test failed again on its own. A local trace showed the access choice applied while the selected address was Sheet1!A1. Selection then changed to Sheet1!Chart 1 and reset the choice. The synthetic model received an ordinary chat request without selection access. At 17be92b a new assertion reproduced the actual cell address. At 49ce043 the browser waits for the chart label and asserts the address and permission before sending. The original timeout and expected answer are unchanged.

The a80a2ab and 5473461 local builds each packed eight packages and an arm64 bundle. The independent consumer passed. The smoke, restore and guide runs passed 70, 21 and five checks respectively. The app returned HTTP 200 on restart. These packaging results do not qualify later builds.

The factory tests cover unknown and duplicate specifications, missing cases, linked test discovery, changed digests, duplicate runtime matches, missing surfaces, lost history, dependency cycles, command registration drift and premature promotion. The original lint examples exposed acceptance of mispositioned prefixes and malformed markers. A single-letter formula fixture caught replacement of the N in N05 while resolving a generated name. All 19 focused factory cases passed. The initial edit comparison found 169 directly named cases. The other 20 now check serialized replay, reopening, undo and a second replay on 20 real command fixtures. All 20 passed.

At 2d1793f the workbook engine returned missing values for both Unicode functions and the SDK and server refused the formulas. At c0051d9 the scalar and workbook checks passed. The first independent fixture used 13 scalar values in a Calc workbook and 13 corresponding text values. Isolated surrogate inputs and zero differ between Calc and the documented Excel results. The server exercise used both directions between HTTP and MCP, a denied write, an unrelated organization, a retry and a stale update. The measured combined batch passed 1,320 tests in 20 files before the 20 additional command cases. At 5473461 the registry held 492 partial mappings and 976 case links.

## Holds and next work

The [earlier calculations](README.md) still require the native sample gate and independent confirmation of DATEDIF, XIRR, TREND and CONCAT. Preserve the 251 open finance comparisons and the desktop pivot save and reopen hold. The last original customer exercise with results for 5b2c50f showed 71 Office and 84 owner decisions pending. Do not transfer those results to a different build. No new judgments, expected Office answers, response contracts or performance thresholds changed.

Continue the partial K1 through K4 SDK and client review and check SH-57 onward against the full acceptance scenarios. Retain missing red history explicitly. For calculation, check every remaining unregistered identifier and confirm native samples for the new names. Cross-host behavior, supported clients, independent comparisons, coverage of all control variants, service capacity and recovery remain release conditions. The full plan remains in scope.

## Subsequent local verification

The array extensions first failed all four checks. The server refused FLATTEN and the engine returned no results for clipped or row-major ranges. The earlier lint rule also could not retain the underscore in ARRAY_CONSTRAIN. Files under formulas/extensions use hyphens for underscores and the existing Excel folders still map hyphens to dots. All 455 rule examples passed. The 748-case check exercised formula references, obstruction recovery, mixed arguments, HTTP, MCP, export, re-import and undo. These two functions are extensions. A successful import into this engine does not establish that Excel calculates them.

TIMEVALUE first produced missing values in two calculator cases. The SDK refused the formula. The implementation shares the date parser and keeps clock precision separate from the day serial. All 735 tests in the focused run passed, including reopening, undo and redo.

The R1 through R4 verification batch passed 76 tests in eight files. Twenty direct links cover stale approval, dependency depth, range size, continuation, presentation differences and multi-file review. The historic failure and repair commits are listed in the [run log](README.md). These earlier cases predate the new receipt format, so their first-failure status remains open. Before promoting a review workflow, verify its full cross-client behavior, including retry, revoked access and changed revisions.

The first R1 through R4 batch recorded 499 partial claims with 1,007 case links. At that point 932 entries were unassessed and all 1,431 were on hold. Counts across focused runs overlap. Keep each run separate.

## Retrospective review and release corrections

On 5473461 the full check passed rules, types, lint and known gaps. During font setup a detached table stopped one suite. The run passed 6,775 of 6,784 tests in 549 files and skipped nine. Its expanded check rejected the interrupted run.

Three additional WORK-R4 cases passed on existing behavior. One retry yielded one change with one undo across three files. A revoked grant invalidated a review without committing any file. HTTP and MCP agreed on both other files and the single conflict. These are retrospective cases.

At 5d5672b a workbook subscriber observed revisions 3, 2, 1, a document reported disposal before its edit and a deck delivered 2 before 1. The fix at 3bd17fa queues notifications with the listeners present at commit. All 47 tests in the local session and draft batch passed.

At 1a61ea5 the factory accepted a cached report for another revision and a run with a failed teardown. The fix at e7f5c00 binds reports to the current revision, retires prior evidence on a rerun and replaces the receipt atomically. All 29 focused factory cases passed, including normal failed assertions and a successful run.

At 737bb24 growing WebAssembly memory between font table lookups detached a borrowed view. The fix at af15533 finishes reading each table before asking for the next. All 20 tests in four files passed, including the affected suite and comparisons with three bundled fonts.

The register at 8ff8c5a contained 501 partial claims, 1,014 linked cases and 932 unassessed entries. All 1,433 entries are on hold. Each case link names a capability and test, so the link count is not a count of unique tests. The local report lists outstanding IDs individually.


## Local SDK and formula verification

On da80872 the full check passed rules, types, lint and gap checks. It passed 6,804 of 6,805 cases. The hidden-tab case recorded 788.7 ms of work per second with zero draws. All seven checks passed in the separate rerun with 0.9 ms per second and no hidden draws. The original limit remains below 5 ms. The isolated run cannot establish the cause of the spike. The local Apple silicon package passed its consumer run, 70 smoke checks, 21 restore checks and five guide checks.

The service refused 1,001 edits while the local SDK committed them. The SDK now checks the same batch schema. Hosts can use editAt to require the revision they inspected. The focused 27-case run included 1,000 accepted edits, one undo, a stale retry, an invalid member, redo after refusal, disposal, reopening and both agent transports.

All 14 engineering conversions failed on missing results and the SDK and server refused the new formulas. A synthetic workbook evaluated in LibreOffice matched 215 of 215 expected values after using the Office compatibility prefix on BASE and DECIMAL. The 753 focused tests included each signed format, invalid digits, output widths, error propagation, XLSX reopening, undo, redo and retries between HTTP and MCP. Native Excel and browser qualification are outstanding.

The factory now separates passing linked tests from complete coverage and reports the missing stages and children of each ID. It rejected an unsuccessful report after a valid structural audit. The 32 focused factory cases passed. The command map attaches 123 registered edits to 114 product features through 191 dependencies. These associations cannot award a passing result to the parent.

The SH-01 and SH-02 worksheet cases passed. They exercised reference updates, retained handles, removal, reopening and undo. All 45 tests in the pivot batch passed, including independent regrouping after seeded changes, shared caches, drill-through, linked filtering, date buckets and agent operations. Eighteen cases were linked to seven feature IDs. The desktop Excel validation hold remains.

An initial SDK and browser review ran all 56 cases successfully but teardown of the embedded chat timed out. The complete rerun passed including teardown at the unchanged limit. The mapped cases cover local sessions, provider discovery, workspace mounting, keyboard behavior and a narrow host. Remote SDK lifecycle, extension registration, localization, assistive technology and mobile work remain open.

At a1a92d2 the register had 529 partial mappings with 1,112 case links. Of the 1,434 entries, 905 are unassessed. All are on hold. There are 313 partial formula mappings out of 529. Use the per-ID JSON report for the missing surfaces, evidence and dependencies. Next check the remaining K1 host and service operations, K2 provider negotiation and implementation gaps under each partially mapped product ID. Keep the native sample and owner gates independent.

## Discovery, editing and spreadsheet review

At a1a92d2 the full development check passed all 6,844 tests in 563 files in 1,024.9 seconds, including the hidden-tab case at its original budget. The earlier 9d788dc build produced eight package archives and the arm64 bundle. Consumer, 70 smoke, 21 restore and five guide checks passed.

The catalog had no public formula listing and the factory could miss unclaimed registrations. The 11-case focused rerun passed after 8a7bb97. It covered all 313 installed names, SDK syntax, HTTP and MCP pages, denial, invalidated cursors, a real formula write, undo and XLSX reopening.

The picker omitted 11 of the 313 installed calculations. After adding help, a browser inserted the arguments before the formula. When focus returned from the modal, the selection moved from 12 to 0. The SUM keyboard case independently reproduced the fault. Restoring the draft selection after focus fixed it. All nine focused tests passed including calculated values 42 for SUM and 12 and 22 for the two CHOOSECOLS results after undo and redo.

The SH-03 through SH-30 review ran 60 cases in five files. The mappings cover parts of each scenario. For example SH-08 has relative fill evidence and still needs the month transition. SH-14 has picture replacement evidence and still needs sorting with attached images. SH-17 has exported indicator and rendering checks and still needs comparison of thresholds. Missing historical failures remain missing.

Two factory cases reproduced incomplete capability references and a legacy skip escaping the development audit. All 26 focused expanded checks passed after the correction. At b6ee0d1 the structural report listed 560 partial mappings with 1,150 case links and 877 unassessed entries. All 1,437 entries remain on hold. The original audit ratings remain unchanged.

## Spreadsheet calculation and export review

At b6ee0d1 the full run passed 6,852 of 6,853 cases. V11 identified the optional-argument suffix expression in the new formula catalog. Formatting now removes one or two characters according to the declared function argument grammar. The unchanged V11 and both discovery cases passed after the change. The earlier package exercise passed the independent consumer, 70 smoke, 21 restore and five guide checks.

The packaged consumer found a blocked SEQUENCE reopening as #VALUE!. The generic writer had retained the compatibility value but discarded the rich error. N12 reproduced the loss before the fix. Another test changed the requested array height without changing its formula and caught an old row offset of two instead of five. The amended writer preserves both offsets, shares equal records, and retains other metadata. The focused run passed 97 cases. A copy of the saved Excel fixture retained two structures, four rich values and their original metadata paths after appending a blocked array and reopening through the SDK.

Excel 16.118 opened the synthetic spill workbook via macOS and returned the two SEQUENCE formulas and control values 42, 99 and 8. Its automation interface returned missing values at the two error cells. The attempted save did not write the control change to disk. There is no native round-trip approval. Keep the Excel, pivot and owner holds.

The review through SH-48 passed 50 cases in the calculation and transport batch and 656 in the reference batch. The batches overlap. The evidence covers hidden inputs, date rollover, duplicate and missing keys, filtered areas, query grouping, named functions, fixed regions, iteration, tracing and links at the listed case scope. Original tests predate many specifications. No historical red result was inferred. The register has 579 partial mappings, 1,180 links and 859 unassessed entries, with all 1,438 entries on hold.

## Integrated development review through 7d884261

The structural audit found no errors across 1,447 IDs. The [claims](claims.json) link 1,449 case and capability pairs. They do not imply 1,449 distinct tests. All 406 original audit rows remain on hold. Direct partial rows are SH-01 through SH-56, SH-61, SH-65, SH-69 through SH-71, DO-01, DO-18, SL-32, BO-01, BO-02, BO-06, BO-26, BO-43, RT-01, RT-41, RT-50 and RT-51. Native receipts cover narrow comparisons for 38 IDs. The historical audit and reference results are unchanged.

| Scope | Reproduction and focused verification |
| --- | --- |
| Board, table and factory | Six failing cases exposed invalid Unicode acceptance, missing command families and missing test aliases. After correction 57 checks passed. The new engines are local, with public transports and editor integration outstanding. |
| [Local SDK policy](local-write-guard.md) | The host policy was ignored. Rolling back a workbook also left the dirty flag or new styles. Twelve red cases at b5244fc4, then 88 passes across 17 files. Saved bytes matched after invalid and denied batches. |
| Platform | 169 checks passed including provider recovery, contract compatibility and both prior server failures. The saved Excel note reopened at B3. |
| [Chart commands](cross-host-charts.md) | 269 checks passed in 19 files. All twelve supplemental cross-host cases failed on the earlier implementation and passed after integration. Reviewed the optional category IDs, per-line gaps, slice pin, bubble scale, size encoding and closed hole inputs across the three file types. Office has a documented 1% fallback for a zero hole. |
| Office companions | All 49 focused cases passed in 20 files with clean package lint. Sixteen prior red receipts remain historical after test file changes. Current proofs match the current test bytes. Simulated Excel and PowerPoint behavior, local previews and browser tests leave installation, authenticated publication and live native validation open. |

These are overlapping focused checks. The latest integrated customer release, performance and package runs are still pending. Previous Office differences, installation requirements and owner review holds remain in force.

## 20 December · aa169d21

The structural check found zero errors across 1,447 entries. The registry holds 1,758 links between capabilities and cases. There are 727 partial claims and 720 unassessed entries. All remain on hold. The 406 product rows are a subset. The [dashboard](../coordination/dashboard.md) retains their separate counts.

| Subject | Reproduction and verification |
| --- | --- |
| Sheets | The final preimplementation replay at c9213be4 reproduced 44 failing comparisons including the six additional counting cases beyond the initial 38. Integration through 58400727 passed 905 tests in 50 files, types and lint. The 57 units include 56 additional formula names and WORK-F1. |
| Excel | Compared all 288 synthetic counting expressions, including the two future-function prefixes, against Excel for Mac 16.118 saves. The cached numbers and errors matched the SDK and its XLSX reopen exactly. There are 2,089 retained observations across 44 limited native receipts. AMORDEGRC, ODDLPRICE and ODDLYIELD differences remain unresolved. |
| M04 | Four tests at 37d33607 reproduced matching summaries with incorrect or missing raw results. The additional revision and reason-code checks at 91ed6b5d failed before correction. All 15 focused checks then passed. Five route contracts incorrectly inherited edit semantics. After two failures at eb97748d the corrected route policies passed 39 related checks. |
| T18 and T20 | The full c154ce95 run failed at 46,727 spreadsheet characters against a strict 46,000 limit. Both the budget and grammar cases failed at 90f41ca9. The multi-edit type descriptions now use int, text and bool. The single-edit wording and all constraints stay intact. All 15 focused cases passed. The same ten catalog and reply cases passed after exposing concrete case names to the factory. |
| K21 and XL07 | K21 omitted MJS and then detected a disallowed config import after including the file. Directly exporting the configuration function passed 470 rule examples and four add-in checks including both manifests. |
| Platform and Office | All 71 tests in 18 files passed after integrating provider validation, client identity checks during delayed responses and source-specific Pareto selection. These tests use synthetic data and simulated Office interactions. |

Next verify the committed checkout with the complete suite. Review the pending document, board, record, chart, formula and companion submissions independently and preserve pending Office, performance and owner decisions.

## 20 December · b824843a

Since `68a0dd29` the number of roadmap IDs with partial evidence rose from 62 to 73. The broader registry moved from 589 to 727 partial claims and from 1,219 to 1,765 case links. The new claims cover 56 formulas, 49 Office host units, 11 product rows, nine commands, eight chart units, three lifecycle units, one work item and one route. Host tests use simulated environments. The 44 limited native receipts cover 2,089 comparisons. All 1,447 entries passed structural validation and remain on release hold.

| Scope | Result and remaining work |
| --- | --- |
| Full run at `894beca7` | 673 of 675 files and 7,209 of 7,211 tests passed. N22 and H11 failed. The build configuration also failed lint. |
| N22 and SH-39 | Two cases failed at `c9bea866` on uncached formulas. The corrected generation-specific calculation passed 718 focused cases in ten files including both public workbook sets. Retrospective replay at `0af2053b` failed on the quarter-turn residual of a dynamic spill. The identical test and ten other spill tests passed on the corrected calculator. |
| K21 and XL07 | Restored typed Vite configuration while limiting the import to the build configuration. All 471 rule examples and four Office checks passed. Changed-file lint and the engine, browser and server type checks passed. |
| H11 and OFFICE-1 | Undo changed the native chart cache in 47813.xlsx. Four focused chart cases initially passed on the separate chart branch, but a worksheet difference remained. After merging the generation fix, all five focused cases and the 80-chain replay passed on that branch, including after removing the extra recalculation at export. |

At `1528352a` the two original failing files passed together. All three cases passed in 77.45 seconds including the 80 H11 edit chains and both N22 workbook collections. No additional cache logic was required on main. Rerun the full suite after integration. Keep the Office, performance, and owner holds in place.


## 20 December · e870ec78

The merge includes DO-01 through DO-08, DO-18, DO-22, DO-48, DO-60 and PD-01 through PD-06. DO-01 and DO-18 already had partial evidence. The new PDF command registrations bring the expanded inventory to 1,449 entries. Of these, 745 have partial evidence, 704 are unassessed and none are ready. The 406 roadmap entries include 89 with partial evidence. Since `68a0dd29`, the number of links from cases to capabilities rose from 1,219 to 1,822.

| Area | Evidence and limits |
| --- | --- |
| Documents | The document and PDF integration run passed 153 tests in 30 files. The separate command replay at `8b145b22` incorrectly committed an invalid batch as revision 2. The identical test passed on the corrected code, including undo, redo and DOCX reopen. Twelve reviewed document request schemas now include optional language or paragraph controls. Proofreading depends on a host provider. |
| PDF | The initial catalog examples both failed at `bbbc25f6`. The link case then exposed an outline ordering restriction. At `0f91bc9b` the writer refused interleaved objects and the reader accepted an overlapping free record. Five cases passed after preserving live object numbers and rebuilding the free list. Poppler read two pages in each file. Apple PDFKit independently found the original bookmark on page 1, no bookmark after removal, and the new bookmark on page 2. The link moved from page 2 to page 1 only on request. These observations cover three synthetic files. The local reader supports a limited classic PDF subset, with hosted access and broader viewer verification still open. |
| Combined | 873 focused tests passed in 42 files on the merged tree. The structural check passed. A complete development run and the separate release checks are still required. |

## Round 16 combined verification

The [six submitted revisions](../coordination/round-16.json) are ancestors of `4b83737b`. Structural validation found zero errors across 1,492 IDs. The ledger retains 3,018 links for 1,039 partial records, including 483 formula names. The benchmark and additional groups contribute 172 and 38 partial roadmap rows respectively. The remaining 196 rows have specifications without an assessed implementation. The dashboard counts automated results only from a successful full run.

The first combined selection passed 2,032 of 2,044 tests. An outline response mismatch affected eleven cases. A generation-specific empty sample affected the workbook comparison. The [regression contract](integration-round-16.md) covers both fixes and the shared PDF object representation. The follow-up passed 104 tests across 28 files. The prior main run also exposed fixture collection and a transport identifier collision in the privacy check. Both were reproduced and repaired with the original hidden value retained.

A retrospective replay against the common pre-merge main failed all 43 new [board and record command cases](command-replay.md) and all 15 additional formula, document and chart cases. All passed on the candidate. This is retrospective integration evidence. It does not establish test-first chronology on the original workstream branches. An additional 29 retained cases passed, including the original chart comparison and the aligned variant.

At `ae581ae7` the SDK replayed 799 comparisons across 26 affected IDs against retained Excel results. It verified the formula values before and after XLSX reopening and inspected the moved note in the Excel-saved workbook. The original references and previous receipts remain in the repository. No new native application trials are claimed. Development checks, native qualification and release approval remain separate.

The complete development check at `21dd687e` passed rules, types, lint and the known-gap check. It passed 7,991 of 8,000 tests in 911 files. The nine failures blocked promotion. Two involved the isolated runner's temporary folder, which must sit outside the checkout for the invented-file checks. The remaining failures involved quoted headings, tab discriminators, command discovery, table identities and the spreadsheet catalog budget. All 166 focused checks across 18 files passed after correction. At `f5439304` structural validation passed with 3,021 links. The combined and main checks still require separate complete results.

Both complete development checks passed on `3d47d81c67543302c08b29ca29452f164d405720`. The integration branch passed before the local fast-forward from `fbf66b72`. The clean main checkout then independently passed all 8,002 tests in 913 files. Both runs passed the rules, strict types, lint, known gaps and expanded checks with zero errors. The [case inventory](test-inventory.json) matches both runs, including repeated registrations. The 1,492 expanded entries remain on release hold. Of the 406 roadmap entries, 210 have partial implementation evidence, 196 still need assessment and none meet every release requirement. The [runtime qualification](bun-migration.md) starts after this verification.
