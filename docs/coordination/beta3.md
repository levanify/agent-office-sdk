# Beta validation round 3

All eight assignments used verified local main `0abfedf5648ca9114e1168ca84146593b26a7472`. Both round 2 development checks passed 8,300 cases in 1,048 files. All 21 performance cases passed. The customer check held the release. All 241 original IDs had passing cases, with 83 proven, four open for technical evidence, 71 waiting first for Office and 83 waiting first for owner review. Some requirements overlap. Of 210 active roadmap IDs only DO-16 qualified at that revision.

## Integration register

| Workstream | Submission | Comparison or repair | Limit |
| --- | --- | --- | --- |
| Original runtime evidence | 529873a2 | [N15](../coverage/engine-identity-review.md) compared 17,413 answers per available runtime | Safari itself remains unverified |
| Independent onboarding | guide trial on 0abfedf5, coordinator f9a95539 | [T10](../coverage/guide-archives.md) from an empty project, own sign-in, working budget and persisted total, exact guide checks for WORK-G1 and WORK-H4 | Repeat on release candidate and retain unit 5.6 owner gate |
| Formula comparisons | 5d4a098f | [FN-DGET and N05](../coverage/dget-source.md) corrected literal tilde comparisons. The 91 displayed Excel values and 163 original answers matched the source replay | Standard conversion still loses three field names. Preserve the original comparison and all saved answers |
| Document editor | 5124a7ce | [DO-10](../coverage/code-sample.md) code sample entry, 24 client observations, Word save and reopen, no dropped frames in 300 intervals | Without visible tokens the editor reopens a sample as plain text |
| Boards | 2e8d05ac, coordinator b1da4320 | [BO-01](../coverage/board-viewport.md) viewer discovery through outline, distant regions, independent geometry and SVG, 42 client observations and no dropped frames in 300 intervals | Requires the Board provider. SVG verifies the view. No Office camera conversion |
| Tables | 3c017b53 | [RT-01 and CMD-RECORDS-CREATE-TABLE](../coverage/contact-export.md) lossless downloads, original attachments, checks across three clients | Opt-in flat contacts. Continue with editing, browser, native and performance coverage |
| Spreadsheet notes | 3c99c99f, aaf756ab, fe37d722 | [SH-65 and CMD-SPREADSHEET-SET-NOTE](../coverage/plain-note.md) preserve real notes and distinguish discussion fallback text after a Calc save | A fresh Excel inspection and save are outstanding |
| Agent and editor | 4578198d, a4a282ac | [SH-65 and CMD-SPREADSHEET-SET-NOTE](../coverage/note-workflows.md) shared installed client, HTTP and MCP, role and persistence tests | All 69 observations matched on repeat. Native Excel remains separate |

## Evidence and remaining gates

At `aaf756ab` the note service acknowledged 100 edits on 20,000 cells with dependent formulas. The 95th percentile was 23.16 ms. The Calc round trip revealed loss of a discussion part. The importer now distinguishes its compatibility message from real notes without reconstructing an absent discussion. The corrected client run at `41680332` passed 132 assertions across three cases. The combined register retains 16 SH-65 tests and 12 command tests, including the two first failures for author handling and Calc compatibility.

An intermediate integration at `ea49b7a5` passed 18 cases in 10 files, 456 assertions. These exercised guide onboarding, action contracts, Board reads, contact records and source styling. Keep all intermediate results separate from the complete run on the final merge.

The [N02 comparison](../coverage/model-counts.md) recorded seeds 1 through 12 at `0abfedf5`. All 240 comparisons matched. Of those, 197 were accepted requests and 43 were undo operations. The batch took 101 seconds and peaked at 4,035,510,272 resident bytes. No model reached 10,000 accepted edits. Model digests, counts and seeds remain local to that revision. Begin from the first seed on a new candidate. [V02](../coverage/hosting-parity.md) passed 348 assertions on three isolated local database clusters. Hosted and customer-operated services remain outstanding.

Validate a clean combined commit with the repository runner, including all seven development stages. Keep the full report and each separate speed and reference run under its own revision. Fast-forward local main only after a pass, rerun main and refresh the catalogue before further work. Preserve the 241 original capabilities, 210 active rows and their dependencies. The customer gate includes the 196 deferred rows. Keep that conflict visible and leave their implementation deferred. Recheck contract approvals, independent agent evaluations, actual Office comparisons, package and deployment checks, and owner approvals before release. A passing development run does not authorize publication.

## Full run feedback

At `5184eb0e` the five static stages passed. The full execution recorded 8,335 passes and two failures. The evidence stage rejected the unsuccessful report. Only the earlier local main remained verified.

- W01 missed 28 controls when formatting wrapped their declarations. At `6fbdff50` the focused test could not identify setText. [Matching each return within its own declaration](../coverage/code-sample.md) at `fa5dbd04` kept the full list of required controls and existing exception unchanged.
- F11 found an extra putBack edit when one discussion was deleted while another remained. At `b3a72b26` the orphan compatibility message appeared as a note. The [per-cell comparison](../coverage/plain-note.md) at `ddf93e9d` distinguishes that fallback independently of other discussions. The repeated 100-sample service measurement gave 19.41 ms at the 95th percentile.

On the combined repair `7013d479`, six focused suites passed 22 tests and 77 assertions including both original failures. Retain the failed full run and require a fresh complete report.

The updated client evidence at `6ebc7ba2` retained 69 matching results across the three interfaces. The final importer submission at `ce49f0a8` retained the earlier first failures and added the partial discussion deletion case. On the combined revision both active note records use the corrected service and client results. The separate fresh Excel hold remains.

## Development and performance remain separate decisions

At `3beeb94f`, all seven development stages passed. The runner completed 8,339 tests in 1,072 files in 2,294 seconds with a sampled peak of 3,609 MiB. In this execution all 210 active rows had passing linked tests. DO-10, DO-16 and BO-01 met their individual evidence requirements. The other 207 and all 357 distinct dependencies remained open. Keep the 196 deferred entries separate. The original checks still need a fresh release replay.

The speed suite passed 20 of 21 cases. R03 lost four pictures at quarter processor speed in the no-edit case and three in a separate trial. The prior main lost two in an independent trial. Follow the [chart, indicator and text investigations](../coverage/r03-scrolling.md). Retain each failure, the unchanged performance suite and the clean main check. Keep customer readiness on hold.

## Combined review corrections

All seven development stages passed on `d6f1cd50`. The full run took 2,333 seconds with a sampled peak of 3,617 MiB and passed 8,342 cases across 1,075 files. The 210 active rows retained the same individual evidence split. The separate speed suite passed 18 of 21. [R03, R05 and R08](../coverage/r03-scrolling.md) remain subject to verification. The shared text renderer also affects documents. A fresh code sample trial showed 301 frames with zero drops. The fresh outline repeat showed 299 with one dropped frame. Keep that discrepancy open independently of the older registered comparison.

The review identified a valid tiny Board view rejected on anchored zoom. The [Board correction](../coverage/board-viewport.md) at `6579878f` includes both reproduced failures, the rejection control, viewer withdrawal and expiry. The installed client, HTTP and MCP matched 60 observations. All 38 SVG checks matched. Chrome showed 302 frames with zero drops. At `1d2dea94` the [contact tests](../coverage/contact-export.md) on a combined production server passed 26 assertions through restart. Both rows retain the existing opt-in and announcement restrictions. The two updates merged at `9c1c5137` and `a45e145a`. All 1,492 structural records passed. Require fresh full and speed results.

Saved function comparisons on `d6f1cd50` matched 15,753 of 15,756. The 709-workbook comparison still differed at the three DGET inputs that lost their field names in conversion. Keep both the unchanged public comparison and the separate original-source results. Contract replay found no breakages and 300 review items. All 116 rollback checks passed. No protected reference or owner decision changed.
