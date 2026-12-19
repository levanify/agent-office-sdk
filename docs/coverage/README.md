# Product coverage

The original [assessment](baseline.csv) is a static code audit at e70b653. It lists the original scenarios, product and code references, public paths, remaining work and scope for all 406 IDs. The [working ledger](progress.csv) joins by ID. Keep implementation, each tested surface and release qualification separate. Record a run below with its commit, changed paths, fixtures, observations, limitations and next work. Link its identifier in the ledger. A previous result does not qualify a changed build.

## G1 · 0c5b21c

On macOS with Node 22.23.4, the public contract check reported 13 actions, 181 edits and 188 history steps, zero breaks and zero review changes. Compared with e70b653, the changes were in local chat, its guide and launch command, generated asset discovery and a test of draft visibility. No deployed artifact engine changed. The local GPT-6.2 Sol chat proved creation, opening, follow-up, undo and downloads on synthetic data. Existing file inspection and editing from chat remain open. The local suite passed 6,315 tests across 487 files. No native or commercial parity follows from these results.

The baseline has 94 implemented, 56 partial and 256 missing operations. The separate [241-capability release record](../status.md) holds 71 for Office and 84 for owner review. Preserve both holds. No customer release. The plan and chart companion are in the local visualization folder ending in 01a28f87-7409-7ec2-9519-e5b0dbfb738a. Resume with section 15, then the product waves and appendices C, E, F and G.

## Current work

R1 (F11, SH-68 and SH-73) comes first, then R2 (SH-46), R3 and R4. Reproduce selection of 500 inputs in a workbook with 501 eligible inputs. Verify signed notes, revision checks, undo and the remaining stale input.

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
