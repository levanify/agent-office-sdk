# Review of the six round 16 submissions

The checkpoints in [round 16](round-16.json) are ancestors of verified local main at `3d47d81c`. This audit compares submitted units with current claims, then exercises specific failure modes. Each link counts a capability and a test together. Multiple units can use the same test. These counts do not measure the number of completed roadmap features.

| Workstream | Checkpoint | Units | Linked cases | Focused checks | Additional first failures recovered |
| --- | --- | ---: | ---: | ---: | ---: |
| Sheets | 853edfd8 | 191 | 908 | 19 | 21 |
| Charts and Decks | 1222a8b6 | 15 | 85 | 6 | 0 |
| Documents and PDF | 2c4e2fff | 39 | 125 | 14 | 16 |
| Boards and tables | 99ae6200 | 118 | 311 | 18 | 148 |
| Platform and agents | d2b08b73 | 6 | 38 | 8 | 10 |
| Office add-ins | a925ad8e | 49 | 168 | 19 | 0 |

All 1,635 case links retained their recorded surfaces. Historical digests diverged on six Sheets paths, one Charts test, eight Documents paths and seven Boards paths. The factory checks the integrated digests. The older records stay at their own revisions. On `be06619e` all 84 selected cases in 24 files passed. The selections cover calculation generation, spill and sample spread, the 47813 workbook chart cache, concurrent timelines, unequal columns, imported and replaced PDF text, images, board precision and restore, table restore and workflow, caller changes, pending approval, scope, identity and late Office operations. These are targeted checks and a review of the submissions and history. Native host trials and full release review are separate.

## Corrections

- Eight document and PDF builders had a second list of literal fingerprints. The old runner silently dropped an orphaned original and collected the renamed builder as an empty suite. Discovery now uses bound fixture evidence and a runtime value import. The same path supplies related tests, development and release.
- The proof reader accepted an ID appearing only in a parent list. It now reads specification IDs and all receipts against a single Git snapshot. Git history cannot be inferred from TypeScript types. Original receipts and original direct assertions remain intact.
- The SDK undo regression at `ce8fabc7` could disappear while the browser retry remained. The new guard preserves each accepted failure separately. The recovered entries refer directly to the historical JSON records at `3d47d81c`. Of 280 additional assertion candidates with matching test bytes, 69 came from seven revisions that also touched non-test paths and 16 already had the test title on the parent. Those 85 remain historical only. Changed tests, setup errors and prose summaries received no credit. The 195 accepted entries were compared to the historical record and verified against Git. They do not add passing coverage.
- The chart group fix in `75e4d4e8` reserved sibling drawing numbers but missed the imported root. At `bbd0d706` an exported slide had six distinct IDs for seven native objects. The shared allocator in `b5e25117` scans all slide drawing properties before reserving new numbers. The imported timeline, concurrent groups and workbook cache checks passed seven cases together. Reopening the PPTX preserved names and numbers. PowerPoint itself remains a separate gate.

## Runtime observations

The prior complete Bun run at `1c9522cb` took 2,924 seconds. A tenfold reduction requires a complete check within 292.4 seconds at the same coverage. No individual benchmark proves that result.

- Measuring Git reads over the original 1,040 claims and 662 receipts took 129.3 seconds and 3,895 Git invocations. Batches of four took 3.5 seconds and 88 invocations. Peak resident memory increased from 252 to 332 MiB. Batches of two took 4.7 seconds at 318 MiB and were retained. The reconciliation of 195 more assertions passed the same history checks.
- The 120-open Chromium retention workload took 331.6 seconds before the change and 23.1 and 28.1 seconds in two focused runs. Both kept the three snapshots and the original limits. The second measured zero additional nodes, zero listeners and 0.1 KB. The same visitor was still refused before the minute changed, then succeeded. Stale selection and undo retry passed against the shared harness.
- The two loss modes each checked 51 consecutive wire positions and undo checked 103. The initial independent startup failures overlap while all later cuts remain serial. The original acquisition and transport deadlines, retry identities, saved revisions and final-state checks remain in force.

The complete check must still run on the final exact candidate and again after promotion to local main. Keep the next feature batch on hold pending the Bun milestone, including hard worker isolation. The release ledger remains closed.

## Follow-up on the runtime handoff

The six prompts still repeated the former test command. At `c8cf342d` all six failed the command check, and the embedding guide failed in a clean project without a separate compiler. Each prompt now points to the same [workstation guide](README.md#shared-workstation). CI executes its selection and rejects an unknown suite. The same test compiles a valid consumer with the command from the embedding guide and checks TS2322 on the invalid line. Types alone cannot validate commands printed in Markdown.

The earlier linter and Bun both found 124 diagnostics when pointed directly at the standalone untyped archive checker. It was outside the default project. The checks now own a strictly typed driver. The project includes the launcher, the customer project checks its own Vite preview, and the guide and result cross validated boundaries. At `71dfc4e5` a malformed manifest caused archive access. The same case now rejects the manifest before touching an archive.

At `6ff4405f` the editor address failed to start when launching a browser failed. The server now owns a single pending launch, created on the first page request. A probe covers two overlapping opens, launch failure and listener cleanup. The external Chrome rest trial still has all seven original checks.

The scheduler treated the Office add-in package as ordinary unit tests. Four traces showed two concurrent browser processes. The new overlap case initially recorded two opens before either closed. It now records one complete lifetime followed by the other, and the independent integration pair still overlaps. The original group passed all 78 cases, including H14. Its 12 browser processes peaked at one concurrently, with none left over. This establishes the resource limit. The cause of the original intermittent timeout is still unconfirmed.

Two Compose services shared a private executable that archive pruning removed. Both the source tests and the prior mounted build could run while the actual image lacked the entry. The server manifest now specifies private runtime roots. The same reachability walk retains their imports and nested worker URLs. At `dad8ad45` the archive check reported a missing command. It now finds both commands and dependencies and verifies that removing the entry fails packaging. No private entry is exposed as a public export. A real archive test is necessary because TypeScript cannot see the result of pruning.

C09 twice mistook generated values for content, first for table IDs of different widths and then for a Word footer at `1877b1f5`. The failing `3b1ed743` case also showed quoted user text being erased. The comparator now resolves generated references within the owning part, retaining target, type, mode and reuse. The regression checks a rename, a split reference, a missing binding, swapped targets, quoted text and an ambiguous list. These relationships exist only in the saved archive, so types alone cannot establish equivalence.

H03 repeated an earlier P05 error. At `74398558` the chart and title both showed 777 while the random request and seen tokens contained 320. At `d5ca268f` deterministic identifiers reproduced this failure. Documents and Decks now share a validated text entry and a single comparison requiring the linked revenue statement and the chart's 2025 row independently. H14 reads the displayed chart row. A runtime test exercises stale, missing, malformed and misplaced data because opaque IDs and rendered text can both be valid strings.
