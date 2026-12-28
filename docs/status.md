# What exists, and how far it is proven

**The latest beta is `v0.1.0-beta.10` of 29 December 2026.** Its files say `0.1.9`. [release-1.md](release-1.md) says what is in it and what is not, as of 23 December, and [release-notes.md](release-notes.md) how to install it.

Built and checked locally on macOS with Apple silicon since 18 December 2026. The source is public. Local results are tied to the revisions listed below. Use the [revision map](coverage/revisions.csv) to look up the original commit IDs. No hosted service or registry package is provided.

**Release decision: a beta for trials. Customer distribution stays on hold.** The beta has [rules of its own](../RELEASING.md#beta-releases), and [beta-proof.json](coverage/beta-proof.json) lists the proofs that it does without. The stricter check for customers has not passed. All 241 planned capabilities have tests. The entries up to "Version 1 and previews" describe earlier builds, each at the revision that it names, and say nothing about the beta. The outstanding Office comparisons, formula differences and performance limits matter for customer use.

## Expanded verification

The [continuous V1 cycle](coordination/cycle.md) starts from the [third round](coordination/beta3.md) corrections at `ba326716`. Eight focused streams continue while the coordinator integrates their exact revisions. All 406 features are active, including the 196 originally deferred. Keep the historical counts, 241 original capabilities and dependencies separate. New comprehensive checks wait until implementation is complete and combined on local main. Release remains on hold.

The [round 2 submissions](coordination/beta2.md) reached verified local main `0abfedf5` on 22 December 2026. Both complete development checks passed 8,300 cases across 1,048 files. The separate customer run held release. All 241 original capabilities have passing cases and 83 were proven under the release rules. DO-16 qualified individually. The [round 3 register](coordination/beta3.md) tracks later repairs and evidence separately. Use the catalogue generated on the exact candidate for current results.

The combined integration and local main at `3d47d81c` both passed 8,002 cases in 913 files. Follow the [Bun qualification log](coverage/bun-migration.md) for the runtime transition and [six-workstream review](coordination/round-16-review.md) for subsequent corrections. The earlier checkpoints below describe their own revisions.

The [coordination dashboard](coordination/dashboard.md) and [verification record](coverage/verification.md) track the original 241 capabilities separately from the 406-feature audit. The combined ledger at `f5439304` passed structural validation across 1,492 specifications. Of the 406 roadmap entries, 210 have partial evidence and 196 remain unassessed. None have cleared all release gates. The six submissions and their exact branches are recorded in [round 16](coordination/round-16.json). A full clean development check is required before promotion and again on local main.

The full run at `894beca7` passed 7,209 of 7,211 tests in 675 files. N22 exposed legacy calculation differences. H11 found that a chart edit followed by undo changed the saved XML in an Excel file. The Vite build configuration also failed lint. After the arithmetic and configuration fixes, 718 focused tests passed, including both public workbook sets. A separate 11 spill tests passed. The changed-file lint, all three type checks and the registry check passed. At `1528352a` all three cases in the two previously failing files passed together, including all 80 chart chains. A complete rerun remains open. No new customer package is qualified.

At `c154ce95` the full run passed 7,066 of 7,067 tests in 634 files. The spreadsheet catalog exceeded its limit and the K21 rules check excluded the real Office build configuration. Both now pass focused checks. Full verification of the integrated changes is pending.

The earlier full run at `8f3b81ed` passed 6,908 of 6,910 tests. Both failing server checks passed on focused rerun after the corrections. A full integrated rerun remains necessary. Earlier package and Office results are historical.

At a1a92d2 the full development check passed 6,844 tests across 563 files. Later changes add formula discovery and editor coverage, reject skipped legacy cases, and trace 58 of 406 product rows to partial behavioral evidence. The [verification record](coverage/verification.md) describes what was exercised. The release decision still requires fresh results on the candidate revision.

## Expanded build on 20 December

The [expanded scope](coverage/README.md) has a separate [406-feature ledger](coverage/progress.csv). The numbers below describe the earlier 241-capability release exercise. They do not qualify the expanded build.

At 4e13584 all 6,711 tests in 539 files passed in 2,054 seconds with rules, types, lint and known gap checks. Eight local archives passed consumer checks and the application passed 70 smoke, 21 restore and five guide checks. Later chart selection, chat and finance work has separate focused evidence. Keep customer distribution on hold.

At 0c5b21c the suite passed 6,315 tests in 487 files. Subsequent focused runs covered selected-file chat reads and edits, a local typed workbook SDK, pivot summaries and a three-file reporting workflow. A native Excel refresh changed a synthetic total from 35 to 46. An Excel-saved file still needs to be reopened and compared. At 07e4520 the packages passed local consumer, smoke and restore checks. That candidate includes engineering formulas and consented presenter controls with transient laser and ink. Subsequent work added timed playback, transitions, QUERY, typed workbook functions, slide handouts, speaker pages and batch images. The 779355c drawing build passed 70 smoke, 21 restore and 5 guide checks. Subsequent focused tests covered saved colour sorting and filtering and custom text checkboxes. See the [run record](coverage/README.md) for build-specific results. Keep the Office and owner holds in place.

At 5b2c50f the customer run passed all 6,701 tests in 534 files, including the earlier timeout and pivot cases. Release remains held. The 241-capability gate records 86 proven, 71 awaiting real Office and 84 awaiting owner review. Eight local packages passed 70 smoke, 21 restore and five guide checks. Subsequent chart work has separate [test evidence](coverage/README.md).

At a62c355 all 6,671 tests in 521 files passed with rules, types, lint and known gap checks. The local packages passed 70 smoke, 21 restore and 5 guide checks. Subsequent targeted checks covered moving pivots, range sources, reusable results, GETPIVOTDATA, linked timelines, scoped names, function import and linked workbook refresh. See the [run record](coverage/README.md) for separate verification and known limits. The extended ledger currently has one implemented row, 92 partial and 313 unassessed.

The 073f720 local packages passed 70 smoke, 21 restore and 5 guide cases. Later work covers duplicate removal and range validation. Check the expanded ledger separately from the original release gates.

The full check at 80968ee passed 6,571 of 6,574 tests. All three affected suites passed after fixes. The [verification record](coverage/README.md) lists subsequent fixes and focused checks for deck downloads, chart calculations, new sheet edits and workbook search. Release remains on hold pending an integrated run, contract review, Office validation and the remaining scope.

## Version 1 and previews

Version 1 is Sheets, Documents and Decks. Its latest beta is `v0.1.0-beta.10`. [release-1.md](release-1.md) lists what is in it. Exporting one of the three to PDF is part of version 1 and is not a preview.

Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet.

| Preview | Known limits |
| --- | --- |
| PDF editing | In our check of 400 ordinary PDFs, all opened and their first page was displayed, and 48 of 50 trial changes to a line of text worked. Scanned pages have no text to edit. Text in Chinese, Thai, Hindi, Hebrew and some other scripts can often not be changed. Changing a signed PDF makes its signature invalid. Watermarks, page numbers, Bates numbers and layers work only in simple PDFs |

A server has PDF editing only if its owner turns it on. See [the settings](guide/run-it.md#settings-for-previews).

## What you can do with it today

| Part | What works |
| --- | --- |
| Spreadsheets, decks and documents | Open, edit, comment, undo, compare versions, work in drafts and merge them. Save as Office files, PDF and pictures |
| Many people at once | Everybody sees changes while they are made. A place is held while somebody types in it. If two people change the same number, a person decides. An agent can suggest, and decides if a person asks it to |
| Reports and comparisons | A form that runs a workbook report with 1 to 64 inputs. Two documents compared, with the differences as tracked changes. A deck saved as an MP4 film in the browser |
| Passwords | A person can upload an Office file that is locked with a password, and download a locked copy. An agent never handles the password |
| Agents | 14 tools over MCP, and the same 14 over HTTP. An agent reads, edits, searches, traces and downloads. Sharing and deleting wait for a person |
| Linked numbers | A number in a deck, document or other spreadsheet knows its source cell, and follows it when rows are inserted, sorted or moved. A changed or missing source is shown |
| Access | Each file has its own access. Organisations are kept apart by the database itself |
| Your own application | React parts for the editors beside a chat, or the whole page in a frame. See [the guide](guide/put-it-in-your-app.md) |
| Running it | On one computer, or as a container with a backup. See [how to run it](guide/run-it.md) |
| Trial, plans, deleting, moving out | Built and tested without a payment or email service |
| The factory | Turns a bug report into a checked fix. See [factory.md](factory.md). Its drill with real agents has not been done |

## What was tested

These results come from the build of 20 December. The files that real Office opened on 23 December, and the comparison of 16,601 calls with Excel, are in [known-gaps.md](known-gaps.md#what-real-office-has-opened-and-compared).

| Check | Evidence |
| --- | --- |
| Local release check | 6,312 tests passed in 486 files. The customer gate classified 86 capabilities as proven, 71 as awaiting Office comparisons and 84 as awaiting owner review. No test was missing or failing. |
| Code checks | All three type checks, 21 local lint rules, Oxlint, and 451 examples for 27 rules passed. Tests name 241 of 241 capabilities and 47 of 47 known gaps. Coverage alone does not establish correctness. |
| Browser editors | 235 spreadsheet, 218 deck and 205 document checks passed. All 14 local workbooks opened and 118 sheets scrolled. Of 43 public decks, 40 were changed and reopened and three had no movable shape. Of 36 public documents, 33 accepted typing and three damaged files were refused. |
| Server and chat | Deck and document server runs passed. The spreadsheet server passed the functional checks. Its idle CPU result depends on preceding activity, as detailed below. Four inspected chat scenarios covered opening and closing an offered file, reconnection after a lost update, links from uploads to reviews, and protection of unsaved text. Delaying the agent and downloading editor code slowly reproduced a layout shift. The repaired page measured zero shift. |
| Spreadsheet edits | An independent ledger agreed with 10,200 steps across seeds 31–33. All 305 snapshots matched a fresh reopen and 25,388 text readings matched. Earlier long random runs covered about 1.7 million steps after repairs. Neither run establishes long-term service reliability. |
| Generated files | Microsoft Open XML validation reported zero faults in 10,030 generated files. The complete real-file check passed, including random recalculation, LibreOffice checks and 1,011 tests. |
| Public files | Opened 463/496 workbooks, 695/718 documents and 345/362 decks. The preservation check found no unexplained loss or new fault across 1,833, 2,524 and 1,128 saves respectively. The 73 files that did not open are outside that result. |
| Local models | All 14 workbooks survived saving and reopening. Across 12 calculation models, 1,042,580 results matched exactly and 596 to 14 digits. There were 19 known differences and 3,972 results only Excel could verify. |
| Other calculation checks | No unexplained differences in 709 public workbooks saved by Excel. LibreOffice agreed on 13,647 of 15,520 calls, with 1,873 documented differences. See the separate Excel comparison below. |
| Distribution | Eight local packages. An empty project following the guide passed 5/5 checks, including TypeScript compilation, sign-in during file opening and saving an edit. The Linux ARM64 bundle with picture support passed 70/70 checks, backup and restore 21/21, and upgrade and rollback against `dd92f9f` 116/116. The dependency inventory checked 126 libraries. |
| Contract | The first local baseline records 13 actions, 181 edits and 188 kinds of history step. The comparison found no breaking changes or changes needing review. |

The release gate associates the pending owner checks with 19 build units. The list is in `bun run ready customers` and [build-units.md](build-units.md). This is separate from approval of lint exceptions.

The local artifacts are in `packaging/dist/archives/` and `packaging/dist/office-0.1.0-arm64.tar.gz`. They stay outside Git. Run `bun run ready customers --run` from a clean commit for new evidence. A changed commit invalidates prior release evidence.

## Where it does not reach its own limits

Speed was not measured on the first beta. All numbers here are from earlier builds.

On one of them the dedicated speed suite passed 20 of 21 in the full run. At quarter CPU speed the scrolling test missed 6 of 298 frames. The standalone repeat missed zero. This target was not consistently met. Timings below are local observations.

| Operation | Target | Measured |
| --- | --- | --- |
| First picture beside chat, 200,000 cells | 1 s | 146, 146 and 167 ms |
| Search in 10,000 files | 500 ms at the 95th percentile | 335 ms alone, 99/100 in the first five. In a busy run this reached 845 ms. |
| Search in 50,000 files | 500 ms | 800–1,500 ms in earlier runs |
| Ordinary cell change | 100 ms | 9–12 ms at the 95th percentile in the largest models |
| Insert or delete rows in 200,000 rows | 100 ms | About 200 ms in earlier runs |
| Stop access to an open editor | 1 s | Up to 1.5 s in earlier runs |
| Live editor at rest | Below 5 ms CPU per second | 6.1 and 5.6 ms after the full sequence, 2.8 ms alone. A diagnostic run measured 7.2 ms as heap use fell by 12.7 MB, then 2.9 and 3.2 ms. The cause of the first interval is unconfirmed. |
| Full calculation | 200 ms | 169–185 ms warm, 289–301 ms on first calculation |
| Open a large model and memory use | 5 s and 500 MB | 1.7 s and 314–315 MB |
| Open workspace and folder | 1 s and 100 ms | 841–847 ms for the workspace, 30–62 ms to open a 505-file folder |
| Key to screen | 50 ms | Up to 17 ms for letters and 21 ms for arrows. Enter followed by a letter took up to 64 ms against 100 ms. |

The large edit check measured 267 ms of work for 5,000 independent formulas and 204 ms for 50 rows with totals. For a 400-formula edit it measured 16 ms on both 4,000- and 32,000-formula sheets.

## What is not built

- A connection to a payment company, and the sending of letters.
- Storing files in a service such as S3. They lie in a folder.
- Sites, and sharing between organisations. Both are planned for later.
- Inserting or removing rows and columns in a workbook with buttons, form controls, embedded objects or old macro sheets. Macros alone do not prevent it. They stay in the file and never run.
- Passwords from agents. A person types the password into our own page, and an agent only passes on the address.
- Writing every change to a document as a tracked change. Simple text changes can be. Fields and changes over several paragraphs cannot.
- Editing text inside a text box of an uploaded document, unless the box is plain and all its text has the same look.
- A font for Chinese, Japanese and Korean. Such text is kept, and drawn only if the computer has a font.
- Sheets that run from right to left are drawn from left to right.
- A message to connected agents when their tools change. This release announces 43 more edits: 13 for spreadsheets, 11 for documents and 19 for decks. Agents find them in the list of edits from this version on.

The known limits of each part are listed where the part is described: [spreadsheets for viewers, decks, charts, documents and the server](implementation-plan.md), [hosting](hosting.md#what-is-not-built), [the factory](factory.md#what-is-not-built), [agents](guide/agents.md#limits).

## What is not proven

1. **Office compatibility.** Excel, PowerPoint and Word for Mac 16.118 opened our test files without a repair, and [known-gaps.md](known-gaps.md#what-real-office-has-opened-and-compared) lists what was compared in them. Most of this ran on earlier commits than the beta. In the customer check of 20 December, 71 of the 241 original capabilities still needed a comparison with real Office and 84 the owner's review. That check has not been repeated for the beta. No sign-off was inferred from a file opening.
2. **Calculations.** The checked-in Excel examples and public workbooks meet the minimum sample requirements. They cover matching cases. On 23 December, 16,598 of 16,601 calls of 269 functions agreed with Excel for Mac, both with the Mac character set. With our normal setting 59 more calls of CHAR and CODE differ. The other 214 functions have no call in this comparison. [known-gaps.md](known-gaps.md#where-our-numbers-differ-from-excel-on-purpose) has examples where we differ on purpose. The comparison of 20 December still differed in 222 of 15,756 calls. TODAY and NOW use separate clock tests. For a fresh comparison, run `node packages/checks/run/functions.mjs --workbook calls.xlsx`, calculate and save in Excel, then run `node packages/checks/run/functions.mjs --answers calls.xlsx --all`. Review the differences before relying on financial results.
3. **Page appearance.** Automated image comparisons use LibreOffice. No minimum similarity score is set. Selected browser screens were inspected. The inner editor files were checked by tooling and targeted reading, without a complete line-by-line read.
4. **Agents.** The 50 tasks with real agents and the paid 30-run factory drill remain untested. Scripted chat tests use the example agent.
5. **Other environments.** Windows, Safari, Firefox, touch, screen readers, Asian-language input methods, real sign-in providers, integration in an external chat application and the container on Intel remain unverified.
6. **Hosting.** No production traffic, real tenants or internet latency were tested. Local results do not predict hosted capacity.

## Other limits a user can encounter

- An Excel copy keeps a formula that reads another workbook only while the file has its link to that workbook and the number is up to date. Otherwise the last number or `#N/A` stands in its place, with a note. A sensitivity table with a deleted input keeps the old numbers marked stale. A circular calculation that never settles depends on the number of passes. Check SUBTOTAL on manually hidden rows. Linked pastes stop at 500 cells. A note cannot be copied over a comment. A concurrent sheet copy captures the state before or after the other change.
- Page numbers in an edited table of contents use the local layout. Nested fields can be wrong. Editing comments from before Office 2013 loses reply links. Undoing a move can require review if a neighbouring slide or shape changed.
- Hidden slides reach viewers and search includes hidden rows. Hiding content is unsuitable for restricting access. Search does not find folders by name.
- One key permits 600 requests per minute, roughly 13 cold page loads. Exceeding it or opening an unknown address can show raw JSON. Switching users drops unsent work.
- One missing file blocks new backups. Moving a restore to another machine requires confirmation. Access restored after the backup may be revoked again on restore.
- Missing linked numbers are covered in the editor and marked `[number missing]` on download. IFERROR around a lost number can show `#REF!` in the editor. Chat state clears when access ends. TODAY updates at the first edit. Strict Office files save in the usual format.

## Decisions before wider use

The owner approved the original 13 exceptions and scoped access to internals for local checks. [The exception list](../exceptions.json) now has 10 product and 14 test entries through 31 December 2027. One obsolete entry was removed. Test imports are limited to named modules.

Commercial rights to the licensed research remain unresolved. No licensed workbooks are distributed. A public service still needs hosting accounts, a domain, a name, prices and licence terms. Further interoperability evidence needs representative add-in models, decks and reports. No commit hooks, scheduled runs or paid agent jobs were enabled.

## Workbook sources and chart analysis

The 3635c4d local package checks passed 70 smoke, 21 restore and 5 guide cases. Later targeted checks cover the editor and local SDK for linked workbooks, linear fits, and fixed, percentage and paired error bars. Histogram and Pareto snapshots are also available. A distribution summary in the SDK includes whiskers and outliers. Editable box plots remain open. The [coverage record](coverage/README.md) separates these checks from native Office validation.
