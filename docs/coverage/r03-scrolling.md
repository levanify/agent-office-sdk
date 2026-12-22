# R03 scrolling in the spreadsheet editor

GATE-530 covers UI speed. The scrolling case uses the existing 100,000-cell workbook with conditional formatting, data bars, frozen panes and twelve charts. Keep the existing browser judge, including its first picture, presentation count, machine load, frame loss and concurrent edit rules.

For an unchanged, unmerged sheet, vertical movement by one row with the same visible columns should read whole rows only for newly exposed content and any changed pane boundary. Count distinct rows requested through the sheet reader. An overlapping pane must still produce the same instructions as a fresh view. Keep work bounded by the visible area of each pane.

Preserve text overflow, fill ordering, joined borders, grid lines, clipped merges, frozen panes and the effect of an edit, resize or horizontal scroll. Compare the real grid canvas with the original at matching positions, including reverse movement and a remote edit. The deterministic work count supplements the browser run. It cannot replace timing evidence or qualify the full speed gate.

## Focused evidence

The original renderer at `057ed9a3` fetched nine distinct rows on a one-row movement. The original case at `5837a56a` and its typed reader with additional format checks at `ba9ed027` both failed the two-row bound before product work. On `ac692021`, all 61 tests in 10 layout files passed, including the bound, rule addition and removal, a changed offscreen maximum, a visible value change, a hidden row and merges crossing the viewport. All three strict type projects, focused lint and formatting passed.

The renderer keeps the previous visible rows of each pane. It reuses row instructions only when the same columns and preceding visible row still apply. Sheet metrics changes discard the saved work. Border joins and the bottom edge are resolved for the current pane. A sheet with merges still paints every visible row so a clipped merge keeps exactly one owner.

Compared the actual Chrome grid canvas on the 100,000-cell fixture at 1440 × 900 and device scale 2. The two builds matched on all 15 snapshots across forward, reverse and horizontal movement and a visible remote edit. A separate seven snapshots matched across offscreen shared edits to D9000 and F9000, replacing the colour scale, editing B14 and scrolling away and back. Each remote change produced a different image. Chrome reported zero page errors. The SHA-256 digests of the two paired manifests were `34178df879a7a2884a37c6a787d743c0ce8f16a5d36e55017ba8386d9d8c7ebf` and `fcc5b5bec9c4ea0f571f4f19981113f55708e4a252d5774b1767c42a13cc4735`.

At 4× CPU throttling, Chrome task duration over 300 diagnostic steps fell from 4,185 to 3,542 ms on the first pass and from 2,996 to 2,378 ms on the second. Both first passes had one long interval and both repeats had zero. Separate readable profiles sampled 1,715 and 1,180 ms in cell layout respectively. Profiling itself changes timing. These samples show work saved on this fixture and do not establish a frame guarantee.

### Unmodified browser check

Ran `bun --no-env-file --no-install packages/checks/run/sheet-editor-speed.mjs scroll` under the exclusive workstation lock. Each entry reports first picture in milliseconds, missed frames out of 298, frames presented by Chrome and longest interval in milliseconds.

| Build | Normal | Normal with edits | 4× slowdown | 4× with edits |
| --- | --- | --- | --- | --- |
| 057ed9a3 | 33 / 0 / 298 / 18 | 38 / 0 / 299 / 22 | 32 / 0 / 299 / 24 | 60 / 9 / 299 / 40 |
| ac692021 | 34 / 0 / 298 / 21 | 35 / 0 / 300 / 21 | 38 / 0 / 299 / 23 | 44 / 11 / 299 / 34 |
| ac692021 repeat | 36 / 0 / 297 / 18 | 34 / 0 / 300 / 21 | 39 / 1 / 299 / 28 | 42 / 11 / 299 / 49 |

**R03 remains on hold.** The first candidate trial passed. Its repeat exceeded the zero-miss limit at 4× without edits. The separate allowance of 30 applies only to the slowed run with edits. The baseline also varied across runs. Preserve the full speed and integrated checks. This evidence is partial for GATE-530. The browser summary of 298 judged frames does not supply a 300-sample performance receipt.

## The next chart during a pause

GATE-530 also applies to first exposure of a chart while scrolling. Three fresh 4× traces on the row-cached build measured 13.8–14.3 ms building the next chart on frame 20, the only missed frame in each pass. Three warm passes made no charts and missed no frames.

After a pause, the visible spreadsheet editor may spend a browser idle period preparing the nearest chart below its moving pane within the displayed columns. Retain at most one unseen result. A different candidate replaces it, showing it consumes it, and a model change invalidates it. Keep cached visible drawings and their current size and identity checks. Never preload a sheet or paint from the idle callback.

Cancel pending work on another draw and on close. A hidden, superseded or closed view, a browser without idle scheduling or an insufficient time budget must skip preparation. Check exact image parity through scrolling and shared edits, including chart data, alongside repeated unmodified scroll and rest trials. Leave the release hold in place pending the full integrated checks.

### Idle preparation results

At `e041e596`, requesting two unseen charts left the displaced chart in the ordinary cache. The test expected a rebuild when that chart came into view. At `7f371566` the isolated case passed, followed by 207 cases across 37 files covering sheet layout, editor and shared hooks. All three strict type projects, focused lint and formatting passed.

A 100 ms pause after the last paint requests idle time. With less than one 60 Hz frame available, the editor passes up the slot and can ask again twice. The first prototype saw only 5.3 ms in its first idle callback. The bounded retries let it use a later idle period without a synchronous fallback. A probe with a zero budget used all three callbacks and prepared nothing. Removing idle scheduling left the ordinary on-demand path intact. An idle deadline is an estimate. A single large chart cannot be interrupted after preparation starts.

Ran the same unmodified browser check twice on the clean product commit under the exclusive workstation lock. The columns retain the first picture, missed, presented and longest interval order from the table above.

| Build | Normal | Normal with edits | 4× slowdown | 4× with edits |
| --- | --- | --- | --- | --- |
| 7f371566 | 33 / 0 / 298 / 19 | 33 / 0 / 300 / 23 | 37 / 0 / 299 / 25 | 44 / 13 / 298 / 31 |
| 7f371566 repeat | 37 / 0 / 297 / 19 | 34 / 0 / 300 / 22 | 37 / 0 / 299 / 24 | 43 / 12 / 299 / 51 |

Both runs passed. The unmodified `rest` check measured zero redraws for selection, presence, caret and hidden tab, using 1.2, 1.0, 0.9 and 1.4 ms of work per second respectively. Forty hidden remote changes drew nothing and the last value was visible on return. In a separate Chrome session the busy sheet built one visible chart and prepared one during idle time. Hiding the tab before the pause expired and applying a remote edit while hidden built nothing. Returning to the tab built the visible chart and prepared one more. Closing the editor before the next pause expired produced no further builds.

The 13 grid canvas hashes matched `964a279f` exactly across chart exposure, reverse movement, remote edits to B182 and D184, a visible value edit and a changed colour scale. No page errors occurred. The SHA-256 digest of each manifest was `1b62523970c0d8979436b271ce4057766b115d5e6373cd03f1c4b46e27b82d38`.

These focused runs resolve the repeated scroll failure on the candidate. GATE-530 remains partial pending combined verification and full release evidence. The shared Lifetime hook adds idle scheduling. The GATE-527 contract report was identical on the base and candidate, with 59 existing breakages and 300 changes needing review. Its hold remains.

## Rechecking charts after other people edit the sheet

R03 and GATE-530 require zero missed frames when scrolling without edits at a quarter of normal CPU speed. At `3beeb94f` the full performance check missed four frames and an isolated rerun missed three. An isolated run at the previous `0abfedf5` missed two. Three instrumented cold passes at `3beeb94f` showed chart builds on frames 46, 151 and 255, repeatedly coinciding with missed frames. Scrolling those same regions again without invalidation produced no late frames. A separate trace of 20 chart builds averaged 5.85 ms drawing each chart after refreshing its inputs. The preceding live edits invalidate every rendered chart, including unaffected ones.

Within one sheet view, allow a previously displayed chart to reuse its drawing instructions and hit targets only after refreshing its sources. Require the same drawing identity, dimensions, theme colours and fonts, chart content, overlay and warnings. An unrelated edit must preserve the rendered instructions. Changing a precedent, source label, dimensions or drawing must produce the same result as a new view of the edited file. Revisit the original region after a second edit. Compare canvas output to the previous build on the same input, including a changed plotted value. Retain at most the last visible result per drawing. Discard any unseen preparation on edit. Do not retain deleted drawings through this reuse mechanism or let the cache outlive its view. Preserve warnings for old or broken references. Repeat the original speed measurement without changing its limits or workload.

### Chart reuse results

At `f0547ff4`, the unrelated edit rebuilt the displayed chart. At `bec3e5db` the focused tests passed. All 16 Chrome canvas digests matched `3beeb94f` at the same positions through forward and reverse travel and edits inside and outside the plotted data. Neither build reported a page error.

| Build | Normal | Normal with edits | 4× slowdown | 4× with edits |
| --- | --- | --- | --- | --- |
| bec3e5db | 38 / 0 / 297 / 19 | 33 / 0 / 300 / 25 | 44 / 0 / 299 / 25 | 43 / 21 / 299 / 46 |
| bec3e5db repeat | 34 / 0 / 298 / 18 | 34 / 0 / 301 / 23 | 43 / 1 / 299 / 31 | 44 / 14 / 299 / 47 |

The first speed trial passed. The repeat failed the zero-miss limit at quarter speed without edits. Keep R03 open.

## Empty cell indicators

On the same R03 workload, profiling traced about 208 ms over 300 warm frames to painting spreadsheet indicators. When a pane has no notes, open discussions, filter buttons or waiting edits, scrolling must not probe cell indicator maps per visible cell. A sheet with any of these indicators must keep the original placement, hidden row and merge rules. Page breaks, print areas and the active list control remain independent.

Exercise the real browser through a remote note insertion and removal on a visible cell. Scroll to the same position for each comparison. Require zero note lookups on scroll before insertion and after removal, a visibly different grid with the note and restoration of the original image on removal. Check canvas parity on the large shared fixture. Keep the same GATE-530 scroll judge and all existing limits.

### Empty indicator results

At `7c15fe53` the visible note appeared and disappeared as expected. Scrolling before insertion and after removal made 1,672 lookups in empty note maps. At `82ed1cb6` the same two scrolls made zero lookups, the positive control still queried the note map and changed the image, and removal restored the original picture. The separate 16 real grid images matched `3beeb94f` exactly. Engine, browser and server type checks and focused lint passed.

| Build | Normal | Normal with edits | 4× slowdown | 4× with edits |
| --- | --- | --- | --- | --- |
| 82ed1cb6 | 34 / 0 / 297 / 18 | 36 / 0 / 300 / 21 | 37 / 1 / 299 / 33 | 42 / 8 / 299 / 36 |
| 82ed1cb6 repeat | 37 / 0 / 297 / 17 | 34 / 0 / 300 / 23 | 36 / 1 / 299 / 31 | 42 / 12 / 299 / 31 |

Both unmodified speed runs still exceeded the zero-miss limit at quarter speed without edits. The lookup improvement alone does not resolve R03.

## Repeated text in different positions

R01, R03 and GATE-530 require the repeated display of a cell, label or heading to preserve the original glyphs and spacing. The previous text path key compared text, typeface, size, glyph count and the rounded distance between the first and last glyph. The positions of intervening glyphs and their vertical offsets can differ even when those fields match. Compare a reused painter with a fresh one using real font outlines for the same text and endpoints, a changed middle glyph position and a return to the first instruction. Require reuse of an unchanged instruction. Verify the browser images across edits and scrolls.

Keep each painter independent. Do not retain more than the existing upper bound of 24,000 text paths. A displaced entry must still reproduce the original geometry when needed again. Keep ordinary shape paths separate. Measure the same large browser workload and distinguish Chrome's memory collection from actual drawing time. The frame limit remains unchanged.

### Text path results

The label at `46251f8f` returned the old path after its middle glyph moved. At `b9fe5284` all 12 assertions passed, including both axes, reuse and eviction. All 16 Chrome canvas digests matched `3beeb94f` with zero page errors. The cache uses the immutable instruction itself. It retires one entry at a time instead of dropping a generation in bulk.

In instrumented trials Chrome spent 19.8 and 19.1 ms on major garbage collections during two long intervals. Reducing the path and cell caches to 2,048 entries per generation increased work and did not eliminate the pauses. Neither adjustment was retained. With a bounded queue of text instructions the three diagnostic 300-step runs used 3,066, 2,875 and 2,773 ms of Chrome task time versus 3,232, 2,992 and 2,912 ms on the prior renderer. These profiles include instrumentation. Only the unmodified checks count toward qualification.

| Build | Normal | Normal with edits | 4× slowdown | 4× with edits |
| --- | --- | --- | --- | --- |
| b9fe5284 | 37 / 0 / 297 / 17 | 35 / 0 / 300 / 24 | 36 / 1 / 299 / 28 | 42 / 14 / 299 / 39 |
| b9fe5284 repeat | 34 / 0 / 299 / 17 | 35 / 0 / 301 / 24 | 37 / 1 / 299 / 30 | 48 / 18 / 299 / 27 |

Both unmodified runs failed one interval at quarter speed without edits. The geometry correction stands independently. R03 remains open.

## R08 chart timing control

At `d6f1cd50` the real R08 test could no longer build its deliberately slow chart variant. The chart reuse change added an input at the point where the existing test repeats construction. Keep drawing selection and drawing construction separate. The latter must check for a compatible prior result every time, including repeated requests from the timing control. Preserve the original slow variants, their attribution checks, the comparison with main, the same-build control and the speed limits.

Run the unmodified slower group and the chart regression together with the new performance gate. This is a repair of the existing R08 case. Retain the separate failures on d6f1cd50 for R03 (one missed frame), R05 (59.45 ms at the 95th percentile during the large transfer) and the outline performance repeat (one dropped frame). The code sample repeat showed 301 frames without a drop.

### Discarding an unseen replacement

At `7e204f45` the unmodified comparison could inject both diagnostic variants again. It correctly named both expensive functions and measured no slowdown against main. The chart control registered only 3% on the large sheet with charts and failed its required comparison. The two isolated R05 repeats on `d6f1cd50` took 43.6 and 35.1 ms at the 95th percentile. A busy-machine attempt was inconclusive.

A previous visible result is eligible for the next construction only. When that construction is for an unseen replacement, it must not leave the old geometry independently reachable through the previous-result cache. After cancellation, re-request the drawing. Require a fresh result, also after preparing a different size. Showing a prepared result normally must still consume it without rebuilding. No changes to the comparison runner, extra work injected by the product, or threshold adjustments are permitted.

At `fb878e3c`, canceling the unseen result still allowed the old chart to be recovered. At `fa82d029` the painter consumes the prior result on construction, including when preparing an unseen chart. All 64 layout tests passed in 13 files, including the size change. The repeated comparison identified the chart function and the general slowdown, but the deliberate chart slowdown measured 4% and failed its required test. R08 remains open. No benchmark code, comparison or limit changed.
