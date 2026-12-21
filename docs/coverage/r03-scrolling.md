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
