# Plain notes on a spreadsheet

## SH-65 and CMD-SPREADSHEET-SET-NOTE

The [original S26 case](../capabilities.md#L126) separates 1,481 old notes from modern discussions. The [roadmap acceptance](expanded-plan.md#L653) and [source mapping](expanded-plan.md#L1411) require a persistent plain note with an anchor that moves, including conflicts on copy. Apply the [inspection rules](standard.md#L119) and the registered command's removal, refusal, undo and retry criteria. A valid display name beginning with `tc=` must not turn an ordinary author's note into an Excel discussion placeholder. Even a name that looks like a thread identifier cannot establish the existence of a thread on another cell.

Exercise the public workbook boundary with independently chosen values and addresses. Keep a populated cell, an empty cell bearing a note and a separate discussion. After a row insertion, inspect the moved notes by identity and place. Keep values intact on null removal, undo and redo. Refuse malformed input, a stale write and a copy or direct edit that would place a note on a discussion. Check both directions of mutual exclusion, full and clean XLSX output and import. Include a separately installed typed consumer. The service, agent and editor workflows use separate cases.

## Native comparison

The original [Excel 16.118 receipt](evidence/native/sh-65.json) and [recorded row](evidence/native/sh-65-cases.json) identify the moved empty Sheet1!B3 note by its input and saved file hashes. [The later import](evidence/native/sh-65-replay-742d9b2c.json) rechecked that saved workbook. Preserve the files, hashes, expected text and comparison identity. Distinguish a repeated import from a new Excel save.

Use a new synthetic file with moved notes and a separate discussion. Inspect the saved artifact independently of the SDK, then import it through the SDK. Check the exact addresses, text and values, the absence of removed notes and the separation of threaded comments. Never retain private file content. The automated suite may prepare and inspect files but must never launch Office.

## Performance

Use the [local server budget](expanded-plan.md#L531) and [raw comparison requirements](standard.md#L132). Time at least 100 successive changes of a single plain note on a 20,000-cell workbook through local service acknowledgement. Include the full wait for each reply. Check that the final text matches the last update, revisions advance once and the underlying value remains intact. Record every sample in milliseconds. The nearest-rank 95th percentile must stay strictly below 50 ms. Preserve the existing E09 server and R04 editor checks independently.

## What changed

On baseline `0abfedf5648ca9114e1168ca84146593b26a7472`, the XLSX reader discarded any note with an author display name beginning with `tc=`. The [isolated failure](evidence/cmd-spreadsheet-set-note-01399215-red.json) at `01399215` moved a populated C7 note to C8 beside a real discussion. The ordinary name preserved the text. Both `tc=West` and a display name shaped like a thread identity lost it. All three cells retained 42.

In `8324d554`, [the worksheet reader](../../packages/sheet/src/file/read-workbook.ts) passes the threaded-comment part into [the note reader](../../packages/sheet/src/file/notes.ts). Only a root discussion at the given cell with a matching identity can establish that a legacy note is its fallback. The author case then passed, as did the existing file features and note conflict suites.

The [public workbook cases](../../packages/checks/src/contracts/plain-note.test.ts) also verify note removal and undo on a value, refusal of a conflicting copy without mutation, a stale local batch retry, the 32,000-character boundary, full and clean exports and 1,481 distinct notes after filling and reopening. The deletion in the insertion batch uses E7 from the read revision. Its cell moves to E8 and retains 5.

The final focused run on `3c99c99f` passed all 580 tests across 14 files. It covered both public contract suites and every spreadsheet file and change suite containing `setNote`, `S26` or `parts.notes`. The strict engine, browser and server type checks passed. The structural audit found zero errors and kept the release holds in place.

## Local service comparison

The [service case](../../packages/checks/src/server/note-latency.test.ts) ran on clean `a5a69ea5c18484d95c52902a7fdc4d2b8a307680` from 04:08:11 to 04:08:15 UTC on 22 December 2026. Each request changed B1000 in 2,000 rows containing nine values and one SUM formula each. Timing starts after reading the base revision and includes the local service call through its reply. There were 100 successive changes and 204 assertions. The final value was 9,991 with note “Invoice 100”. The dependent result stayed 89,946.

The same 100 observations cover both IDs. The nearest-rank median was 13.67 ms, p95 was 24.16 ms and maximum was 36.37 ms. The [SH-65 samples](evidence/sh-65-a5a69ea5-samples.json) and [setNote samples](evidence/cmd-spreadsheet-set-note-a5a69ea5-samples.json) identify the test and exact build. To repeat, run the case alone against an isolated local database using the project runner with one worker. Retain the complete `NOTE_ACK_MS` line and require the 95th sorted value to be below 50 ms.

## Independent installed client

The build at `3c99c99fd0674d0031a9c164c7947dcfa6392d0c` produced 12 archives. A fresh local project installed the four Office dependencies from those archives with file overrides and cached third-party dependencies. Each resolved Office package was inside the temporary project. The [installed observations](evidence/sh-65-3c99c99f-installed.json) include the four archive hashes and exact results. The installed package preserved “Free delivery” before and after XLSX export and re-import with the author name `tc=West`. No source mappings, remote services or package publication were used.

To repeat, build the app and run `bun packaging/packages.mjs`. In an empty folder install the core, draw, ooxml and sheet archives at version 0.1.0, with React and React DOM 19.3.1 and Bun offline installation with scripts disabled. Copy [plain-note.ts](../../packages/checks/src/contracts/plain-note.ts) alone beside the consumer. Use strict checking with no emission, bundler resolution and TypeScript extension imports. Run the recorded consumer with Bun 1.5.0 after compilation. Verify the installed command type, the optional note string and every observed cell against the independent acceptance case.

## Native status

The [new import replay](evidence/native/sh-65-replay-a5a69ea5.json) keeps the [original comparison identity](evidence/native/sh-65-cases.json) and earlier [cb6a6a64](evidence/native/sh-65-replay-cb6a6a64.json), [ae581ae7](evidence/native/sh-65-replay-ae581ae7.json) and [742d9b2c](evidence/native/sh-65-replay-742d9b2c.json) observations. On fresh private copies, direct ZIP relationship and XML inspection found the original B3 text and B3 drawing anchor in both workbooks. The repaired SDK independently imported the retained Excel output at B3.

A fresh synthetic workbook at `a5a69ea5` has SHA-256 `bdb6238efed5979ce02320bcd345723364261ad7a6b27cb00ed72b98c89b52dd`. Independent XML inspection found the B8 and C8 notes, D8 discussion, all three drawing anchors and no E8 note. Excel 16.118 returned no open workbook for this file in two guarded attempts using the same location with POSIX and Mac paths. It had zero workbooks before and zero workbooks and windows afterward. The input hash stayed unchanged. No output, changed permission or confirmed cause was observed.

The fresh native Excel save and display remain open for both IDs. On a host with approved file access, inspect B8, C8, D8 and E8 in Excel, save a distinct copy, verify its drawing and comment relationships and import the copy through `reopenedNotes`. Require exactly the full expectations in the public workbook case. Keep the customer gate, owner decisions, transport evidence and all existing Office holds separate.

## Compatibility text after a converter removes a thread

LibreOffice Calc 25.2.4.3 saved the fresh input as `700c481466c21231e810994ab37577c52fee10e0fc3af47265a35f1a46a8a827`. Both real notes, all three drawing anchors and all three values remained. Calc dropped the D8 discussion part and kept the generated compatibility message in the legacy comment list. At `3c99c99f` the SDK surfaced this message as a plain note.

Import the exact legacy comment part from that file with no discussion part. Preserve B8 and C8. Do not expose D8 as a plain note or invent a replyable discussion. A missing discussion part, the precise reserved author identity format and the complete compatibility preamble including its initial comment label together identify this fallback. A name prefix, a GUID-shaped name, the bracketed first line, near-matching text and the full message with an ordinary author must each remain ordinary note data on their own. Keep suppressing actual linked fallbacks by root and cell.

### Repaired reader and current evidence

[The exact Calc part](../../packages/checks/src/contracts/orphaned-note.test.ts) reproduced [one failure](evidence/sh-65-8786e501-red.json) at `8786e501`. Eight controls preserved ordinary notes. At `aaf756ab26ecdd9b2bf864b6ff497c4d3f1ead0d` the reader recognizes the reserved author and full fallback heading together when the thread part is absent. The writer and reader share the heading. If a genuine note uses both the exact reserved identity and full generated heading in a file without discussions, those markers alone cannot distinguish it from a fallback. The observed converter loss is recorded explicitly.

The [Calc comparison](evidence/sh-65-aaf756ab-calc.json) verifies identical regenerated input bytes and independently inspected package contents. Importing the exact saved workbook now keeps both notes and all three values. D8 has no plain note. The converted file has lost its original replyable discussion. The direct SDK round trip retains it. The [retained Excel import](evidence/native/sh-65-replay-aaf756ab.json) also passed on the corrected reader. No fresh Excel observation is claimed.

The coordinator repeated the same isolated service case on `aaf756ab` from 04:28:05 to 04:28:10 UTC on 22 December 2026. The current [SH-65 samples](evidence/sh-65-aaf756ab-samples.json) and [command samples](evidence/cmd-spreadsheet-set-note-aaf756ab-samples.json) show a median of 15.51 ms, p95 of 23.16 ms and maximum of 47.48 ms. All 204 assertions passed. The earlier service results remain available above.

All 582 related tests across 15 files passed on the corrected reader, along with strict engine, browser and server types. Seven changed TypeScript files passed formatting. Targeted lint passed. The structural audit at `fe37d722` reported zero errors. A [fresh offline install](evidence/sh-65-fe37d722-installed.json) from the rebuilt archives passed the same strict consumer, including the author regression. Calling `reopenedNotes` from that installed project on the retained Calc bytes returned the same cells and confirmed the D8 discussion loss. The separate Excel check remains the restart point.

## F11 · One missing discussion among several

The [returned-file case](../../packages/sheet/src/returned/other-programs.test.ts#L38) keeps B1's discussion while removing A1's thread from the supplied workbook. At `8c67f3ba` that removal incorrectly produces an extra `putBack` for the author and another reader. A surviving thread elsewhere on the worksheet does not establish that the generated compatibility message at A1 is a new plain note.

Repeat this change in a public SDK workbook. A1 must have neither a note nor a discussion. B1 must still hold its discussion and refuse an overlapping note. Real notes from a `tc=` author and a GUID-shaped display name must survive on neighboring cells. The full fallback author and text signature applies per unmatched comment, regardless of how many discussions remain. Preserve the original F11 edit lists and warning counts, the complete Calc comparison and every near-match control.

### F11 results

The original test failed unchanged on `8c67f3ba`. The new [isolated failure](evidence/sh-65-b3a72b26-red.json) at `b3a72b26` found the removed thread's compatibility message at A1. That extra note was the difference that produced the unwanted `putBack` edits. Revision `ddf93e9d814e4180a3fc5aa330248d0a9b4cfac6` checks the author and complete message signature per unmatched cell. The earlier file-wide assumption is superseded. An unmatched entry with both exact reserved markers remains indistinguishable from a generated fallback.

All 34 cases across six focused files passed. All 169 returned-file cases passed, including the original F11 assertions also in the focused run. The [retained Excel re-import](evidence/native/sh-65-replay-ddf93e9d.json) and the [exact Calc output](evidence/sh-65-ddf93e9d-calc.json) passed their scoped checks again. No native application ran during this repair. The [offline consumer](evidence/sh-65-ddf93e9d-installed.json) verified the four freshly rebuilt packages, both workbook variants and the new F11 case with all five assertions. Only the server archive consumes the pre-existing app build. This focused trial installed no server archive. The fresh native Excel save remains open.

The isolated service collector repeated at 05:12:24–05:12:28 UTC on 22 December 2026. All 204 assertions passed. The latest [SH-65 observations](evidence/sh-65-ddf93e9d-samples.json) and [command observations](evidence/cmd-spreadsheet-set-note-ddf93e9d-samples.json) are the same 100 updates with median 15.98 ms, p95 19.41 ms and maximum 20.74 ms. The structural evidence audit returned zero errors.
