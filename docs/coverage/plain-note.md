# Plain notes on a spreadsheet

## SH-65 and CMD-SPREADSHEET-SET-NOTE

The [original S26 case](../capabilities.md#L126) separates 1,481 old notes from modern discussions. The [roadmap acceptance](expanded-plan.md#L653) and [source mapping](expanded-plan.md#L1411) require a persistent plain note with an anchor that moves, including conflicts on copy. Apply the [inspection rules](standard.md#L119) and the registered command's removal, refusal, undo and retry criteria. A valid display name beginning with `tc=` must not turn an ordinary author's note into an Excel discussion placeholder. Even a name that looks like a thread identifier cannot establish the existence of a thread on another cell.

Exercise the public workbook boundary with independently chosen values and addresses. Keep a populated cell, an empty cell bearing a note and a separate discussion. After a row insertion, inspect the moved notes by identity and place. Keep values intact on null removal, undo and redo. Refuse malformed input, a stale write and a copy or direct edit that would place a note on a discussion. Check both directions of mutual exclusion, full and clean XLSX output and import. Include a separately installed typed consumer. The service, agent and editor workflows use separate cases.

## Native comparison

The original [Excel 16.118 receipt](evidence/native/sh-65.json) and [recorded row](evidence/native/sh-65-cases.json) identify the moved empty Sheet1!B3 note by its input and saved file hashes. [The later import](evidence/native/sh-65-replay-742d9b2c.json) rechecked that saved workbook. Preserve the files, hashes, expected text and comparison identity. Distinguish a repeated import from a new Excel save.

Use a new synthetic file with moved notes and a separate discussion. Inspect the saved artifact independently of the SDK, then import it through the SDK. Check the exact addresses, text and values, the absence of removed notes and the separation of threaded comments. Never retain private file content. The automated suite may prepare and inspect files but must never launch Office.

## Performance

Use the [local server budget](expanded-plan.md#L531) and [raw comparison requirements](standard.md#L132). Time at least 100 successive changes of a single plain note on a 20,000-cell workbook through local service acknowledgement. Include the full wait for each reply. Check that the final text matches the last update, revisions advance once and the underlying value remains intact. Record every sample in milliseconds. The nearest-rank 95th percentile must stay strictly below 50 ms. Preserve the existing E09 server and R04 editor checks independently.
