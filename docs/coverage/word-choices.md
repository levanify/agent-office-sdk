# DO-52 · Interactive Word choices

The control edit addresses a body paragraph by stable block ID or
address. Supply options and a selected value to append an inline Word
dropdown, or replace the choices of a dropdown already on the paragraph.
Set status to true for a status list. Omitting it retains the previous
kind. Send selected alone to choose by stable value. Send null alone
to replace the control with its current formatted words.

Use 2 to 32 distinct values and labels. Values start with an ASCII
letter or digit and allow letters, digits, dots, underscores and
hyphens up to 40 characters. Labels are single lines of 1 to 80
characters without leading or trailing whitespace. Reject missing or
unknown values, duplicate labels or values, ambiguous targets,
incompatible, locked or data-bound controls and invalid combinations.
Preserve neighboring content and native Word control identity. A
returned Word file may express the new selection through its displayed
label. Unknown controls must survive unchanged.

Use Insert, Choice or status to define values and labels, change a
selection and keep or remove its control. Prevent stale dialogs from
overwriting a later choice. Fetch the addressed paragraph as an object
to inspect documentControl with options, selected and status. Readers
without editing rights receive the visible label only. Preserve dated
reads. Check exported Word markup, reopen, moves, undo, redo, retries,
revisions, isolated access and invalid batches. Compare the installed
SDK, HTTP and MCP against explicit expected outcomes. Track native
Word and performance verification separately.

## Checked on 3b6b9dc09b028fde881ac2cf36a9fc14b1e6fd6e

The editor, engine and service types, lint and formatting passed.
The focused run passed 76 tests in eight files with 293 assertions,
including the stale browser dialog and 42 matching installed client,
HTTP and MCP comparisons. Before implementation, two local attempts
to add a choice failed and the imported dropdown had no typed reply.
The browser host initially rejected the unavailable command during
startup. Only the later browser run exercised its menu and controls.

The separate document T20 case failed on this branch with 40,389
characters against a strict limit below 40,000. Keep the limit and
repeat on combined sources. Native Word, performance, registration,
combined regressions and release validation remain open. The supported
editing target is one inline dropdown with a single displayed text
run in a main body paragraph.
