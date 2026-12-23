# Grouped records and elapsed time

## RT-10 and RT-33

Enable duration on the scalarFields profile. Accept elapsed hours, minutes and seconds as H:MM:SS, including hours greater than 24. Reject negative values, invalid minutes or seconds and unsafe totals. Preserve the original entered text and normalize to exact integer seconds. Let viewers display durations as total hours, days with a clock remainder or total seconds without changing stored values.

Support one or more distinct group dimensions, including nullable text, flags and option IDs. For object reads at a table, recordGroup names the dimensions and optionally a duration field and output unit. Apply the private filter and sort before grouping. Read complete subtotals even when rows span pages. Return each member's path of typed keys, field IDs, counts and optional elapsed totals. Preserve the first appearance order within a level and the sorted order of members at each leaf. Use the same grouping in the editor. Reject grouping hidden dimensions or a hidden measure when a caller asks for a column projection. Keep unauthorized callers out and bind continuations to the whole request and revision.

In the browser create and edit an elapsed field, verify totals after multiple days, show several units and undo the update. Compare equivalent reads, filtering, refused operations, pagination, retry, persistence and revision handling over the installed client, HTTP and MCP. A contact-only provider must continue to reject durations.

## Focused verification

The isolated case at d5b4d74f expected an accepted duration edit. The scalar profile refused it. The browser case also reproduced the loss of the grouping controls on an unsafe sum. At 1b13bdbf the duration profile accepts exact multi-day totals, the original contact profile still rejects these files and clearing a failed grouping restores the editable rows.

The clean focused run passed 26 tests in 13 files and 420 assertions. Each of 23 checks agreed across the offline installed SDK, HTTP and MCP. See the [elapsed comparisons](evidence/rt-10-1b13bdbf-integration.json) and [grouping comparisons](evidence/rt-33-1b13bdbf-integration.json). The changed files passed focused lint, formatting and strict browser, engine and server types. The combined action schema, shared evidence, performance and release gates remain open.
