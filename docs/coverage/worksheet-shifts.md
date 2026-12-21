# S05 · Refuse unsafe shifts in imported worksheets

An imported workbook may contain opaque references to cells anywhere in the file. Before a structural edit, identify each unsupported relationship or worksheet extension and refuse the operation with `unsupported` and a message naming the part. Detect a worksheet extension by the URI on its own `ext` element. The spreadsheet XML shape allows the URI to be absent. A missing identifier or one found only in a descendant cannot establish that it is safe to move cells. Identify an unnamed extension by the worksheet path and extension list.

Import small spreadsheet packages through the SDK, save and reopen them, and exercise row and column insertion, deletion and movement, single-cell shifts, moving cells, sheet rename and sheet deletion. Check slicers, form controls, imported pivot tables, newer charts and unknown extensions. An unsafe edit must roll back earlier writes in its batch without a revision or saved-byte change. Unrelated ordinary cell writes must remain possible. Whitespace in a list of recognized extensions must not block a safe shift.

These are local engine and package tests for S05 and the CMD-SPREADSHEET-INSERT-ROWS guard. They do not supply an Excel judgment about rendered or recalculated output.
