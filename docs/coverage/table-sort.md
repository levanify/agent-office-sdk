# DO-34 · Sort rows in a document table

Use setTableLayout with a table address or ID and a sort request. Specify columns in priority order with a one-based column, ascending or descending direction and optional auto, text or number type. Choose en-US, de-DE or fr-FR for numeric punctuation. Use en-US and auto when omitted. Compare text with the existing deterministic document text order. Automatic sorting compares signed decimals, grouped values and percentages numerically, then text. Keep blank cells last and equal keys in original order. Number-only sorting refuses nonnumeric text.

Keep the repeated heading rows, a styled first row and a marked total row in place. The optional header count can protect extra leading rows. Carry a vertical merge as one group using keys from its first row. Preserve full row XML, hyperlinks, comments and retained cell identities. Refuse duplicate or out-of-range columns, a header cutting a merge, body rows wrapped in controls and a simultaneous move or other layout changes. Invalid requests leave no change behind.

Sort on the Table panel and inspect the moved selection after reload. Exercise a mixed numeric column and secondary text key, stable ties, locale differences, spans, undo, retry, stale and denied writes. Compare persisted DOCX order and links, then reopen it. Exercise the installed SDK, HTTP and MCP independently.

## Focused evidence

At `e77443ea9b989212c49a65ff7b7914286d8b13da`, [mixed values](evidence/do-34-e77443ea-mixed-red.json) and [merged groups](evidence/do-34-e77443ea-span-red.json) were refused. The [Table panel](evidence/do-34-e77443ea-panel-red.json) lacked the sort controls. The first implementation left all rows in place because the block text reader received a cell container. Its replacement reads paragraphs within the cell. The same tests then passed with unchanged expectations.

At `f82fde8838af6d4b949c615281f0e9f970b86b94` the focused run passed 138 cases with 730 assertions. A linked row remained linked after DOCX export, and reopening preserved the order. Numeric comparisons retained decimals beyond floating-point precision, negative values and percentages. The browser selected the German number format, sorted, followed the moved selection, undid the sort and reloaded the descending order.

[33 comparisons](evidence/do-34-f82fde88-integration.json) matched for French numeric grouping, stable ties, retry, stale revision, invalid rollback, viewer refusal and tenant isolation. The same revision reproduced [30 grid movement](evidence/do-29-f82fde88-integration.json) and [33 merge](evidence/do-30-f82fde88-integration.json) observations. Browser and server types, lint and formatting passed. Keep the row partial pending combined engine checks, contract registration, full verification, Word and timing results. Locale determines number punctuation. Text follows the shared document comparator.

The panel and the active address must refer to the same selected item as soon as a sort moves it. Apply this to locally displayed changes, remote editing and undo. An explicit URL selects the named cell. A bare URL must use the document's default selection. Background tabs must never replace another file's current URL.

At `36991ef75e2ac1dd5a8bf9c87c2bb32f4a99000b` a [settled paragraph link](evidence/do-34-36991ef7-settled-red.json) still indicated B2 while the panel displayed B3. The first remote edit fix compared acknowledged revisions, which lag the locally sorted view. The [combined focused run](table-fields.md) used the local view version for this comparison and preserved the server revision for agent edits. The original sort and reload case, both additional local sort cases, and [33 client comparisons](evidence/do-34-06b1d4b1-integration.json) passed on that revision.
