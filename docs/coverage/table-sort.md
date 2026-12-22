# DO-34 · Sort rows in a document table

Use setTableLayout with a table address or ID and a sort request. Specify columns in priority order with a one-based column, ascending or descending direction and optional auto, text or number type. Choose en-US, de-DE or fr-FR for numeric punctuation. Use en-US and auto when omitted. Compare text with the existing deterministic document text order. Automatic sorting compares signed decimals, grouped values and percentages numerically, then text. Keep blank cells last and equal keys in original order. Number-only sorting refuses nonnumeric text.

Keep the repeated heading rows, a styled first row and a marked total row in place. The optional header count can protect extra leading rows. Carry a vertical merge as one group using keys from its first row. Preserve full row XML, hyperlinks, comments and retained cell identities. Refuse duplicate or out-of-range columns, a header cutting a merge, body rows wrapped in controls and a simultaneous move or other layout changes. Invalid requests leave no change behind.

Sort on the Table panel and inspect the moved selection after reload. Exercise a mixed numeric column and secondary text key, stable ties, locale differences, spans, undo, retry, stale and denied writes. Compare persisted DOCX order and links, then reopen it. Exercise the installed SDK, HTTP and MCP independently.
