# DO-36 · Convert delimited paragraphs and tables

In the Insert menu, open Table. For ordinary text, convert the selected paragraphs, including the paragraph containing a lone caret. Inside a table, convert that table to plain text. Name the delimiter and show that styling is removed. Keep adjacent content in place. A conversion is one undoable document edit.

Extend addTable with a distinct convert variant. Choose direction toTable with from and optional through naming whole contiguous paragraphs in document order. For toText, give the table address or ID. Choose delimiter tab, comma, semicolon or pipe explicitly in either direction. Ordinary addTable placement stays unchanged.

A line break starts a record unless it falls inside a quoted field. Inside quotes, double a quote to represent one literal quote. Quote output containing the delimiter, a quote or a line break. Preserve untrimmed text, empty and trailing fields, blank records in single-column data and multiline values. Use one column count throughout. A converted table starts without a heading or total row. Support ordinary paragraphs and rectangular tables within the main body. Reject incomplete quotes, extra characters after a closing quote, inconsistent widths and output exceeding 200,000 characters, 5,000 lines, 63 columns or 60,000 cells.

Refuse cross-container ranges, merged or nested grids, protected or linked content, fields, tracked changes and marks whose structure cannot survive plain text. Never infer a formula from a leading equals sign. Verify both directions with real document bytes, reload, undo, stale and duplicate requests, rollback and access across the offline installed client, HTTP and MCP. Keep native Word and performance proof separate.
