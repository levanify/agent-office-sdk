# DO-36 · Convert delimited paragraphs and tables

In the Insert menu, open Table. For ordinary text, convert the selected paragraphs, including the paragraph containing a lone caret. Inside a table, convert that table to plain text. Name the delimiter and show that styling is removed. Keep adjacent content in place. A conversion is one undoable document edit.

Extend addTable with a distinct convert variant. Choose direction toTable with from and optional through naming whole contiguous paragraphs in document order. For toText, give the table address or ID. Choose delimiter tab, comma, semicolon or pipe explicitly in either direction. Ordinary addTable placement stays unchanged.

A line break starts a record unless it falls inside a quoted field. Inside quotes, double a quote to represent one literal quote. Quote output containing the delimiter, a quote or a line break. Preserve untrimmed text, empty and trailing fields, blank records in single-column data and multiline values. Use one column count throughout. A converted table starts without a heading or total row. Support ordinary paragraphs and rectangular tables within the main body. Reject incomplete quotes, extra characters after a closing quote, inconsistent widths and output exceeding 200,000 characters, 5,000 lines, 63 columns or 60,000 cells.

Refuse cross-container ranges, merged or nested grids, protected or linked content, fields, tracked changes and marks whose structure cannot survive plain text. Never infer a formula from a leading equals sign. Verify both directions with real document bytes, reload, undo, stale and duplicate requests, rollback and access across the offline installed client, HTTP and MCP. Keep native Word and performance proof separate.

## Focused evidence

At `58d4f273` the document engine refused [text to table](evidence/do-36-58d4f273-grid-red.json) and [table to text](evidence/do-36-58d4f273-text-red.json). The [conversion button](evidence/do-36-58d4f273-panel-red.json) was absent. Both directions now use the same strict command input. While the first client run passed conversion, it exposed a discovery regression for older nested table placement. The discovery schema now indexes the existing and new fields from their shared definitions while retaining the two separate input alternatives.

At `ee822604a3a70b3f2185c091d93678c10f80bc33`, 157 focused tests passed with 777 assertions. The browser converted two semicolon-separated paragraphs, reopened the grid, restored the text and undid the conversion. The previous nested insertion browser case also passed. DOCX export and reopen preserved a quoted tab, a multiline value, literal quotation marks, formula-like text and empty fields. Tests confirmed refusal of destructive conversion of formulas, comments and nested tables.

[33 conversion comparisons](evidence/do-36-ee822604-integration.json) and [33 nested table comparisons](evidence/do-33-ee822604-integration.json) matched across the offline installed client, HTTP and MCP. Server and browser types, lint and formatting passed. Conversion deliberately targets plain text in the main body. The row remains partial pending shared contract registration, integrated engine checks, full checks, native Word comparison and performance qualification.
