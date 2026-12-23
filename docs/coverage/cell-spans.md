# DO-30 · Merged cells

## Contract

Use document.mergeTableCells on a rectangular range for a merge. Preserve the first cell identity and read nonempty cell content in row order. A split keeps that content in the first cell and restores the remaining grid positions as separate cells. Accept a retained anchor ID as the split target, even when earlier insertions have changed its row or column. A cell from another table, an unmerged anchor or a partial cut across another merge must return an invalid refusal without applying other edits in the batch. Preserve existing coordinate and range commands.

When fetching a table cell by place or ID, return documentCell with the enclosing table ID, anchor address, row span and column span. Spans are positive integers. Keep the field optional for older replies. Preserve the behavior of covered cells and historical reads. Expose the same dimensions in the editor, including vertical merges. Let the reader split the selected merged cell, move whole spans and undo or redo without losing paragraph order.

## Acceptance

Use a two-by-two rectangle inside a larger document table. Inspect it, reopen its DOCX and inspect again. Insert a row, split by retained cell ID, verify the resulting cells and undo. Verify vertical and horizontal OOXML properties independently. Check the actual editor selection and the saved result. Compare a prepared retry, stale edit, malformed region, viewer and unrelated tenant through the offline installed client, HTTP and MCP. Keep Word, performance and combined checks separate.

## Focused evidence

On `858ddef1dd8a10c4cea5456da536ec68ddd630be`, four assertions failed. The [response schema](evidence/do-30-858ddef1-schema-red.json) accepted a zero row span, [inspection](evidence/do-30-858ddef1-inspection-red.json) lacked the rectangle, the [split command](evidence/cmd-document-merge-table-cells-858ddef1-anchor-red.json) refused a retained ID and the [Table panel](evidence/do-30-858ddef1-panel-red.json) left the second row out of the selected range.

At `d71166871c23692be70851c4341efda84a73e8f0` all six focused cases passed with 78 assertions. The browser selected A2:B3, split it, verified paragraph identity and placement, undid and reloaded. The exported DOCX carried a grid span of two in both rows and a vertical restart followed by a continuation. Reopening preserved the four original paragraphs in order. Inserting a row moved the anchor to A3. A split by ID made four distinct editable cells and undo restored the original snapshot. The [installed and network clients](evidence/do-30-d7116687-integration.json) matched [33 results](evidence/do-30-d7116687-observations.json), including stale and denied requests.

A further 189 cases passed with 546 assertions. Replays matched all prior [task checks](evidence/do-13-d7116687-integration.json), [line-number checks](evidence/do-25-d7116687-integration.json) and [table-move checks](evidence/do-29-d7116687-integration.json). The server and browser type checks, source formatting and lint passed. The engine check still reports the two inherited PDF globals corrected separately in integration.

Keep DO-30 partial. Native Word and performance measurements, registration of the combined fetch contract and complete development and release verification remain open.
