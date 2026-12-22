# DO-30 · Merged cells

## Contract

Use document.mergeTableCells on a rectangular range for a merge. Preserve the first cell identity and read nonempty cell content in row order. A split keeps that content in the first cell and restores the remaining grid positions as separate cells. Accept a retained anchor ID as the split target, even when earlier insertions have changed its row or column. A cell from another table, an unmerged anchor or a partial cut across another merge must return an invalid refusal without applying other edits in the batch. Preserve existing coordinate and range commands.

When fetching a table cell by place or ID, return documentCell with the enclosing table ID, anchor address, row span and column span. Spans are positive integers. Keep the field optional for older replies. Preserve the behavior of covered cells and historical reads. Expose the same dimensions in the editor, including vertical merges. Let the reader split the selected merged cell, move whole spans and undo or redo without losing paragraph order.

## Acceptance

Use a two-by-two rectangle inside a larger document table. Inspect it, reopen its DOCX and inspect again. Insert a row, split by retained cell ID, verify the resulting cells and undo. Verify vertical and horizontal OOXML properties independently. Check the actual editor selection and the saved result. Compare a prepared retry, stale edit, malformed region, viewer and unrelated tenant through the offline installed client, HTTP and MCP. Keep Word, performance and combined checks separate.
