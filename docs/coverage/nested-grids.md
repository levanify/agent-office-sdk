# DO-33 · Nested document tables

Append a table inside an existing cell with addTable and `where: { inside: "table 1 A2" }`. Accept a stable cell ID too. Keep existing start, end, before and after semantics. Retain existing cell contents, leave a paragraph between adjacent tables and end the cell with a paragraph. Size the new grid for the host cell. Refuse missing, non-cell and covered targets before editing.

Address a child by its one-based position among tables in that cell, for example `table 1 A2 table 2 B1`. Each step must remain inside its named parent. Support another table, a row or a paragraph below an inner table. Keep the original flattened paragraph numbers as lookup aliases. Current inspection and editor links must identify the actual inner cell across insertions and moves. Retain the original historical display.

Limit new placements to 32 table levels including the outer grid, to bound recursive layout well below the XML reader's 1,000-element limit. Apply the same bound to the existing paragraph placement, block insertion and move paths. Do not truncate or discard deeper imported content.

Open a DOCX with duplicate inner and outer labels. Edit only the requested cell, create another grid, restructure rows and columns, undo and redo, then reopen and compare the saved hierarchy. Check browser creation, selection and reload. Compare installed SDK, HTTP and MCP results for permissions, retries, stale writes and rollback. Keep Word and performance comparisons separate.

## Focused evidence

On `ecc5909ab9ca8c88287252a27d9ae0b38b3680fd` the reader [refused the inner address](evidence/do-33-ecc5909a-address-red.json), the command [refused the explicit cell](evidence/do-33-ecc5909a-append-red.json) and ordinary block insertion [accepted level 33](evidence/do-33-ecc5909a-depth-red.json). The last case stopped before the move. A separate [two-level move](evidence/do-33-83421cb1-move-red.json) on the same pre-fix sources also reached level 33.

At `82b6a658ddd286c9d7a67d840c993dd2182a9aad`, seven focused tests passed with 73 assertions. The imported inner label moved to B2 after both axes changed. Reopening retained the outer label and the sibling grid. A moved subtree reached level 32 intact and refused level 33. The browser typed into a new child table and followed that cell through column insertion and reload. All [33 client observations](evidence/do-33-82b6a658-integration.json) matched across the installed SDK, HTTP and MCP.

The 144 regression cases passed with 781 assertions, including replay and undo of all 241 dated histories. Rechecked 147 distinct client observations across [tasks](evidence/do-13-82b6a658-integration.json), [line counters](evidence/do-25-82b6a658-integration.json), [grid moves](evidence/do-29-82b6a658-integration.json), [merges](evidence/do-30-82b6a658-integration.json) and the shared [style](evidence/do-31-82b6a658-integration.json) and [pagination](evidence/do-32-82b6a658-integration.json) comparison. Server and browser type checks, lint and format passed. Combined engine checks, contract registration, native Word, performance evidence and full verification remain open.
