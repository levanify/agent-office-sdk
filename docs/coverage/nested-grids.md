# DO-33 · Nested document tables

Append a table inside an existing cell with addTable and `where: { inside: "table 1 A2" }`. Accept a stable cell ID too. Keep existing start, end, before and after semantics. Retain existing cell contents, leave a paragraph between adjacent tables and end the cell with a paragraph. Size the new grid for the host cell. Refuse missing, non-cell and covered targets before editing.

Address a child by its one-based position among tables in that cell, for example `table 1 A2 table 2 B1`. Each step must remain inside its named parent. Support another table, a row or a paragraph below an inner table. Keep the original flattened paragraph numbers as lookup aliases. Current inspection and editor links must identify the actual inner cell across insertions and moves. Retain the original historical display.

Limit new placements to 32 table levels including the outer grid, to bound recursive layout well below the XML reader's 1,000-element limit. Apply the same bound to the existing paragraph placement, block insertion and move paths. Do not truncate or discard deeper imported content.

Open a DOCX with duplicate inner and outer labels. Edit only the requested cell, create another grid, restructure rows and columns, undo and redo, then reopen and compare the saved hierarchy. Check browser creation, selection and reload. Compare installed SDK, HTTP and MCP results for permissions, retries, stale writes and rollback. Keep Word and performance comparisons separate.
