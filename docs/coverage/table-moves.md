# DO-29 · Move table rows and columns

## Contract

Extend document.setTableLayout with an optional move. Its axis is row or column. The integer positions from and to are one-based. Count defaults to one. The block begins at to in the final order. Apply any accompanying sizes and heading count to that order. Keep the existing row, column, cell and paragraph IDs and the widths of moved columns. Keep the repeating header band at the top. A complete merged region moves with its content. Refuse a move that would split a merge or move only part of it, an out-of-range interval or a move that would lose structural markup. The file and revision stay unchanged after refusal.

In the Table panel move the selected rows up or down and columns left or right. The selection follows the same underlying content. Disable moves past the edges. Reopen and undo the result. Unrelated sessions cannot inspect the grid. A viewer cannot reorder it.

## Acceptance

Move the third row to second place and insert a column before the second one. Read the original B3 cell in C2 under its previous ID. Move its column to the first position and check identity after undo and redo. Check widths, retained values, repeated headings and merged regions on DOCX reopen. Exercise refused moves, stale edits and replay of the same request. Compare independent cell IDs and content across the installed SDK, HTTP, MCP and the editor.

## CMD-DOCUMENT-SET-TABLE-LAYOUT · Stable source

The move source may also be the stable cell ID from a fetch object reply. Resolve its current row or starting column within the selected table before applying the move. This lets a caller reuse a known ID after another edit inserts columns. Refuse a foreign table cell, a missing ID or an incomplete merged range without changing the file. The destination remains a one-based final position.

## Focused evidence

At `2c6aa958` the document [refused the row move](evidence/do-29-2c6aa958-retained-grid-red.json). After the first implementation the browser followed the selected paragraph through both axes and undo, then opened A1 on reload. The [browser comparison](evidence/do-29-d9ef2b54-table-panel-red.json) at `d9ef2b54` found the URL saved only the table. The document address reader could resolve the bare paragraph ID but lost the nested path, so the host fell back to its table address. The reader now resolves an exact nested path before fallback.

The typed fixture was updated to state the default heading and total-row settings explicitly. At `464f166f` the [stable cell source](evidence/do-29-464f166f-grid-anchor-red.json) was still refused. The [command case](evidence/cmd-document-set-table-layout-464f166f-grid-anchor-red.json) checks both axes and a cell from a different table. The resolver now looks up the retained ID inside the requested table.

The clean product revision `c63f33d7838b08df762cff48839f4f7f2b12181e` passed 113 tests across 11 files with 284 assertions. The browser reopened B2. Merged-cell tests cover a rectangular block, both axes, rollback and DOCX import. The [client report](evidence/do-29-c63f33d7-integration.json) links [30 observations](evidence/do-29-c63f33d7-observations.json) across the installed client, HTTP and MCP. Strict engine, browser and server checks, lint and formatting passed.

Moves that would split a merge, cross a content control or create a gap in an irregular grid are refused. Native Word comparison, quiet measurements, shared contract registration and the combined checks are pending.
