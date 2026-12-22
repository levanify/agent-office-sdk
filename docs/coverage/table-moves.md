# DO-29 · Move table rows and columns

## Contract

Extend document.setTableLayout with an optional move. Its axis is row or column. The integer positions from and to are one-based. Count defaults to one. The block begins at to in the final order. Apply any accompanying sizes and heading count to that order. Keep the existing row, column, cell and paragraph IDs and the widths of moved columns. Keep the repeating header band at the top. A complete merged region moves with its content. Refuse a move that would split a merge or move only part of it, an out-of-range interval or a move that would lose structural markup. The file and revision stay unchanged after refusal.

In the Table panel move the selected rows up or down and columns left or right. The selection follows the same underlying content. Disable moves past the edges. Reopen and undo the result. Unrelated sessions cannot inspect the grid. A viewer cannot reorder it.

## Acceptance

Move the third row to second place and insert a column before the second one. Read the original B3 cell in C2 under its previous ID. Move its column to the first position and check identity after undo and redo. Check widths, retained values, repeated headings and merged regions on DOCX reopen. Exercise refused moves, stale edits and replay of the same request. Compare independent cell IDs and content across the installed SDK, HTTP, MCP and the editor.

## CMD-DOCUMENT-SET-TABLE-LAYOUT · Stable source

The move source may also be the stable cell ID from a fetch object reply. Resolve its current row or starting column within the selected table before applying the move. This lets a caller reuse a known ID after another edit inserts columns. Refuse a foreign table cell, a missing ID or an incomplete merged range without changing the file. The destination remains a one-based final position.
