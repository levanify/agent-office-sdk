# SH-36 and SH-37 · Select and evaluate the same definition

Resolve a name on the active sheet before the workbook, ignoring letter
case and creation order. Local constants and functions also shadow global
ranges. A name on a different sheet must not hijack navigation or appear
in unqualified formula suggestions. The name box must only display a name
that resolves back to the selected cells. The Names panel lists all visible
definitions. Each row jumps to its own range or stays disabled when its
definition is not a range.

Use a saved function and a local input captured by LET with MAP, REDUCE and
SCAN. Check independent per-row and cumulative values, moving a reference
between sheets, deleting an override and recovering the shadowed value on
undo and redo. A cyclic value cannot be used as a current number. Editing
the cycle must recalculate its consumers. Keep terminating recursive
functions operational.

Compare typed reads after save and XLSX import. The editor's selected
sheet, value and suggestions must agree with access-controlled HTTP and
MCP reads. A repeated change must be applied only once. Keep release
measurements and native trials separate.
