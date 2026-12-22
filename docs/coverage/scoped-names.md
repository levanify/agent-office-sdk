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

## SH-44 and CMD-SPREADSHEET-SET-NAME · Recursive function prerequisite

A named LAMBDA can call itself in its body. A terminating recursive sum
of the first five integers equals 15 both before and after XLSX exchange.
Allow it when first defined and when called from a cell. Continue to
reject unrelated unknown names, including inside unselected branches.
A value cycle among already defined names must invalidate the existing
result. When an agent writes a new consumer, distinguish a circular value
dependency from a missing definition and refuse the change as unsupported.
Editing one definition back to a number restores its existing consumers.
The runtime's existing depth and work limits still apply.
