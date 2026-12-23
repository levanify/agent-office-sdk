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

## Focused verification

ecf5a862 showed a workbook name on a cell where a local function hid it.
f6ec33ed reproduced refusal of the terminating recursive function and the
incorrect missing-name diagnosis of an existing cycle. 21d7e797 retains
the runtime work limits and checks the definition path before reporting
a missing name. A recursive name is admitted only as an unqualified call
in its own LAMBDA body. 224a07cb indexes addresses by scope and uses the
calculator's resolver when a user types a name.

The Chromium failure at d1f825d6 selected East and 7 instead of Sheet1
and 5. The test at 1d9fede0 added the built-in QUOTIENT suggestion, which
also starts with Quot. At f866ff9c the test waited for the delayed
accessibility grid after separately checking the active sheet. The
unfixed editor still chose East. These three test commits are retained
as diagnostic history. The browser case is recorded as a passing
regression only, since its final test title already existed before
f866ff9c. The unchanged first-failure receipts come from the isolated
editor unit and public SDK cases.

36 engine and SDK cases passed (269 assertions), 8 editor cases passed
(1,503 assertions), and the isolated browser, PostgreSQL, HTTP and MCP
workflow passed (27 assertions). Strict engine, server and browser types,
lint, formatting and six affected histories passed. An independent native
round trip, performance and combined release checks remain outstanding.
The recursive function case covers a prerequisite of SH-44. It does not
close the full import and registration workflows.
