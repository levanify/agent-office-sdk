# SH-31 · Basic totals

Start at `0c4ed2dc27c33352c0ea7b0b7cb0c5c8d2d7661d`. Preserve the
[original saved Excel answers](../../packages/sheet/src/calculator/excel-cases.data.ts)
for FN-SUM, FN-AVERAGE and FN-COUNT. In particular
`SUM(1E+16,1,-1E+16)` must stay zero. Avoid changing the order or rounding
of ordinary additions. No change to SUBTOTAL or conditional operations.

## Acceptance

Independent controls for a range with 1, 2, text 3, true and a blank
are 3, 1.5 and 2. Hiding the second row keeps its value in all three
ordinary totals. The array equivalent has the same results. Supplying
the first four values as individual arguments gives 7, 1.75 and 4.
When the second row instead divides by zero, only COUNT still yields
a number. An empty range gives zero, `#DIV/0!` and zero.

Check these values, header discovery, stale revisions, repeated edits,
undo and redo in a public workbook and after snapshot and XLSX reopening.
Inspect hidden-row metadata and worksheet caches before recalculation.

The ordinary sum and mean must distinguish an out-of-range final value
from overflow in a partial sum. Two payments x followed by an offset −x
have sum x and mean x/3. With only the two payments the mean is x even
if 2x cannot be represented. With two offsets both totals are zero.
Check x = ±10³⁰⁸, multiple rescalings, blocks and ranges, both date
systems and propagated errors. Retain the range traversal and work
budget. These identities are arithmetic controls pending native evidence.
