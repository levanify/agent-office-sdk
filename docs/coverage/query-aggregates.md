# SH-35 and FN-QUERY · Totals within a filtered group

Apply [the ordinary totals rule](totals-v1.md) to each group after
filtering. In a group with payments x, x and −x, SUM returns x and AVG
returns x/3 even if the intermediate 2x exceeds the numeric range. With
two payments x the mean is x and the unrepresentable sum returns #NUM!.
Exercise both signs, each epoch, references and inline arrays. Preserve
existing sequential rounding, error propagation, COUNT on nonempty
text, MIN, MAX, predicates, group order and header behavior.

In a typed workbook and a linked editor session, query a schedule with
mixed values, then insert a qualifying row, check the changed order and
extent, replay, undo and redo. Verify discovery, access boundaries,
invalid inputs and echo on saved snapshots and XLSX reimport. Confirm
the original SQLite examples against unchanged expected values. QUERY is
an extension. Our own recalculation after XLSX import cannot demonstrate
that an external application can evaluate it.

## Focused evidence

At 3feb975b both the engine and public workbook returned #NUM! for a
representable sum and mean. The grouped path checked the running total
after an overflowing addition. e89255d7 shares scaled addition with
SUM and AVERAGE, keeping the scale outside the mean until division.
The final sum still refuses unrepresentable results. The original SQLite
examples, the two new previously failing cases and related workbook tests
passed in 128 cases with 354 assertions. The six retained comparisons
for SUM, AVERAGE and COUNT also passed.

At d532aa8f the isolated Chromium test passed 20 assertions including
the HTTP and MCP insertion, permission checks, undo, redo and a new XLSX
copy. The test site advertises both setCells and insertRows. An earlier
test setup omitted the second operation, and discovery correctly refused
it. Strict engine and server types, lint, format and all five affected
proof histories passed. Combined release and performance evidence remains
outstanding.
