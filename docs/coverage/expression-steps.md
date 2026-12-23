# SH-46 · Explain a calculated scalar expression

For an explicit single-cell object read, include an optional evaluation
on the inspected formula cell. The Trace panel offers the same ordered
steps, one at a time, with previous and next controls. Restart on a
different cell or edit. Keep existing source traces, watches and range
and search replies separate.

Explain direct cell reads, arithmetic, signs, percentages, comparisons
and groups over numbers, booleans, blanks and calculation errors. Use
the workbook parser and operator rules, including workbook precision
and precedence. Preserve step order within chains and for nested
expressions. Label the input cells, arguments and result. Include a
single result for a constant. Check the final result against the current
calculated value. Inspection must not recalculate the workbook, read
outside data, modify the revision or create undo entries.

Show an explicit reason and no partial steps for restricted cells,
unsupported syntax, noncurrent results, cycles or a budget limit.
Never expose hidden sheets, hidden lines, protected hidden cells,
restricted ranges or linked values through a step. Omit function calls,
indirect references, arrays, ranges and text operands in this scalar
scope. Bound each explanation at 256 tokens and 64 steps.

Verify typed SDK inspection, HTTP and MCP, a changed precedent, errors,
refusals and invalid reply forms, viewer and organization boundaries,
undo and XLSX reopening. Check the Trace panel across an edit.

## Focused verification

At 80b4d176 the reader and SDK returned no evaluation and the reply
accepted invalid steps. At dde76ab4 the browser listed inputs but
showed no first step. All six failing cases passed after 1363d407.
At 239fe26e both additional controls passed for linked cells, hidden
lines and sheets and an iterative result. Tests use actual arithmetic
and the existing workbook parser. The final value must match exactly.

The isolated browser made 31 assertions on the live editor, HTTP and
MCP. It read the same formula as a viewer, refused unauthorized access,
checked a single-cell reply under 4 KiB, advanced, went back and reset
after an edit and undo. An XLSX copy recalculated after its input
changed. Targeted lint, format and all three type projects passed.
The watch, trace and editor command reruns passed 20 cases. Two
additional SDK regressions passed for selective refresh and goal seek.

SH-46 and four affected object reader IDs passed focused proof checks.
The watch command needs the coordinator's subsequent command pin.
The shared server fetch and editor action bindings, range policy
measurements, native comparisons, performance and combined release
checks remain open. This evaluator excludes function calls, arrays,
text, ranges and precision-as-shown workbooks.
