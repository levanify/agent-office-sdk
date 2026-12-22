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
