# SH-45 and SH-61 · Iteration and bounded goal seek

For a freshly evaluated circular component with iteration enabled,
report an optional iteration on each participating cell. Record the
actual number of rounds including the first evaluation, the maximum
absolute change across the last round and whether the existing stopping
test succeeded (converged) or the round limit was reached (limit).
Omit a nonfinite residual. Neither invent a report from saved values
nor change existing calculation results. Remove stale reports when the
formula or component changes. In the calculation dialog, show the
current selected cell's own result. Do not expose other cell addresses.

Verify convergent, divergent, coupled and multiple-root cases with the
workbook's thresholds. Preserve cached starts and Office settings.
Exercise narrow and invalid metadata as well as SDK, HTTP and MCP reads.

The editor's single-input goal seek accepts optional lower and upper
bounds, positive tolerance and an integral attempt budget from 1 to 1000.
Keep omitted settings at the current solver defaults. Only an accepted
solve may change the workbook. Test a payment target, refusal outside
bounds, no mutation, undo, redo and a retried solve through authorized
transports. Leave the search algorithm and reference answers intact.

## Focused checks

At abc6668e three failures showed that typed reads had no iteration
report and accepted invalid metadata. The SDK no-solution test already
passed, including the byte comparison. At dfccaa26 neither editor
disclosure was present. Implementation 6e20e242 and ad65c9ec passed
four engine and contract cases, 46 neighboring cases and two browser
cases with 31 assertions and isolated database cleanup. These included
the retained multi-root and loop tests.

A further case at e28def5d exposed a trial-only regression. The accepted
result of 3.875 stayed intact after an impossible solve, but its report
changed from five rounds and 0.125 to one round and 0.0625. At 52ba0f01
trial rollback restores the prior iteration details as well as values.
The follow-up run passed four SDK and 27 circular, undo, sensitivity
and trial cases. Focused formatting, lint, engine, browser and server
types passed. Twelve proof records checked against 248 files.

Reports describe the most recent live evaluation. They are not written
as native Office evidence. The combined schema and release checks,
including SH-65, BO-01 and RT-01, remain outstanding.

## SH-45 · Settings in other file formats

The switch, the limits and the working circle survive an exchange through XLS and ODS as well as XLSX. A person who changes an input in the copy gets a new converged answer and no circular reference error.
