# SH-62 · Use named cases alongside a sensitivity grid

SH-62 and the commands CMD-SPREADSHEET-SET-SCENARIO and CMD-SPREADSHEET-SET-SENSITIVITY-TABLE already have workbook behavior at `0cb6d41e`. The editor routes scenarios through the Table panel, so users with only the scenario and sensitivity commands cannot open saved scenarios. Offer a Scenarios entry from Formulas when the scenario command is available. Keep table and pivot permissions independent. Retain the existing sensitivity dialog.

Use 12 and 3 as inputs for the product plus 1. Compare a grid with prices 100 and 200 down the side and units 1 and 2 across the top to four independent direct calculations. The live inputs and output must remain 12, 3 and 37. Save a Base scenario. Change the inputs to 22 and 5 and verify the current result is 111. Inspect saved and current values, restore Base, undo and redo without disturbing the grid.

Exercise the browser using only cells, scenarios and sensitivity operations. Compare the installed typed action client, HTTP and MCP for discovery, grid creation, naming, retry, history, restart, stale edits, invalid and duplicate input, unauthorized access, privacy, restore, undo and redo. Retain the workbook import and export checks. Native host, performance and release decisions remain separate.

## Role check ordering

Require the same permission refusal when an editor-only edit happens to conflict with existing content. An authenticated commenter is permitted to discuss the workbook. Creating a sensitivity table over the existing grid as a commenter must still yield `not_allowed`. The distinct `would_cover` result remains appropriate for an authorized editor. Both attempts must leave the workbook unchanged.

## Focused results

- At `3d9cac43`, the browser computed the correct grid and preserved the input cells, then found no [Scenarios entry](evidence/sh-62-3d9cac43-red.json). Commit `47c2090d` adds the entry independently of table access.
- At `af43d4a3`, an occupied grid produced [the wrong refusal for a commenter](evidence/sh-62-af43d4a3-red.json). The preflight check in `packages/server/src/actions/edit.ts` came from `ebd38c21` and was applied at `4d8b6af7`. The guard owner maintains ACTION-EDIT. The existing editor conflict result remains intact.
- The [SH-62 comparison](evidence/sh-62-4d8b6af7-integration.json), [scenario command](evidence/cmd-spreadsheet-set-scenario-4d8b6af7-integration.json) and [sensitivity command](evidence/cmd-spreadsheet-set-sensitivity-table-4d8b6af7-integration.json) bind the same 96 observations from the installed client, HTTP and MCP. The [SH-51 comparison](evidence/sh-51-4d8b6af7-integration.json) was repeated for the changed toolbar. The seven focused files passed 27 tests and 272 assertions. Browser and server strict types, focused lint and formatting passed.
- Full XLSX retained both named cases and the two-input formula through reimport. Updating an axis changed the results after reopening. The numbers-only copy omitted both scenario records and the table formula. Native Excel, performance and combined checks remain unqualified.

SH-62 is newly assessed as partial under the expanded owner scope. No operation schema, version or protected reference changed for these commands.
