# SH-62 · Use named cases alongside a sensitivity grid

SH-62 and the commands CMD-SPREADSHEET-SET-SCENARIO and CMD-SPREADSHEET-SET-SENSITIVITY-TABLE already have workbook behavior at `0cb6d41e`. The editor routes scenarios through the Table panel, so users with only the scenario and sensitivity commands cannot open saved scenarios. Offer a Scenarios entry from Formulas when the scenario command is available. Keep table and pivot permissions independent. Retain the existing sensitivity dialog.

Use 12 and 3 as inputs for the product plus 1. Compare a grid with prices 100 and 200 down the side and units 1 and 2 across the top to four independent direct calculations. The live inputs and output must remain 12, 3 and 37. Save a Base scenario. Change the inputs to 22 and 5 and verify the current result is 111. Inspect saved and current values, restore Base, undo and redo without disturbing the grid.

Exercise the browser using only cells, scenarios and sensitivity operations. Compare the installed typed action client, HTTP and MCP for discovery, grid creation, naming, retry, history, restart, stale edits, invalid and duplicate input, unauthorized access, privacy, restore, undo and redo. Retain the workbook import and export checks. Native host, performance and release decisions remain separate.

## Role check ordering

Require the same permission refusal when an editor-only edit happens to conflict with existing content. An authenticated commenter is permitted to discuss the workbook. Creating a sensitivity table over the existing grid as a commenter must still yield `not_allowed`. The distinct `would_cover` result remains appropriate for an authorized editor. Both attempts must leave the workbook unchanged.
