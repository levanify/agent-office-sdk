# Spreadsheet validation and dropdowns

## SH-24 and CMD-SPREADSHEET-SET-INPUT-RULE

A checked multi-cell write must judge custom formulas and dropdown sources against the proposed values together. A previously blank limit cannot make a new rule disappear. A replaced option cannot validate a stale choice. A failed paste reports every offending position, restores all cells and calculations and rolls back earlier edits in the batch. Cover direct entry, external paste, internal copying and SDK, HTTP and MCP writes with validation enabled. Preserve warning behavior for older unchecked writes.

Locate rules by their current cell regions, keeping disjoint fragments after replacing part of a rule. Removing a numbered rule cannot erase another rule. Check that undo restores an interactive dropdown, that moved formulas have the right base cell and that a second sheet can supply the list. Verify through actual workbook bytes and explicit cell inspection, including current bounds, severity, prompts and permitted choices. Keep rule details for authorized editors. Check protection, read-only clients, concurrent updates and retries.
