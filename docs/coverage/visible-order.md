# Ordering and filtering by what users see

## Stable ordering

SH-19 and CMD-SPREADSHEET-SORT require one permutation of visible records. Preserve the heading, manual hiding and surrounding cells. Use the next key for ties, retain input order when every key ties, and place blanks last in either direction. Verify identity with distinct record names, row-relative formulas, absolute dependencies, notes and hyperlinks. An annotation crossing the edge of a selected range must follow its moved cells without moving excluded cells. Verify undo, redo, refusal without partial mutation, XLSX reopen and client retry.

SH-23 requires sorting by the rendered fill or font of each original cell. Apply table and conditional styles in display order, including stop and formula rules. Repeated levels on one column form an ordered palette. Keep unknown colors last in the ascending palette, preserve the existing descending option to put a match last and take the entire snapshot before moving any row. Compare the visible colors after recalculation. The editor must describe the effective colors accurately.

## Filter masks

SH-20, SH-21 and CMD-SPREADSHEET-SET-FILTER must intersect inclusion and date predicates independently of manual hiding. Clearing or replacing a filter preserves manually hidden rows, including hidden values excluded by the filter. Check shared, table and private masks against the same effective colors as ordering. Refresh color masks when a rule changes. Preserve undo, redo, command validation and editing rights. Compare the SDK, HTTP, MCP and editor. Retain native Excel and performance qualification as separate gates.

## Overlapping visibility reasons

When a row is both hidden by hand and rejected by a filter, SUBTOTAL with function 9 counts only values accepted by the filter. Function 109 also omits manually hidden rows. Clearing either reason retains the other, in either order. Preserve the overlap through saved SDK state and local XLSX reimport, use the worksheet's own hidden attribute for display and avoid extra extension data for ordinary rows. Existing resolved commands must continue to replay their recorded changes.

## Historical replay

A stored version 1 sort can predate the handling of partially selected hyperlinks. The imported package cases captured at `70d578d9f` document the old visible result. Replay an old resolved permutation and verify the old hyperlink addresses, then make a fresh sort against the same initial workbook and verify the split. Use the recorded positions for historic masks and confirm that manual flags remain optional in earlier row history.
