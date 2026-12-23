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

## Focused results

On `3552b3890` the first ordering case read an empty cell as an absent value. The test at `d1962b57b` mapped only explicit empty cells to blanks and exposed the original A2:B2 hyperlink on the old record. The independent imported cases at `70d578d9f` confirmed the linked region did not move and the highest gradient color did not sort first. Private and shared filters ignored displayed colors, failed to refresh and unhid matching rows at `37f255e35`. At `6322267e1`, both subtotals gave 12 although the visible subtotal should have been 7. A second case demonstrated that showing a row with two hiding reasons removed both.

`53f5f88b1` separates pure conditional evaluation from drawing, shares the effective palette and clips selected hyperlinks. `5316d1bf3` distinguishes manual overlap, keeps adjacent rows with differing flags separate in saved state and includes the overlap in a worksheet extension. Excel's usual hidden flag remains present. An explicit Show command on a solely filtered row preserves the earlier S08 behavior. Releasing a manual reason on a doubly hidden row keeps its filter. Changing an applicable conditional rule recomputes the color filter, with row touches and protection checks. The prior sort replay case at `cd8e746c1` found the new split applied to earlier recorded commands. `c5ea32e4db4bc876c2ed3236d6db4bb23e38cb09` records the new behavior explicitly and passed the old and fresh sort comparisons.

That final revision passed 634 focused tests across 21 files and ten more editor and server cases across six files. The latter include 111 matched installed client, HTTP and MCP observations for ordering and visibility, plus 234 fresh conditional format, pivot and timeline comparisons. The focused checks included earlier real-file note and discussion regressions, strict engine, browser and server types, changed-file lint and formatting. The 14 affected local records passed evidence and digest checks.

The service records still need combined verification. The coordinator owns SH-65 and CMD-SPREADSHEET-SET-NOTE evidence for the shared workbook reader. Native Excel saving of the manual overlap extension and other interoperability and performance gates remain open. An external editor that strips this extension can leave a hidden row with ambiguous provenance. SH-22 named private state remains separate.
