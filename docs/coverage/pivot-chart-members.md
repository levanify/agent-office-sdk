# SH-56 Pivot chart member identity

A linked chart and its pivot share one result. A point in that result belongs to the row and column members, independent of the physical cells occupied by the current view. Sorting by subtotal, filtering or moving the pivot must keep point colors and custom labels on surviving members. Replacing a column member must not transfer its custom point marks to the new series in the same column.

Use setPivot and setSeries on a real workbook. Compare the chart's point marks against the plotted member names before and after each change, then after undo, redo and snapshot reopening. Keep independent charts' positional editing behavior and the explicit refusal to claim native pivot chart export. Validate the command and editor paths where available.

## Workbook checks

At 26774323 sorting by subtotal placed the West color and label on East. A replacement quarter inherited the previous quarter's marks and the replacement row York inherited West's marks. All three failures are preserved for SH-56 and CMD-SPREADSHEET-SET-PIVOT.

At f025c2da pivot refresh matched row labels before reassigning point keys to the new output cells. Series replacement dropped the fallback to the same column for these bound plots only. The original independent chart data and command shapes remain unchanged.

The focused runs passed 101 cases across 13 files with 738 assertions. The regression includes subtotal sorting, filtering, moving a report, undo, redo, snapshot reopening and both replacements. Engine, browser and server types, lint and formatting passed. These checks preserve surviving unique labels. They do not establish identity across ambiguous display labels or restore removed marks after filtering a member away and adding it back later. Native pivot chart export remains an explicit refusal.

## Editor and installed client

The browser sorts the bound pivot by largest subtotal and MCP restores label order. Each step reopens a numbers-only XLSX copy and checks both the plotted members and the point carrying the West color and label. A separate comparison runs the same constrained edits through an installed client, HTTP and MCP, including capability discovery, viewer and tenant isolation, unknown targets, a stale revision, exact retry, undo and redo.

Four cases across four suites passed 110 assertions, including the existing pivot placement and quarterly report controls. The first editor trial advertised only the pivot edit, hiding the table menu. The corrected fixture advertises its table, cell, chart and series operations as well. Server types, lint and formatting passed. These exports preserve a displayed snapshot and do not qualify editable native pivot charts.
