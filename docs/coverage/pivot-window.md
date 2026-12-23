# SH-53 · Select whole calendar periods

`spreadsheet.setPivot` accepts a dateWindow field, inclusive ISO dates from and through, and optional granularity day, month, quarter or year. Omitting granularity preserves exact days. Validate both real dates and their order before expansion. For each full period include every timestamp from the start of the first selected period until the next period beyond the last, excluding that next period. Persist the resulting inclusive first and last calendar days plus explicit granularity. A null window clears the selection. Evaluate each serial using the workbook date system. Do not introduce a timezone, lose a leap day or overflow year 9999.

Show the selected interval and unit in the report and agent outline. In the editor keep precise date entry and two keyboard-operable handles. A period handle selects the entire period, even without a sale on the boundary. Moving a handle past the other collapses the interval to the chosen period. After reopening, the visible selection, linked pivots, drill rows and chart must agree. Test over a year boundary with fractional dates, invalid dates and intervals, a shared filter, undo, redo, concurrent edits and blocked expansion. Retain existing Office export holds until editable timelines are supported.

## Focused verification

The first test at `27e2fde5e` found zero timeline unit controls where one was expected. The independent workbook test at `c6e5423b4` got a refusal when supplying month. Revision `9e4f670e1` added the shared period calculation, persistent unit and report details to setPivot, plus keyboard selection in the editor. Omitting the unit still retains the original exact-day object shape.

Revision `519feb9de5d0f3c568211b566c0831e5c235000d` passed 434 cases. The editor, engine and clients covered intervals spanning New Year, fractional serials, both date systems, February 29, year 9999, clearing, undo and redo. The quarter selection included four sales worth 18. The exact two-day interval included two sales worth 5. All 78 timeline, 81 slicer and 63 pivot client observations matched across the installed SDK, HTTP and MCP. Strict types, lint, formatting and four proof records passed.

The wider N22 case initially missed the local Apache POI reference workbook `54436.xlsx`. The unchanged case passed with a temporary link to the original. Its SHA-256 remained `658dd3273ddb40f1984c38bd587973546b7adffaab1135c0c8bb47035bba0e52`. The link was removed.

Numbers-only export passed the package check and retained the selected total on reimport. Editable native timeline, shared filter and pivot chart export remain unimplemented. Excel verification, performance and integrated gates remain open.
