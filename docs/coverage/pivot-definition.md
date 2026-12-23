# SH-49 · Define a filtered pivot before writing cells

The [pivot acceptance case](expanded-plan.md#L1380) and CMD-SPREADSHEET-SET-PIVOT require grouped sums on both axes, including a blank category. At `ba326716` the editor can drag rows, columns and values. Member filters are available only after writing a report. The unfiltered output can collide with an occupied cell that the intended filtered pivot would leave alone.

Use a single creation request. Drag fields into Rows, Columns, Values and Filters. Make every placement available by keyboard. Choose the filter field before creating the pivot, require at least one member when a filter is set and keep the 1,000-member ceiling. Keep the same typed distinctions and paging as the analysis form. Clearing the filter field removes its selection. Do not publish an intermediate pivot or clear occupied cells.

In a synthetic Orders table, Open has North sales of 2 and 8 in Q1 and Q2, and two missing teams with 12 and 3 in Q1. Closed contains a literal “(blank)” team and a South sale in Q3. Put an independent value at K2. A grouped pivot beginning at G2 would hit K2 without the filter. With Open selected, expect North 10, the blank team 15, quarter totals 17 and 8 and a grand total of 25. Inspect G2:J6, undo and redo the creation, and keep K2 intact. Verify filter replacement, protected output, refusal without mutation, source changes and refresh. Compare visible cells and lineage via public typed SDK and authorized agent requests. Keep native Excel, service timing and release evidence separate.

## Focused results

The isolated browser test at `0a8d0e71` passed the three existing placements and failed at the missing Filters group (expected 1, received 0). Revision `eb5d7fdb` shares the typed member picker across creation and analysis in `pivot-panel.tsx`, `pivot-analysis.tsx` and `pivot-members.tsx`. The same drag case and both existing placement and timeline cases passed. The filtered workbook and pivot session suites passed 18 cases including a numbers-only XLSX round trip. Strict browser and server types and focused lint passed.

The [client comparison](evidence/sh-49-eb5d7fdb-integration.json) and [command comparison](evidence/cmd-spreadsheet-set-pivot-eb5d7fdb-integration.json) refer to the same run on that revision. All 21 operations matched across the offline installed client, HTTP and MCP, including a service restart. The grouped report depends on the existing typed member maps, grouped accumulators and source-bound result cache in `pivot-report.ts`.

SH-49 and CMD-SPREADSHEET-SET-PIVOT remain partial. Numbers-only export retains values without an editable pivot. The full exporter explicitly refuses editable filtered pivots. Native Excel, service performance and combined release verification remain outstanding.
