# SH-58 Box and whisker snapshots

Sheets addChart accepts snapshotBox with a median rule of include or exclude, kind scatter and one local sample in data.series. The chart editor offers the same choice for one row or column. The input can contain numbers, blanks and text. Count only numbers and refuse an empty numeric sample. Refuse conflicting bin, Pareto or bridge settings, multiple series, two-dimensional references and remote sources. Only Sheets advertises this option.

Use the existing distribution calculation. Split an odd sample at the middle, including the middle number in both halves only when requested. For an even sample the halves are the same under either rule. The box spans the two quartiles and its inner line marks the median. Whiskers extend to the most extreme sample values within 1.5 times the interquartile range. Keep every observation outside those limits as a separate point.

The resulting file contains editable straight scatter lines and isolated markers with numeric values. It is a snapshot. Later changes to the sample do not change the plot. The editor must say this before insertion. Native extended box charts remain a separate format. Inspect exported X and Y values, point styles, visible rendering, undo, redo and reopening for both rules. Existing histogram and Pareto snapshots retain their original semantics.

## Focused verification

Specification 40e5be1a preceded four failing cases at 3615a7be. Both median choices were rejected, the workbook schema refused the new option and the grid lacked it. First failures are retained for SH-58 and CMD-SPREADSHEET-ADD-CHART.

At 266d7bfa the unsorted seven-number sample with blanks and text produces quartiles 2 and 6 when excluding the median and 2.5 and 5.5 when including it. Both produce median 4, whiskers at 1 and 6, and one outlier at 20. An even sample puts outliers at both ends. An all-equal sample has no fabricated outlier. Reopened Excel files retain the expected coordinates and isolated markers. The renderer draws the four line series. Source edits keep the snapshot unchanged, and the median line can be restyled after import.

The focused run passed 166 cases across 10 files with 1,555 assertions. It includes the original distribution and bin policies, browser creation, agent edits, binding controls, command replay, reversible snapshots and native chart file reopening. Engine, server and browser types, lint and formatting passed. This does not qualify native Excel application behavior, live distribution changes or a dedicated extended-chart type. Combined revision and performance checks remain separate.

## Client comparison

Two further cases passed with 81 assertions in a disposable database. Installed SDK, HTTP and MCP clients discover the spreadsheet option and produce the same exported chart. Viewer, unrelated workspace and invalid requests fail. A stale request cannot use a changed sample. The accepted request replays once, survives undo and redo, and retains its original distribution after a later sample edit. Deck and document chart commands keep rejecting this spreadsheet-only option.
