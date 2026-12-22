# SH-57 Chart-only tabs

Use spreadsheet.moveChartToSheet with a chart ID or qualified chart name, a new sheet name, and an optional one-based position. The default position is last. Move one editable chart from a visible worksheet to its own visible chart tab. Keep its identity, underlying data references, chart formatting and other drawings. Refuse missing targets, invalid positions, conflicting sheet names, restricted or hidden sources, embedded charts tied to a pivot, and moving a chart already on a chart tab. Respect workbook structure, sheet object protection and role restrictions. Undo restores its original placement. A competing edit to the same chart must be detected.

Write a native Excel chartsheet and its drawing relationship with one absolute chart and landscape print settings. Read it back as a chart-only tab. Reorder it, follow edits and renames on the original range, keep chart edits after reopening, and preserve unrelated worksheets. Refuse cell edits, extra drawings and detaching the only chart. Keep existing macro and dialog sheets intact. A returned file must not silently replace a chart tab with a grid.

Expose the move in the selected chart panel. Show the chart without editable cells on its own tab and preserve tab navigation. Exercise browser, local and installed SDK, HTTP and MCP. Inspect the actual exported workbook parts and reopened data. Native application checks, combined regression checks and performance qualification remain independent gates.

## Focused verification

The specification at 83507e61 preceded the missing move command and its missing discovery entry at 9c178114. The initial browser setup advertised a nonexistent command before startup, then a second trial at c4c87c32 omitted it on a restricted server. Neither setup could prove the full workflow. At e54d4bcf the unrestricted editor lacked the button, while the restricted host correctly hid it. The three retained first failures use the engine suite and this final two-host comparison.

At 86c1206c, 289 tests in 15 files passed with 1,411 assertions. This includes the two browser cases, the protected-source and Excel file tests, the command replay and repeated target suites for placeOnSheet and deleteShapes, workbook sessions, rendering caches, workbook chart data, formulas and existing return tests. Engine, server and browser types, lint and formatting passed. The editor and the exported file both follow the agent's source edit. The exported workbook contains a chartsheet relationship with the native content type, landscape print settings, a drawing with one absolute chart anchor and an editable chart with updated XML values after a source rename and change. The move positions the chart inside the printable margins of landscape A4.

The existing return suites do not prove that an independently moved chart is recognized on upload. That workflow, client comparisons, application trials and release checks remain separate.

## Returned workbooks and public clients

At b18df32b an uploaded workbook that moved a chart to a tab lost the tab type. At 9c96d390 a unique chart name missing from its worksheet resolves to the move command, which keeps the original chart ID and applies its normal permissions. The returned tab can still be exported and reopened. The upload is refused when the name cannot be matched uniquely, including two identically named charts disappearing at once. A wholly new chart without a previous drawing or an independently renamed chart that cannot be matched requires opening the returned workbook separately. Competing chart edits conflict in both orders. An ordinary source cell edit can coexist with the move.

The focused run passed 163 tests in six files, with 351 assertions. Installed SDK, HTTP and MCP comparisons cover command discovery, reader denial, workspace boundaries, invalid input, stale revision, retry, undo, redo, exported values and source edits. The client reads an outline to inspect a chart. An object fetch for this chart address correctly refused to return cells. The disposable database was removed. Engine and server type checks, lint and formatting passed.

## Hidden drawings

A visible worksheet can contain a chart that Excel marks hidden. Refuse a move of such a chart even if the caller knows its address. For an imported chart tab whose only drawing is hidden, full export preserves the hidden drawing. A clean or numbers-only copy must omit that drawing and its data while keeping a valid, non-grid chartsheet and drawing relationship. Never expose a hidden drawing in the chart tab editor.

At cde02d4c the move accepted a hidden chart, and a shared copy of a hidden chart tab wrote an empty XML part. At 7426ff62 the move refuses the hidden drawing. Full export preserves it. Both clean and numbers-only exports reopen with a valid tab and drawing relationship and no hidden chart payload. The settings button and canvas use the visible drawing selection. The focused run passed 43 cases across ten files with 317 assertions, including two browser cases, installed SDK, HTTP, MCP, upload, private inspection and workbook copies. Three type groups, lint and format passed. Native Office and release gates remain pending.
