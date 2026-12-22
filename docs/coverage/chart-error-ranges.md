# SH-60 Paired workbook error ranges

A spreadsheet chart can bind its positive and negative error bars to two workbook ranges. The series editor and the spreadsheet setSeries command accept plusRange and minusRange together under errors. Each names one row or one column of finite, nonnegative numbers, one per point including blanks. Both sides are validated before any edit applies. Existing numeric lists, fixed amounts, percentages and removal stay available in all hosts. A slide or document has no local sheet range and its command stays unchanged.

The binding follows source values, formula results and sheet renames. Inspection and editing show readable addresses. Native Excel output stores both formulas and numeric caches, including on a secondary series with a linear fit. An invalid subsequent cell must never display the prior amount. Repairing that cell restores its interval. Editing or clearing the binding supports undo, redo and file reopening.

Check line and scatter series, incompatible lengths, missing cells, invalid amounts and mismatched shapes with workbook artifacts. Exercise both editor fields, reopening, the typed client, HTTP and MCP. Use focused evidence for each case and keep native Excel qualification separate.

## Focused evidence

Specification 9901daf7 preceded isolated failures at 39b4bff7. The line and scatter cases both rejected valid paired addresses. The grid exposed only the four preexisting modes. The preserved reports under evidence identify each case for SH-60 and CMD-SPREADSHEET-SET-SERIES.

At c92b11f8 the workbook resolves both ranges through the local chart source reader and saves the native numeric references. The editor and full chart outline show the fixed addresses. The tests check the secondary axis and fit, Excel formulas and individual cached values, source recalculation and rename, rejection without a partial edit, undo and redo, invalid value suppression and repair, editor reload, removal, and independent numeric lists. The original chart renderer check compares fitted geometry and interval heights.

The focused engine and grid runs passed 5 cases across 4 files with 44 assertions. Related chart, cache, command replay and session controls passed 336 cases across 35 files with 2,269 assertions. The first cache run could not read the Apache POI fixture in this worktree. Rerunning the unchanged controls with read access to the original 47813.xlsx passed all five OFFICE-1 cases and the source digest remained unchanged. The temporary local link was removed. Engine, browser and server type checks, lint and formatting passed.

These checks exercise local Excel files and the browser. Installed-client comparison, combined revision checks, performance and native Excel qualification remain separate. Shared bindings for OFFICE-1, SDK-LOCAL-BATCH, SDK-LOCAL-EVENTS and WORK-K1 belong to integration.

## Client comparison

The isolated installed action client, HTTP and MCP exercised the same chart from three independent workbooks. They agreed on discovery, allowed and denied accesses, organization boundaries, bad source values, exact revision refusals, duplicate submissions, outline addresses, undo, redo, and exported amounts after source edits. A separate input check retained numeric lists, percentages, fixed errors and clearing for all three hosts. Only Sheets accepted both ranges and no host accepted a mixed form.

Both cases passed with 90 assertions in the isolated database run. Server types, lint and formatting passed. These are development checks and leave the combined and native release gates open.
