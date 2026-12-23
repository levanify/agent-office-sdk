# SH-01 · Copy a worksheet without sharing its local objects

Begin with an imported workbook. Copy a sheet with a local name, calculated cell, table, chart and pivot drawing. Reorder the copy. Each worksheet keeps a distinct sheet, table and drawing identity. Its local formula, chart and any report built from its own table must follow the data on that worksheet. A source on another sheet stays there. Linked filters on the copied sheet must follow its own report. A copy must never take control of the original chart.

Edit just the copied values. Recalculate and refresh the copied report. Verify both worksheets, undo and redo the copy and subsequent edits, then reopen the native workbook and check the surviving formulas, names and object references. A refused batch must leave order and references unchanged. Keep existing limits on protected sheets and chart-only tabs. Check SDK, HTTP, MCP, editor and file round trips separately.

When a copied report is linked to a filter owner outside the copied sheet, retain that link only if both reports still use the same source. If the source table itself is duplicated, carry over the effective filter values and detach the cross-sheet link. Otherwise changing filters on the original table would also change a new independent table.

## Reproduction and repair

At `06b74bdf` the two [report tests](../../packages/checks/src/engines/copied-pivots.test.ts) observed `chart Sheet1!Trend` and `Sheet1!A1:C4` on a copy named Plan. At `c158c81a` the [filter test](../../packages/checks/src/engines/copied-filter.test.ts) observed an inherited filter owner on a different table. The copy operation allocated fresh drawing and table IDs but retained each original report definition.

At `307756f5` the copy rewrites its local chart, table, range and filter references with the IDs created for that copy. A chart on a different tab stays bound only to the original report. An external filter owner on a different table becomes an independent filter with the same active values. Shared external data can still be shared. Chart-only and structure-protected tabs retain their existing restrictions.

The first report test later found `Column1` in D1 instead of a formula. A separate run before import and before copying showed that entering a formula beside the table expanded it from A1:C4 to A1:D4. The header row replaced that entry. E1 kept the exact formula, left the table at A1:C4 and yielded 41 on the original and 61 on the edited copy. Reviewed amendment `c92d940b` moved only the formula and its two reads from D1 to E1 on lines 35 and 65. The original test SHA-256 `e696eae29e4aae40fa1ac367c9c483d10c4f02cd5abb6d3ebbdea433576e224c` changed to `4d6d242951cf56e78fd703bbdc946baec16698089227599aa8fd7928b204b60d`. The original assertion failures remain tied to their original commit. Twenty-nine cases passed 406 assertions across eight worksheet and pivot suites.

## Reorder in the editor

At `8c5b2f54` the [authenticated browser case](../../packages/checks/src/beside-chat/worksheet-copy.test.ts) copied a worksheet but failed to move it on two attempts. Both a browser drag and a ten-step mouse gesture sent only mouse down and up. The source button was marked draggable but Chrome computed automatic drag behavior. The service stayed on revision 2. Applying only the native element drag style produced drag start, enter, over, drop and end, then revision 3 with the correct tab order. The temporary diagnostic was removed. At `64b4f347` the scoped rule applies only to draggable worksheet tabs. The original browser case passed seven assertions including recalculation, unchanged original values and tab order after reload.

## Imported and reopened workbooks

The [XLSX case](../../packages/checks/src/engines/copy-retention.test.ts) read separate formulas, local names, structured table references, charts and categories in the edited workbook, after reopening the SDK snapshot, and after a second XLSX import. This is an internal exchange. Independent validation in Excel remains open. A linked pivot chart and shared filter have no native pivot chart or slicer claim.

The [client cases](../../packages/checks/src/server/worksheet-copy-clients.test.ts) matched 51 normalized observations at `64b4f347`. The installed SDK, HTTP and MCP reported separate table and chart bindings and calculated totals of 41 and 61. All three preserved the original after editing the copy. The cases also checked duplicate retry, stale source, foreign organization, viewer denial, last-sheet protection, duplicate names in an atomic batch, undo, redo, addition, movement and removal. Engine, server and browser types, lint and format checks passed.

The affected SH-49 and SH-53 suites and the shared server checks passed. The protected workbook cases for SH-69 repeated 12 matched client observations. The measured 100 protected input edits took 40.976 ms at the 95th percentile and 120.116 ms at maximum. The old `0cfcb107` evidence is retained. In total the focused runs passed 62 cases and 1,019 assertions across 16 suites. These include overlapping regression cases. They do not qualify an independent Office client or the combined release.
