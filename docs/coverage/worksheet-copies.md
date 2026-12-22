# SH-01 · Copy a worksheet without sharing its local objects

Begin with an imported workbook. Copy a sheet with a local name, calculated cell, table, chart and pivot drawing. Reorder the copy. Each worksheet keeps a distinct sheet, table and drawing identity. Its local formula, chart and any report built from its own table must follow the data on that worksheet. A source on another sheet stays there. Linked filters on the copied sheet must follow its own report. A copy must never take control of the original chart.

Edit just the copied values. Recalculate and refresh the copied report. Verify both worksheets, undo and redo the copy and subsequent edits, then reopen the native workbook and check the surviving formulas, names and object references. A refused batch must leave order and references unchanged. Keep existing limits on protected sheets and chart-only tabs. Check SDK, HTTP, MCP, editor and file round trips separately.

When a copied report is linked to a filter owner outside the copied sheet, retain that link only if both reports still use the same source. If the source table itself is duplicated, carry over the effective filter values and detach the cross-sheet link. Otherwise changing filters on the original table would also change a new independent table.
