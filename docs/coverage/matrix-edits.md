# SH-40 and SH-41 · Reproducible matrices and fixed regions

The public seed is an unsigned 32-bit integer. Advancing past 4,294,967,295
returns to zero through both the recalculate command and a fresh random
settlement. Two differently shaped RANDARRAY matrices in the same file
repeat their original zero-seed draws after the wrap. Ordinary edits and
non-random settlement must not redraw them. Invalid seeds stay refused.
Preserve all existing sequence and matrix comparisons and bounds.

An imported fixed array is one edit region. Each member of the region
reports `fixedArray` with the local A1 `range` and top-left `origin`.
This includes scalar results with the same formula spelling as a dynamic
array. Dynamic spills, ordinary cells and data tables have no such field.
When one result or the entire fixed region is selected, the editor opens
the existing range and formula for replacement. Keep hidden formulas
protected. Refuse edits to only part of the array without any mutation.
The form must never expand an unrelated selection without consent.

Verify typed cells, refusal and replay after snapshot and XLSX import.
Independently inspect native worksheet array attributes, and test
editor and HTTP and MCP reads and edits with access, retry, undo and
redo controls. A fresh native trial remains separate.

## Focused evidence

At abfbfefc the fresh settlement returned 4,294,967,296 and the SDK
redraw differed from the zero-seed workbook. Neither cell read carried
the fixed region. At 1a18b891 an invalid region passed response validation.
At 3c35acbd selecting D2 proposed only D2. The browser failure concerns
SH-41. Its SH-40 redraw assertions count as a passing regression.

The implementation in f6ce14bc, 7b62edbb and aa6c6fd7 passed 19 workbook
and settlement cases, seven matrix and schema cases, seven editor
regressions and the browser with isolated PostgreSQL (32 assertions).
The browser exercised two transports, a viewer and an unrelated account,
a duplicated change, undo and redo, and an XLSX copy. At 3deb6bf0 a
further case covered partial, mixed and protected selections, scalar
arrays and data tables. Engine, server and browser types passed with
focused lint and formatting. The 12 affected local proof records passed
against 235 files. The shared response schema still needs integrated
proof for SH-65, BO-01 and RT-01. Native and release checks remain open.
