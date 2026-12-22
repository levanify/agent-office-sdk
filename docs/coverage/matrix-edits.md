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
