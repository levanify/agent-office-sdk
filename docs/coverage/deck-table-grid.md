# SL-29 and SL-30 · D09 · Slide table structure and spans

Baseline `23b6c3caa1117ea8949e4219ebab916b53da03ad`.
[Table operations and spans](expanded-plan.md#L1638) use the existing
`addTable`, `insertTableRows`, `insertTableColumns`, `deleteTableRows`,
`deleteTableColumns`, `mergeTableCells` and `setTableCells` operations.
Cells and rows are addressed from one, with letters for columns.

## Inspect and select

Expose `tableGrid` for targeted table object and content reads.
Return ordered rows and columns with persistent IDs and saved heights
or widths in points. Report each merged span as an A1 range. A
targeted cell's `tableCell` reports the visible owner address, whether
the cell is covered and the owner's row and column spans. Leave
historical reads and ordinary whole-deck text unchanged.

In Format let the user select cells by typing a cell address, a
rectangle or all. Reuse the existing row, column, merge and split
commands on the selected coordinates and surface invalid ranges.
Selection must follow the persistent cells when another author inserts
a preceding row or column. Viewers may inspect but cannot mutate.

## Preserve content

An ordinary rectangular merge exposes the existing joined text. For
plain unlinked content preserve the original paragraph boundaries per
cell without storing another copy of the text. On split, redistribute
the unchanged combined paragraphs and their formatting to the original
cell slots. This must survive a snapshot and a PPTX round trip. Leave
new text intact in the owner if the merged text changes or the span no
longer matches. Preserve unrelated XML and cell styling. For foreign
spans without verified boundaries and linked values follow the original
owner semantics, including the L02 link-and-source case. Covered cells
reject writes. Partial overlaps must refuse atomically. A comment
anchored to a surviving cell must follow that cell through insertions,
merging, splitting and undo.

## Evidence

Exercise row and column insertions and deletions, mobile comment
anchors, independent native grid markers, row and column spans, split
and edit, rich formatting, unrelated and conflicting edits. Test
targeted SDK, HTTP and MCP calls, permission checks, retry and the
shared editor against a real saved file. Native PowerPoint checks,
performance and release qualification remain separate.
