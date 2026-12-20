# RT-16-EXT · Aggregate column completion

[records.rollup.extension](../../../coverage/specifications.json) belongs to RT-16. aggregate expression → dedicated rollup definition

## User and agent contract

Define a sum column for linked duration fields. Sum finite seconds using the existing relationship reader. Return zero for no targets and ignore nulls. Verify a move across two parents changes both totals, undo restores prior totals, and a non-duration measure refuses the complete definition batch.

## Acceptance and integration

Recalculate a related sum after a child record is moved. Verify the full extension. aggregate expression → dedicated rollup definition Both user and agent edit one table's entire list of calculated columns through a core editor command. Identify columns, inputs and relations by stable IDs. Keep the registered expressions in the version 1 base, independent of labels and row values. Store no calculated result. Validate the whole graph before applying or opening a snapshot. Reject repeated IDs, broken references, wrong relation direction, incompatible operand types, unsafe totals and cycles. Undo and redo restore column order and expressions exactly, with touches on the definition and every referenced relation. Do not permit the removal of a live dependency. Recompute from the requested row and current authorized linked records on demand. Only explicitly allowed calculated outputs are visible to a restricted reader. Their inputs must also be granted. No raw linked IDs or hidden rows contribute to restricted reads. Host resolves fresh identity and tenant scope. Limit each graph to 128 definitions. Topological planning is linear in expression nodes and references plus field lookups. Read linked values proportional to visible targets and their schema width. Central platform owns persistence, discovery and remote collaboration. No evaluation of source code, cross-engine imports, spreadsheet compatibility or native execution in this step.
