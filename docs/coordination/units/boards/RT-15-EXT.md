# RT-15-EXT · Lookup column completion

[records.lookup.extension](../../../coverage/specifications.json) belongs to RT-15. formula lookup → typed lookup column

## User and agent contract

Create a typed lookup column for an ordered relation and one target field. Return its field kind and ordered array of normalized scalar values, including explicit nulls. Verify a moved or retimed task appears once in its new parent's lookup, and that the same expression reopens with no copied values.

## Acceptance and integration

Read a value from a related record using a formula. Verify the full extension. formula lookup → typed lookup column Both user and agent edit one table's entire list of calculated columns through a core editor command. Identify columns, inputs and relations by stable IDs. Keep the registered expressions in the version 1 base, independent of labels and row values. Store no calculated result. Validate the whole graph before applying or opening a snapshot. Reject repeated IDs, broken references, wrong relation direction, incompatible operand types, unsafe totals and cycles. Undo and redo restore column order and expressions exactly, with touches on the definition and every referenced relation. Do not permit the removal of a live dependency. Recompute from the requested row and current authorized linked records on demand. Only explicitly allowed calculated outputs are visible to a restricted reader. Their inputs must also be granted. No raw linked IDs or hidden rows contribute to restricted reads. Host resolves fresh identity and tenant scope. Limit each graph to 128 definitions. Topological planning is linear in expression nodes and references plus field lookups. Read linked values proportional to visible targets and their schema width. Central platform owns persistence, discovery and remote collaboration. No evaluation of source code, cross-engine imports, spreadsheet compatibility or native execution in this step.
