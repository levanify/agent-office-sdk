# RT-17-EXT · Link counts completion

[records.countLinks.extension](../../../coverage/specifications.json) belongs to RT-17. linked-ID formula → distinct count field

## User and agent contract

Define a distinct linked record count independent of any field value. Count each valid authorized target once, including null-valued records. Refuse missing links or repeated targets in persisted data. Verify the count changes under moves and reduced grants.

## Acceptance and integration

Count a changing set of valid related records and handle broken links. Verify the full extension. linked-ID formula → distinct count field Both user and agent edit one table's entire list of calculated columns through a core editor command. Identify columns, inputs and relations by stable IDs. Keep the registered expressions in the version 1 base, independent of labels and row values. Store no calculated result. Validate the whole graph before applying or opening a snapshot. Reject repeated IDs, broken references, wrong relation direction, incompatible operand types, unsafe totals and cycles. Undo and redo restore column order and expressions exactly, with touches on the definition and every referenced relation. Do not permit the removal of a live dependency. Recompute from the requested row and current authorized linked records on demand. Only explicitly allowed calculated outputs are visible to a restricted reader. Their inputs must also be granted. No raw linked IDs or hidden rows contribute to restricted reads. Host resolves fresh identity and tenant scope. Limit each graph to 128 definitions. Topological planning is linear in expression nodes and references plus field lookups. Read linked values proportional to visible targets and their schema width. Central platform owns persistence, discovery and remote collaboration. No evaluation of source code, cross-engine imports, spreadsheet compatibility or native execution in this step.
