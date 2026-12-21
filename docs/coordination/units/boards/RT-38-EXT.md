# RT-38-EXT · App builder completion

[records.appLayout.extension](../../../coverage/specifications.json) belongs to RT-38. external apps → built-in visual composer

## User and agent contract

Use a built-in composition model to insert or replace a component at a zero-based page slot, reorder it or remove it. Validate bindings before committing. Preserve independent app layout undo and redo. Save, reopen, inspect and change responsive placements without writing record values. Browser drag interaction remains a host responsibility.

## Acceptance and integration

Assemble a host interface from views and dashboard controls. Verify the full extension. external apps → built-in visual composer Users and agents open a schema-checked version 1 app layout in an authorized table view. A trusted host supplies the active artifact, identity, approved action bindings and reviewed display packages. Recheck the current actor, artifact, row and field projection on each read, invocation or layout change. Save only declarative components, without values, executable source, reviewer credentials or receipt data. An editor may add, replace, move or remove components and undo or redo valid layouts. Reject malformed bytes, duplicate IDs, unavailable fields, unknown components, unsupported versions and invalid positions atomically. Limit to 32 pages with 64 components each. Rendering scales with the visible table data per component. Host owns persisted publication, durable requests, provider authorization and browser behavior. No server, native client or JavaScript execution claim.
