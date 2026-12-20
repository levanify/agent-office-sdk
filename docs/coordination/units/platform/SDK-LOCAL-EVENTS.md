# SDK-LOCAL-EVENTS

[Existing specification](../../../coverage/specifications.json) · [Original checks](../../../capabilities.md) U01

## Retrospective scope

Deliver committed revisions in order for local workbook, document and presentation handles used by host editors and agents.

## Input

One local session with injected context, listeners and synchronous edit, undo, redo, unsubscribe and dispose calls. Listeners may initiate another change.

## Output

Each listener registered at commit receives that revision exactly once before the next revision. Delivery is synchronous before the outermost call returns. A disposed event follows all its commits at the final revision.

## Acceptance, authority and compatibility

A host subscribes only to its own handle. Nested undo, redo or disposal cannot overtake an earlier event. Reject edits after disposal and deliver no event for a refused edit. Unsubscribe and disposal are repeatable. Reopen creates an independent session. Check the workbook sequence, document disposal and deck unsubscribe boundary. Test listener churn separately from maximum nested depth.

Local operations use the host's explicit file and context. No listeners or credentials are persisted in Office bytes. Keep installed package boundaries, tenant isolation and existing budgets. Direct dependencies include WORK-K1. Preserve the registered first failure and link the current focused checks separately.

## Remaining work

Exercise deep nested calls and reopen without listeners.
