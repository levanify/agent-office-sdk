# SDK-LOCAL-BATCH

[Existing specification](../../../coverage/specifications.json) · [Original checks](../../../capabilities.md) U01, T16

## Retrospective scope

Let a host or agent submit an atomic edit batch only against the local session revision it inspected.

## Input

A live handle, a nonnegative safe integer revision and one through 1,000 typed edits using the existing edit action schema. Unconditional edit remains available for immediate local commands.

## Output

One committed revision and notification, or an invalid, changed_since or deleted refusal with unchanged contents, undo stack and revision. Use the engine refusal for an invalid edit in the batch.

## Acceptance, authority and compatibility

A host with a live session supplies a nonnegative safe revision and one through 1,000 edits. A stale retry must preserve history, including redo, and avoid another context allocation. Apply the same size ceiling to authorized service writes and verify refusal before mutation through both transports. Export and reopen accepted local results. Retain the unconditional local entry point.

Local operations use the host's explicit file and context. No listeners or credentials are persisted in Office bytes. Keep installed package boundaries, tenant isolation and existing budgets. Direct dependencies include WORK-K1, SH-83. Preserve the registered first failure and link the current focused checks separately.

## Remaining work

Verify a full accepted transport batch and concurrent clients at the boundary.
