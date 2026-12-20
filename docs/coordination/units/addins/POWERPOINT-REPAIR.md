# POWERPOINT-REPAIR · powerpoint.repair

[Registered operation](../../../coverage/specifications.json#L682) under XL06. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

After loss of a binding, the editor explicitly selects one replacement shape and chooses a fresh binding ID. An agent may execute that exact repair.

## Observable result

Bind a replacement, do not overwrite an occupied ID, then refresh it. Disallow a changed selection. Keep old bindings intact.

## Boundaries

The approved command is a one-use capability bound to a verified tenant, principal, document instance, revision, selection, request ID and expiry. The local editor sees the exact action before granting it. The agent discovers only that operation. Require current edit authority at dispatch and immediately before Office mutation. Reject other command IDs, stale inputs, wrong instance, read-only access, disconnected or revoked providers. Coalesce a duplicate while in flight. Return the same result for the same command within the live session. Do not retry a lost host acknowledgement automatically. Keep only a bounded activity record and no credentials in workbook storage.

Use the adapter's bounded reads. Never publish, contact another tenant or retain an Office proxy outside its request. Check the actual saved artifact on native clients through main. Platform must authenticate callers, persist idempotency across reconnect, provide live SDK, HTTP and MCP discovery, and coordinate compensation for interruptions. Simulated host success covers only the local command implementation.

## Additional regression

Host authority time must never move backwards during a grant. Revoke discovery and prevent subsequent reads or writes if a provider returns an older timestamp, including a time still inside the original interval. Use one monotonic observation per approval, with no global clock.

## Verify binding identity after repair and during lookup

Re-read the bindings collection and the active selection after the host adds a replacement. Confirm the fresh ID occurs exactly once and resolves to a single geometric shape with the approved ID on the approved slide. Compare parent slide identity when available. Without a parent, require the same selected shape object. Reject a missing, duplicated, redirected or unverifiable binding. During lookup, reload the binding list in the same batch as the bound shape and selection. A disappearance or collision at that point must block the image fill.

Verify with synthetic PowerPoint sessions sharing a deck. Preserve a separate binding, refuse ambiguous acknowledgements and let an independent pane refresh a confirmed replacement. Retry the approved repair without a second add, including when the outcome could not be confirmed. Return only approved IDs or the refusal. Never remove a binding on an ambiguous response. Use a fixed number of host batches and linear work in the binding count. This local check does not establish an atomic native host transaction or transport identity.
