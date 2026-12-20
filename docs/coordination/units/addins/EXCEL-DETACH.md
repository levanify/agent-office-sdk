# EXCEL-DETACH · excel.detach

[Registered operation](../../../coverage/specifications.json#L678) under XL05. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

Detach one matching saved source definition while preserving source cells, independent charts and unrelated bindings. Return a guarded inverse.

## Observable result

Resolve the exact approved source before detach. Reject stale or mismatched records. Retrying the same command must not remove any newly bound replacement.

## Boundaries

The approved command is a one-use capability bound to a verified tenant, principal, document instance, revision, selection, request ID and expiry. The local editor sees the exact action before granting it. The agent discovers only that operation. Require current edit authority at dispatch and immediately before Office mutation. Reject other command IDs, stale inputs, wrong instance, read-only access, disconnected or revoked providers. Coalesce a duplicate while in flight. Return the same result for the same command within the live session. Do not retry a lost host acknowledgement automatically. Keep only a bounded activity record and no credentials in workbook storage.

Use the adapter's bounded reads. Never publish, contact another tenant or retain an Office proxy outside its request. Check the actual saved artifact on native clients through main. Platform must authenticate callers, persist idempotency across reconnect, provide live SDK, HTTP and MCP discovery, and coordinate compensation for interruptions. Simulated host success covers only the local command implementation.

## Additional regression

Host authority time must never move backwards during a grant. Revoke discovery and prevent subsequent reads or writes if a provider returns an older timestamp, including a time still inside the original interval. Use one monotonic observation per approval, with no global clock.

## Detach across a host round trip

Apply [XL02](XL02.md) while checking a saved source for detach. Reject an intervening definition, including one with equal sheet and cell data. Withhold undo until both host objects are confirmed absent. If a replacement appears at acknowledgement, an identical approved retry must preserve the replacement. No implicit repair or second deletion.
