# EXCEL-INSERTCHART · excel.insertChart

[Registered operation](../../../coverage/specifications.json#L669) under XL05. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

An editor approves one native chart type and the exact Excel selection. Invoke excel.insertChart for that reviewed selection only.

## Observable result

Verify the actual type and name once across a duplicate invocation. A change in selected values or revocation during the host read must leave the worksheet untouched.

## Boundaries

The approved command is a one-use capability bound to a verified tenant, principal, document instance, revision, selection, request ID and expiry. The local editor sees the exact action before granting it. The agent discovers only that operation. Require current edit authority at dispatch and immediately before Office mutation. Reject other command IDs, stale inputs, wrong instance, read-only access, disconnected or revoked providers. Coalesce a duplicate while in flight. Return the same result for the same command within the live session. Do not retry a lost host acknowledgement automatically. Keep only a bounded activity record and no credentials in workbook storage.

Use the adapter's bounded reads. Never publish, contact another tenant or retain an Office proxy outside its request. Check the actual saved artifact on native clients through main. Platform must authenticate callers, persist idempotency across reconnect, provide live SDK, HTTP and MCP discovery, and coordinate compensation for interruptions. Simulated host success covers only the local command implementation.

## Additional regression

Host authority time must never move backwards during a grant. Revoke discovery and prevent subsequent reads or writes if a provider returns an older timestamp, including a time still inside the original interval. Use one monotonic observation per approval, with no global clock.
