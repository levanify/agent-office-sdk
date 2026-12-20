# EXCEL-INSPECTSELECTION · excel.inspectSelection

[Registered operation](../../../coverage/specifications.json#L666) under XL05. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

Return the local typed selection only after an approved Excel read. Resolve by sheet ID and rectangle and check the full preview. Never redirect a moved selection by label.

## Observable result

Discover excel.inspectSelection only on a permitted Excel session. Verify typed zero, literal, error, formula, visibility, formatting and sheet identity. Expiry or cancellation during the read must not leak a snapshot. No workbook edits, history or persisted values.

## Boundaries

A trusted provider supplies current workspace, principal, document instance, selection, revision, expiry and role. A local person approves the exact preview and a subset of operations. No workbook setting can mint a session. Compare current authority before reading and before returning. Refuse revoked, expired, cross-tenant, disconnected, changed selection, wrong command, invalid input and stale revision. Keep private values in memory only. Record operation outcomes without data. Revocation closes the local session. Bound activity and request retention and never silently replay an evicted edit.

Expose the operation to the authorized agent via the same typed contract. Use the public Excel or PowerPoint adapter, not a proxy in the command result. The platform must authenticate HTTP and MCP identities, provide a live revision and install the SDK. Main runs native Office, full and latency gates. A local synthetic host cannot qualify those surfaces.

## Additional regression

A provider clock rollback invalidates inspection and preview grants before more data can leave the host. A new session requires fresh approval. Check time against the last sample as well as expiry.
