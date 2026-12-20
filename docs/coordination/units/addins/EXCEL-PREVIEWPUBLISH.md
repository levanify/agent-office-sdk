# EXCEL-PREVIEWPUBLISH · excel.previewPublish

[Registered operation](../../../coverage/specifications.json#L672) under XL05. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

A person authorizes specific visible columns in an inspected Excel rectangle. An agent may then preview that exact disclosure. Reject a request for an unapproved column or changed source.

## Observable result

Discover excel.previewPublish under explicit approval. Return projected values, labels, display strings, formats and freshness status. Test hidden records, denied fields, stale values, expiry and session isolation. No remote send or workbook history.

## Boundaries

A trusted provider supplies current workspace, principal, document instance, selection, revision, expiry and role. A local person approves the exact preview and a subset of operations. No workbook setting can mint a session. Compare current authority before reading and before returning. Refuse revoked, expired, cross-tenant, disconnected, changed selection, wrong command, invalid input and stale revision. Keep private values in memory only. Record operation outcomes without data. Revocation closes the local session. Bound activity and request retention and never silently replay an evicted edit.

Expose the operation to the authorized agent via the same typed contract. Use the public Excel or PowerPoint adapter, not a proxy in the command result. The platform must authenticate HTTP and MCP identities, provide a live revision and install the SDK. Main runs native Office, full and latency gates. A local synthetic host cannot qualify those surfaces.

## Additional regression

A provider clock rollback invalidates inspection and preview grants before more data can leave the host. A new session requires fresh approval. Check time against the last sample as well as expiry.
