# POWERPOINT-INSPECT · powerpoint.inspect

[Registered operation](../../../coverage/specifications.json#L679) under XL06. See [Appendix G](../../../coverage/expanded-plan.md#L2245).

Read only approved selected shape identities, names and kinds in the active presentation. Never return fill data or other slides.

## Observable result

Discover powerpoint.inspect in a permitted presentation. Return a detached snapshot on a match. Deny changed shape sets, switched slides or a closed presentation. Verify read-only inspection and no selection mutation.

## Boundaries

A trusted provider supplies current workspace, principal, document instance, selection, revision, expiry and role. A local person approves the exact preview and a subset of operations. No workbook setting can mint a session. Compare current authority before reading and before returning. Refuse revoked, expired, cross-tenant, disconnected, changed selection, wrong command, invalid input and stale revision. Keep private values in memory only. Record operation outcomes without data. Revocation closes the local session. Bound activity and request retention and never silently replay an evicted edit.

Expose the operation to the authorized agent via the same typed contract. Use the public Excel or PowerPoint adapter, not a proxy in the command result. The platform must authenticate HTTP and MCP identities, provide a live revision and install the SDK. Main runs native Office, full and latency gates. A local synthetic host cannot qualify those surfaces.

## Additional regression

A provider clock rollback invalidates inspection and preview grants before more data can leave the host. A new session requires fresh approval. Check time against the last sample as well as expiry.

## Overlapping inspections

Starting an inspection retires the previous review immediately. Only the most recent inspection can become the approved selection, including when the latest read fails. A slow, earlier host response must return a stale refusal and must never replace a newer review or make a prior review eligible again. Keep this order per open companion. A second companion on the same slide must remain independent. No additional Office calls are needed for ordering.

Do not grant reads, selection, binding or image updates against a retired review. Deny a previously granted read if its source is retired while the host is reading. An action that has not reached its mutation check must still confirm its active review. In a built task pane clear old selection details immediately on starting inspection. Keep write controls disabled during inspection, when inspection fails, when the presentation is read-only, and unless one geometric shape is reviewed. Existing bindings and fills must remain untouched. No permission survives page closure. Verify deferred and out-of-order host replies, permission checks, and bundled pane controls independently of native Office and transports.
