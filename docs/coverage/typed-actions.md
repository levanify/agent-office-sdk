# WORK-K1 typed actions for T13

Expose a portable action client from the installed core package. The caller supplies the authorized transport. The existing registry owns every accepted input and reply shape. A literal action name selects the matching request and inferred result types. Enforce these constraints at runtime too. No network, storage, randomness, ambient identity or timing belongs in core.

A host or agent prepares an operation with its fully specified inputs. Keep the validated payload private and immutable across attempts, including the original request, seen tokens, revision, generation prefix and change ID. Mutating a nested caller value after preparation, or an adapter mutating its own copy, must have no effect on subsequent calls. Validate before dispatch. Return typed refusals for unrecognized names, bad inputs, invalid responses and service refusals. Preserve unknown additive response fields. Never silently treat an invalid reply as success.

A prepared call attempts exactly once when sent. Submission, including explicit retry after an uncertain response, uses the same payload. The transport must report ordinary failures as Refusal values. A rejected change never causes a fresh read, rebase or automatic replay. Keep transport bugs visible. All access decisions, tenant checks, revision checks and idempotency records stay on the server.

Exercise a typed spreadsheet fetch and edit, refusal, stale concurrent edit and retry through the existing direct, HTTP and MCP paths. Verify the same final persisted values and no duplicate revisions. Include bad inputs, extra fields, rejected responses and mutation of data after preparation. Independent installed-package, paging and oversized-reply coverage remain required. Record these cases as partial evidence only.

T13 accepts only representable request data. Circular data and excessive depth must cause a typed invalid result before any request leaves the client. A repeated value in two separate branches is legal. Use the same 64-level limit as the service. Check empty and non-finite cell values separately and preserve valid zero and null values on the wire.

## T13 oversized reply acceptance

A single column with 501 distinct values exceeds the 500-object ceiling. The direct, HTTP and MCP clients must each return the exact first 500 values in order on request. The remaining cell must be retrievable through another transport using the same authorized session, with no duplicates or omissions. Compare stable IDs and the revision, excluding transient request and cursor tokens. Reject 501 as a requested limit. Refuse reuse of a continuation by a different session or after the workbook has changed. Reopening with a fresh request must show the saved update.
