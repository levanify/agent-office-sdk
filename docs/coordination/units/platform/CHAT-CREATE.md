# CHAT-CREATE

[Registered specification](../../../coverage/specifications.json) · [Original cases](../../../capabilities.md) U01, U04

Create editable artifacts with usable names and one request for recovery.

## User and agent contract

Validate the entire structured plan before the first create. Return a card per completed file with its server ID and a shared request for undo.

## Acceptance and refusal

Reject a blank file title even after a valid first proposal. Create workbook, document and deck together, read the results from storage and undo the request. Individual writes remain visible if a later service operation fails.

## Authority, persistence and compatibility

Use the signed-in person's agent via the existing Office actions. Access checks stay server-side for each request. Never send credentials, other files or addresses to the selection provider. Keep GPT-6.2 Sol via Responses, storage disabled, and use synthetic fixtures with an injected provider in tests. Preserve the published action schemas and file formats.

Creation is bounded to three files. Selection turns allow 200 items and 24,000 characters, no continuation, and at most one additional bounded read to check freshness after inference. Reject missing, ambiguous or stale selections without a write. Preserve the server's conflict checks during commit. Atomic rejection of unrelated intervening writes after the final read requires agreement with main on an edit precondition. Durable history belongs to Office. Reopen through public reads and compare exports separately from native desktop verification.

Depends on WORK-I1 and GROUP-U12, the server action registry and the relevant workbook, document and deck providers.
