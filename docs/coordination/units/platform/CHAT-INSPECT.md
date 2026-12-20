# CHAT-INSPECT

[Registered specification](../../../coverage/specifications.json) · [Original cases](../../../capabilities.md) U05, T06

Ensure an answer still describes the selection the person shared.

## User and agent contract

Read only the selected cells, paragraph, slide text or one chart at the supplied file ID, place and revision. Return text only after checking the live revision again.

## Acceptance and refusal

While the deterministic provider answers, change the workbook. Suppress the stale answer and ask for reselection. Reject an initially stale or inaccessible file before the provider runs. An unchanged read returns text and no revision.

## Authority, persistence and compatibility

Use the signed-in person's agent via the existing Office actions. Access checks stay server-side for each request. Never send credentials, other files or addresses to the selection provider. Keep GPT-6.2 Sol via Responses, storage disabled, and use synthetic fixtures with an injected provider in tests. Preserve the published action schemas and file formats.

Creation is bounded to three files. Selection turns allow 200 items and 24,000 characters, no continuation, and at most one additional bounded read to check freshness after inference. Reject missing, ambiguous or stale selections without a write. Preserve the server's conflict checks during commit. Atomic rejection of unrelated intervening writes after the final read requires agreement with main on an edit precondition. Durable history belongs to Office. Reopen through public reads and compare exports separately from native desktop verification.

Depends on WORK-I1 and GROUP-U12, the server action registry and the relevant workbook, document and deck providers.

## Existing files with qualified addresses

Use the selected place as returned by the editor. A bare drawing ID and a qualified worksheet address have different meanings even when the sheet name starts with the drawing prefix. Read only the requested cells or chart. Preserve literal cell edits and title-only chart edits, reject a missing or ambiguous chart and verify that values outside the target stay unchanged. Run via the public chat stream on an authorized workbook with a renamed worksheet. Keep the current fetch budget, revision checks, file identity, permission checks and undo behavior.
