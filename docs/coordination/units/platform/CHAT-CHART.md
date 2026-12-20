# CHAT-CHART

[Registered specification](../../../coverage/specifications.json) · [Original cases](../../../capabilities.md) U01, H14

Preserve meaningful chart labels and selected chart identity.

## User and agent contract

Accept a labeled rectangular series for a workbook chart or matched named deck series. Existing chart turns can only propose plain title text.

## Acceptance and refusal

Reject whitespace categories in a proposed workbook before creating files. Check exported chart titles, labels and numeric data after a selected rename. Keep unrelated content intact and reverse by request.

## Authority, persistence and compatibility

Use the signed-in person's agent via the existing Office actions. Access checks stay server-side for each request. Never send credentials, other files or addresses to the selection provider. Keep GPT-6.2 Sol via Responses, storage disabled, and use synthetic fixtures with an injected provider in tests. Preserve the published action schemas and file formats.

Creation is bounded to three files. Selection turns allow 200 items and 24,000 characters, no continuation, and at most one additional bounded read to check freshness after inference. Reject missing, ambiguous or stale selections without a write. Preserve the server's conflict checks during commit. Use [ACTION-EDIT](ACTION-EDIT.md) for the exact main-file revision precondition on selection writes. Durable history belongs to Office. Reopen through public reads and compare exports separately from native desktop verification.

Depends on WORK-I1 and GROUP-U12, the server action registry and the relevant workbook, document and deck providers.

## Concurrent changes to a new chart workbook

Apply the [CHAT-CREATE](CHAT-CREATE.md) interruption contract to the workbook values, formatting, frozen rows and native chart together. If the user changes the workbook before population, preserve that revision and its cells. A downloaded XLSX must contain no generated chart and the stream must contain no card for the unfinished file. Exercise writes before the content read and immediately before the transaction. Preserve the existing successful chart export and undo paths, limits, request identity, isolation and access checks. This uses the installed spreadsheet provider and [ACTION-EDIT](ACTION-EDIT.md) without changing the ordinary rebase default.
