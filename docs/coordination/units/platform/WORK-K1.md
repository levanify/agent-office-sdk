# WORK-K1

[Registered specification](../../../coverage/specifications.json) · [Original cases](../../../capabilities.md) U08, T21

Bound the lifetime of typed remote calls and their retries.

## User and agent contract

Given an action, validated result schema, host connection and lifetime, keep one serialized request and change ID during ambiguous retries. Return a typed result or explicit failure.

## Acceptance and refusal

Closing during backoff must settle the pending promise and cancel the timer. A closed client cannot send another action. An open client can retry without changing the ID. Sign-out must prevent replay across identities.

## Authority, persistence and compatibility

The host session owns the transport. Do not persist tokens or retry state. Never imply an in-flight write was rolled back. Keep the existing retry count, delays, older-server negotiation and public types. Remove disposal callbacks when a wait ends. No new database, product engine or wire schema. The broader [K1 lifecycle](../../../coverage/expanded-plan.md#k1--typed-operations-and-lifecycle) and package consumer checks remain separate.

## Delayed failure bodies and server descriptions

The response headers, body and any compatibility retry belong to the same caller and open client. A delayed failure may complete after sign-out or disposal. Do not sign out a replacement user, deliver a stale message, fetch discovery on their behalf or retry a previous request in their session. An active 401 still ends the current session once. A current invalid response may still trigger older-server discovery and a compatible retry with unchanged intent.

Use a deterministic remote transport that releases text independently of the headers. While a 401 body is held, forget the caller or close the client. Expect someone_else or closed respectively and no sign-out callback. On a delayed invalid response, require the same protection before a compatibility lookup. Also change caller during a pending description, request a new description and complete the old one last. Require independent results, one description per identity and no loss of the current cache entry. Preserve the original failure when discovery is unavailable for the same person. A late failure must never affect the new user's request count.

The host owns identity changes and the lifetime. Keep the existing refusal vocabulary, generation checks, action validator, authorization, server descriptions and transport retry budget. Store only a per-client identity marker with pending work. No durable session state, token storage, timers, probing or background requests. No assertion of network cancellation. Dependencies are the existing draw Lifetime, HTTP Door and C08 compatibility negotiation. Main reviews transport isolation and package checks.

## Pending imports and transport waits

The caller initiating an import owns its upload reservation, local byte read, transfer, creation, library update and result. Changing the caller while bytes are pending ends that operation with someone_else. Closing the client ends it with closed. Neither event may wait for an unresponsive host, start the transfer or create an entry for the previous file. A new caller may import their own file normally. A delayed HTTP response, text body, binary body or retry timer must settle for the waiting consumer on the same events. Late success and failure must be observed without a new call or user-facing effect. Disposal of the client and a temporary pause of its UI are separate events.

Use the existing validated core action replies, React Calls, Wire, Library and draw Lifetime. Hold deterministic host promises open through a turn of the event loop, assert a typed refusal before resolving them and compare the sent methods, paths and known entries. Include a successful CSV import after a caller switch and a stalled binary read. Preserve the original serialized change ID for legitimate retries, no change to current-session 401 handling, no new timers, bounded per-call cleanup, no retained file content in persistent client storage and no server rollback claim. Existing server access, expiry and orphan upload policies apply. No token, storage, packaging or public wire changes.


## Canceled or refused MCP opens

An embedded chat file belongs to the single open invocation for which the host created its frame. Before the first view request, an MCP tool cancellation or an explicit error result ends that invocation. Keep its stopped or refused message visible, cancel the delayed fallback, ignore duplicate input and late success notifications, and issue no file request. A subsequent fresh frame may open the same authorized workbook normally. A missing result with no cancellation or refusal must retain the existing bounded fallback. Preserve the standard resource teardown acknowledgment and release the timer with the frame.

Use the installed MCP Apps bridge and browser resource on an ephemeral local server. Inspect the host call list after a late actual open result, and after the fallback interval on a separate canceled frame. Check the owner still sees the same revision and a new frame renders the original value. An explicit refusal must not be replaced by unrelated late content. No change to storage, file authorization, current open editing, draft semantics, public actions or approval. No provider access or new polling. Depends on T22, the existing MCP resource, draw Lifetime, and the caller isolation rules above.

## Pending user decisions

Apply the same caller lifetime to [ACTION-UNDO](ACTION-UNDO.md) after the transport has completed and the local approval question is waiting. End that wait as left on caller replacement or explicit sign-out. Keep unresolved questions isolated, avoid another action, and emit a success message only in the active caller's session. Verify a fresh request, an ordinary local leave, a review and an active approval with the same SDK. No extra timers, data stores, changes to approval authority or API additions.
