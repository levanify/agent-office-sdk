# SH-67 and DO-63 · Recover pending edits

The L2 rules apply to both types. A host can opt into storage for a particular authenticated session and file. Keep ordinary editing memory-only by default. Avoid storing credentials, access tokens, inverse operations, whole server responses or unrelated document contents. Only a trusted host can enable storage. Keep the journal private at rest and clear confirmed entries. A denied, unreadable or unavailable store must never cause the editor to announce durable recovery.

## Reopening an authenticated file

Store each pending local batch with its original change ID, recorded edits, base revision and ordering. Bind the journal to the service, organisation, actor, session, generation, file, file type and authority. Obtain a fresh authorized snapshot and check the current connection before replay. Never display or submit another scope's work. A closed or revoked session, a new generation, a signed file or insufficient permission stops automatic replay.

Send exactly the queued batch after reconnecting. A lost acknowledgement requires the same operation and ID. Keep the server's normal conflict and access checks, including range rights. Keep independent edits by others. Hold a collision for explicit review, including later dependent work. Reopening must preserve that review until the person dismisses or retries it. Confirmed work must leave the queue. Verify duplicate delivery, repeat reopen, restored undo, unavailable storage and the memory-only alternative. Verify the shared mechanism against both file types before claiming either row complete.
