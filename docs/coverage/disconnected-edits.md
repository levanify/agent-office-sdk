# SH-67 and DO-63 · Recover pending edits

The L2 rules apply to both types. A host can opt into storage for a particular authenticated session and file. Keep ordinary editing memory-only by default. Avoid storing credentials, access tokens, inverse operations, whole server responses or unrelated document contents. Only a trusted host can enable storage. Keep the journal private at rest and clear confirmed entries. A denied, unreadable or unavailable store must never cause the editor to announce durable recovery.

## Reopening an authenticated file

Store each pending local batch with its original change ID, recorded edits, base revision and ordering. Bind the journal to the service, organisation, actor, session, generation, file, file type and authority. Obtain a fresh authorized snapshot and check the current connection before replay. Never display or submit another scope's work. A closed or revoked session, a new generation, a signed file or insufficient permission stops automatic replay.

Send exactly the queued batch after reconnecting. A lost acknowledgement requires the same operation and ID. Keep the server's normal conflict and access checks, including range rights. Keep independent edits by others. Hold a collision for explicit review, including later dependent work. Reopening must preserve that review until the person dismisses or retries it. Confirmed work must leave the queue. Verify duplicate delivery, repeat reopen, restored undo, unavailable storage and the memory-only alternative. Verify the shared mechanism against both file types before claiming either row complete.

## Shared connection checks

At `e2a86cbd` the [fresh connection cases](../../packages/react/src/connection/recovered-edits.test.ts) found no saved change after closing the editor and no review after a conflicting remote write. At `06e83ef9` the connection stores batches through an optional host adapter and reopens them with the original ID and base. Pending edits and review survive replacement of the editor. Existing undo now covers recovered work. The adapter refuses mismatched scope and failed conditional replacement.

Strict engine and browser types, lint and formatting passed. Four connection suites passed 31 cases with 94 assertions. These used the shared small server and an in-memory test store. They establish connection behavior only. The real encrypted browser store, true restart, file-specific exercises, authorization checks, service clients, dependencies and release evidence remain open.

## Missing acknowledgements and authority changes

An editor can close after the server commits an insertion and before the local journal records that acknowledgement. On reopen the newly allocated ID is already in the snapshot. Only the service can tell whether the original operation committed. Use its recorded result, keep a single insertion, remove the confirmed batch and retain undo. When a refused batch leaves later dependent changes queued, show them for review without sending them ahead.

A change of the authenticated session during an outage must stop recovery before the next send, even for the same user. Reject mismatched file, actor, organisation, service, generation, session or role. Do not load or overwrite a refused journal. Keep ordinary editing available with a visible warning if the local store fails. An explicit discard of a held collision should remain discarded after the next reopen.

At `ea37ff56` a committed insertion produced a false collision and a disconnected editor resent work after the session ended. The [boundary cases](../../packages/react/src/connection/recovery-boundaries.test.ts) also checked mismatched scopes, a viewer downgrade, explicit discard and a failed conditional write. At `e8cfb324` recovery requests the server outcome using the recorded operation, ID and base. It sends one recovered batch at a time and holds later queued batches on refusal. This removes the need for a new LocalCopy argument. A session change removes outstanding local writes from the active view before reconnecting. Four connection suites passed 33 cases with 123 assertions. Engine and browser types, lint and formatting passed.

## Opt-in encrypted browser storage

A host may pass an optional recovery policy to OfficeProvider. The host consents separately for an authenticated file by providing a non-exportable Web Crypto AES-GCM key with encrypt and decrypt usages. Without a key ordinary editing stays in memory. Never put that key, sign-in data or a plaintext edit in the SDK's persistent store. Use IndexedDB transactions with conditional replacement so a second tab cannot silently overwrite a different pending batch.

Identity comes from the authorized person and file reads plus the current web session returned by the account service. Check the same authority before sending a recovered batch. A new page must receive an authorized server snapshot. A wrong key, damaged data or failed transaction must leave the existing journal alone and make the problem visible. Never display recovery as durable until the write transaction completes.

Use a browser host with an isolated key and a real workbook. Go offline, type a value and wait for the encrypted record. Close the tab, edit another cell through the service and open a new tab in the same session. Verify both values and removal of the acknowledged record. Check a wrong key before allowing recovery. Also check document text and a same-target conflict. No access to another session's journal or to a revoked file is implied by possession of a key.

At `3f943513` the [two browser cases](../../packages/checks/src/beside-chat/private-recovery.test.ts) received no consent request for either artifact. At `dbd864df` the host can supply `recoverEdits` to `OfficeProvider`. The callback receives a recovery scope and must return the same private key for the same authorized scope on reopen, or decline. Only the pending edits and review data live in the encrypted IndexedDB record. The browser host owns key retention, consent and local data removal on logout. A fresh connection and permission check are required to open a file again. Unsubmitted keystrokes and disconnected cold starts are outside this implementation.

The original tests had two further failures. The accessible status includes the pending count. The workbook test also wrote text into A1 while B1 changed remotely, making A1 a row label. The existing meaning rule correctly refused that row. Three browser runs confirmed the refusal and isolated its cause by changing only the local input to a number. Reviewed amendment `3055647e` retained the original inputs and final values, waited for the full status, checked the row refusal and unchanged server values, and selected “Type it again” before checking the final workbook. The SHA-256 of the test changed from `01619aa79753c41930cc3b86039f76dfd26151160a6350fb8f878f87f08c9dd7` to `e7b7949e6a1edf2ff97a5f2f0d4ca515173ddfb7115fbed85923912577480568`. Both original failure receipts remain on the original revision.

The [independent cases](../../packages/checks/src/beside-chat/independent-recovery.test.ts) at `ae36cf62` verified automatic numeric reconciliation, an unreadable record before acknowledgement, removal afterward, and revoked file access. The four browser cases passed 20 assertions including wrong key, declined consent and independent document changes. The React consumer check passed. The four connection suites passed 33 cases with 123 assertions on this revision. Browser types, lint and formatting passed. These cases replace tabs within the same browser process. Full process restart, agent transports, combined checks and release gates remain open.

The shared page builder also passed its existing Bun chat build (four assertions) and Board mount (17 assertions) cases with the opt-in test host disabled.

## Restart the browser and resume a client request

Reopen the same disposable browser profile in a new browser process. Require fresh authorization on every launch. Persist two encrypted journals, reconcile independent cell changes once, and keep a document collision for review through a second restart. Explicit discard preserves the current server text.

For an authenticated agent the replica is its local ordered queue. A checkpoint consists of the original file ID, request, seen dependencies, base revision and change ID. The host must bind it to the original account and key, obtain consent and use private storage. The request already belongs to one server session. Before sending any pending edit, fetch the operation capability on that file with the original request and seen. Check the current generation, revision and permission. Stop on a session mismatch or refusal. Read what changed without altering the pending edit. Only an accepted edit or its identical retry confirms the batch. Preserve server approvals and exact conflict decisions. Cancel by discarding unsent work locally, or undo an acknowledged edit by its returned change ID.

Exercise the existing typed operations on both file types through the installed SDK and separate HTTP and MCP clients. Round-trip a synthetic payload through JSON, resume after an independent change and compare both values, undo, redo and retry. A collision in a later batch must leave every target unchanged. Verify a new session of the original person, a viewer, another organisation, stale generation and changed payload. Never log the request, change ID, sign-in data or the queued payload.

At `7f0bb18e` the [browser restart case](../../packages/checks/src/beside-chat/restarted-recovery.test.ts) passed seven assertions over three sequential headless Chrome processes in one disposable profile. Each launch reestablished the same synthetic web session. The first launch waited for both durable writes. The second reconciled A1 and B1 while a document paragraph conflict stayed unresolved. The third still showed that review, accepted explicit discard and kept the exact workbook revision.

The [client cases](../../packages/checks/src/server/recovery-clients.test.ts) passed 98 assertions, including 48 independent comparisons per file type. The installed SDK, HTTP and MCP agreed. The existing request-bound capability read returned a usable checkpoint and refused a new session of the same editor. The unchanged edit action supplied the authoritative acknowledgement. The synthetic JSON round trip tests the request protocol. It supplies no evidence of a third-party host's key management. Browser and server types, lint and format passed. Joint verification and performance remain open.

## Session changes during storage failure

Check session authority even after a local conditional write fails. While offline, enter a value and verify the storage warning. End the original session before reconnecting. Never resubmit or expose that pending value under the new session. Preserve the useful in-memory fallback when authority has not changed.
