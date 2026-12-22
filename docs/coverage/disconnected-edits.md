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
