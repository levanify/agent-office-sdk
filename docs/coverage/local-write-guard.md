# SDK-LOCAL-BATCH and SDK-LOCAL-EVENTS

## Host policy on local changes

A trusted host can supply the same synchronous Guard as the change engine, scoped to one already authorized local file. This is a host integration hook. It cannot protect bytes held by an untrusted caller. Servers must independently enforce identity, tenant, file and role checks. Existing standalone callers that own the entire file and omit the guard retain their behavior.

After resolving a command, give the guard its stable touches, actual step name and zero-based batch index, including on undo and redo. Also pass the guard to settlement to check indirect touches. A person or agent using the same handle receives the original typed refusal. Do not call the guard for a stale revision. Check current policy on every attempt. Denial must roll back preceding changes, leave the saved bytes, undo and redo history and revision intact and emit no change. Retrying an allowed batch against that same revision applies once. No host callback or policy is serialized. On reopen the new host supplies its own policy. Do not create a second history or copy the document to check rights. There is one synchronous decision per resolved step, plus any settlement check.

## Command acceptance

Exercise CMD-BOARD-ADD-FRAME, CMD-BOARD-MOVE-FRAME, CMD-BOARD-RENAME-FRAME, CMD-BOARD-LOCK-FRAME and CMD-BOARD-REPARENT-FRAME independently against a two-frame scene. Exercise CMD-RECORDS-CREATE-TABLE, CMD-RECORDS-ADD-RECORD, CMD-RECORDS-SET-FIELD and CMD-RECORDS-DELETE-RECORD against a populated table. For each command verify denied and allowed submissions, changed bytes, revocation during history navigation, exact restoration and repeatable redo. Also deny the second step of an Office batch and verify no visible partial edit or notification. Public transport and installed package verification remain independent requirements.
