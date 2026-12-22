# BO-33 · Private reveal

A Board editor starts board.brainstorm through the session action with the current file revision, scope board, and an optional earliest reveal time. A batch belongs to one contributor on one signed-in connection. Each participant can prepare their own batch. An agent acts on its own connection. The agent cannot inspect pending work on the person's web connection. A private session never writes a Board snapshot, history entry, preview, search result or other participant's session. The editor clearly states who will see the notes after release.

Keep a bounded private session with an expiry, a random session identifier and a sequence. Submit a batch of plain note frames, inspect it, undo or redo the pending contents, or close to discard. Every mutation checks current editor access, Board revision and session sequence. Refuse expired, stale and disconnected sessions. Clear pending material on close, expiry or host restart. Never persist a private note body in the session replay ledger. A retry has no duplicate effect and cannot be used to recover a closed session.

Reveal requires an explicit confirmation of the Board audience. Use an ordinary exact revision edit with boardReveal containing the current session, sequence and scope, and precisely the ordered addFrame edits returned to the author. Refuse too early, substituted batches, copies into drafts, stale Boards, lost permission and unapproved agent requests. Route through ordinary licensing, approval, history and undo. The commit consumes the private batch once. Record the new audience in history. Retries converge on the same published change. Undo removes the public batch together and never makes a closed private session readable again.

Exercise the mounted editor, installed SDK, HTTP and MCP on isolated fixtures. Check pre-reveal authorization, preview isolation, duplicate delivery, stale messages and audience history, including separate agents and revoked participants. No claim of end-to-end encryption, cross-host session recovery, scheduled automatic publication or native interoperability.

## Interrupted page

When the page loses the session identifier but the original sign-in is still valid, starting again with no new time resumes the pending batch. Preserve its earliest reveal time, sequence and contents. Do not extend its lifetime on inspection or reuse it across a new sign-in. An explicit close discards the batch. A disconnected agent cannot complete a pending approval. A deleted Board cannot return a private session.

## Focused verification

Board build `702d0b70` after `6beee4b9` passed affected engine, server and browser types, lint and formatting. All 274 cases in 100 files passed with 4,554 assertions. The [78 client observations](evidence/bo-33-702d0b70-observations.json) compare 26 operations on each of the installed SDK, HTTP and MCP. The mounted editor revealed two notes in one revision to an independent viewer only after explicit confirmation.

- `a5413a84` exposed missing Board session discovery, creation and editor controls. `0b8e25fa` introduced guarded sessions and explicit approval. `a1e7a47f` added the client comparisons.
- `ebb2b921` reproduced a lost session after reloading the page on the original sign-in. Disconnection and deletion were already refused. `702d0b70` allowed recovery without overriding the original reveal time. The same service checks passed.
- Historical receipts remain in place. The focused run repeated the shared Board comparisons and verified 48 histories across 83 Board and host records. Unchanged inherited source discrepancies remain for combined verification.

BO-33 remains partial pending combined contract registration and the comprehensive run. Private sessions are local to one running service. Native and performance checks for the affected Board workflows remain open where applicable.
