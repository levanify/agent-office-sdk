# BO-06 and CMD-BOARD-LOCK-FRAME · Accidental edit locks

Follow the [lock contract](../coordination/units/boards/BO-06.md). Keep the existing board.lockFrame editor command, explicit boolean and stable frame ID. A lock blocks movement and editing on the frame and all descendants. It never changes who may read, edit or share the file. Only an editor with that operation may explicitly unlock the named frame. An independently locked child stays locked after the parent unlocks.

Reject a drag on a locked descendant before any preview. Reject a release when an intervening change invalidates the gesture. Keep a blocked target and its descendants unavailable as parents. Restore available choices on unlock and skip edits for stale forms. Verify lock and unlock, a failed batch containing an earlier change, undo, redo, browser controls, independent imports, reopen, competing edits and retries. Compare viewer, editor and foreign tenant outcomes on installed client, HTTP and MCP. Keep native and timing checks open.

## Focused verification

At 00a71bbe a locked grandchild could begin a drag. The parent picker offered both a locked root and a child of that root. The ancestry check and disabled options at 213ad160 prevent both actions. Explicit unlock restores valid choices. At ef3e5ab7 the browser, engine and server runs passed 186 cases in 49 files, including the [66 lock comparisons](evidence/bo-06-ef3e5ab7-integration.json). A refusal in a batch leaves earlier edits unapplied. Removing the parent lock preserves independent child locks. The full integrated revision still needs qualification, including timing and applicable native checks.
