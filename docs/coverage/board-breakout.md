# BO-36 · Breakout rooms

Expose board.breakout on installed Boards through the session action. The organizer owns the main Board and each room Board. Set up a bounded set of distinct room files with current revisions, explicitly assigned participants and visible frame IDs. Use existing file permissions. Never turn a room invitation into a grant. Require the assigned editors to have access to the main Board and their room. Use separate Boards so a user's access to the main canvas cannot disclose an unassigned room through snapshots or ordinary file reads.

Inspect the main Board to discover rooms available to the current participant. Join by room ID and current session sequence. Return only permitted room names and the selected room's assigned frame labels, identities, lock state and current revision. Ignore other groups in participant responses. Preserve the selected main frame when switching rooms. Leaving returns to the main Board without depending on continued child access. The editor keeps the main view mounted while showing the selected room.

A room edit uses an exact child revision with boardRoom containing the main Board ID, session and participant sequence. Accept only renameFrame updates for the current room's assigned, visible frames. Use the existing role checks, file locks, approvals, history and undo. Reject substituted and stale destinations. Recheck both files before returning or changing room work, including retries. Never cache private frame text in session or retry state.

Keep room assignments and each connection's position ephemeral. A signed-out connection cannot continue. Deleting a room, removing its participant or closing the meeting ends that route. Confirm the distinction between independently granted file access and a temporary room selection. Exercise two isolated rooms and a return to the main context through the editor, installed SDK, HTTP and MCP. Preserve the other session providers. No video conferencing or encrypted provider claim.

## Main selection

A nested frame is a valid selection on the main Board. Preserve its identity on joining, switching and leaving. The root-frame restriction applies to room assignments only. Keep children outside the projected room content.
