# BO-36 · Breakout rooms

Expose board.breakout on installed Boards through the session action. The organizer owns the main Board and each room Board. Set up a bounded set of distinct room files with current revisions, explicitly assigned participants and visible frame IDs. Use existing file permissions. Never turn a room invitation into a grant. Require the assigned editors to have access to the main Board and their room. Use separate Boards so a user's access to the main canvas cannot disclose an unassigned room through snapshots or ordinary file reads.

Inspect the main Board to discover rooms available to the current participant. Join by room ID and current session sequence. Return only permitted room names and the selected room's assigned frame labels, identities, lock state and current revision. Ignore other groups in participant responses. Preserve the selected main frame when switching rooms. Leaving returns to the main Board without depending on continued child access. The editor keeps the main view mounted while showing the selected room.

A room edit uses an exact child revision with boardRoom containing the main Board ID, session and participant sequence. Accept only renameFrame updates for the current room's assigned, visible frames. Use the existing role checks, file locks, approvals, history and undo. Reject substituted and stale destinations. Recheck both files before returning or changing room work, including retries. Never cache private frame text in session or retry state.

Keep room assignments and each connection's position ephemeral. A signed-out connection cannot continue. Deleting a room, removing its participant or closing the meeting ends that route. Confirm the distinction between independently granted file access and a temporary room selection. Exercise two isolated rooms and a return to the main context through the editor, installed SDK, HTTP and MCP. Preserve the other session providers. No video conferencing or encrypted provider claim.

## Main selection

A nested frame is a valid selection on the main Board. Preserve its identity on joining, switching and leaving. The root-frame restriction applies to room assignments only. Keep children outside the projected room content.

## Focused verification

Build `6335922b` after `45a9674d` passed engine, server and browser strict types, lint and formatting. All 281 cases passed across 105 files with 4,703 assertions. The [90 observations](evidence/bo-36-6335922b-observations.json) cover 30 operations each on the installed SDK, HTTP and MCP. A mounted host assigned two room Boards. A second participant chose a main frame, updated a permitted label, switched rooms and returned to the same selection. An independent read verified both room files and the unchanged main file.

- `a173440c` exposed missing discovery, authorizations and editor controls. `a2154f68` implemented the room service and editor. `0cdb2038` compared client paths. `78ac9544` checked competing joins, locks, hidden content and expiry.
- `ed7e2723` exposed an invalid refusal on entry when the main frame was nested. `6335922b` limited the root requirement to assigned room frames. Nested return and all other service cases passed.
- The focused run repeated comparisons and verified 49 histories across 84 checked Board and host records. Unchanged inherited discrepancies remain for integration.

Each meeting lasts at most one hour in a single service and supports up to 12 room Boards with 64 assigned root frames each. Participants retain their existing rights outside the meeting. To keep content private, use separately permissioned room Boards. BO-36 remains partial pending joint registrations and release checks. No meeting media, multi-host routing, native or performance qualification is claimed.
