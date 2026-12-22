# BO-05 · Frame layers and presentation visibility

The [layer contract](../coordination/units/boards/BO-05.md) includes CMD-BOARD-STACK-FRAME and CMD-BOARD-HIDE-FRAME. An authorized editor chooses a different sibling and places the selected group immediately above or below it. Its children move with it. Inspect overlapping hits in the renderer before and after, including on undo, redo and reopen. Reject a locked reference frame, a locked source or parent, a missing reference, self-placement or a different parent. Keep selected identity and ordered frame membership stable. Preserve the frame file encoding.

Visibility is a presentation property. Hide and show an entire group during presentation while keeping every object selectable in the editor. Show that status on an authorized read through optional frame.hidden and indicate it in the editor. An omitted value means visible unless an ancestor is hidden. A presentation preview excludes descendants of a hidden frame while leaving the authoring view and saved geometry untouched. Hiding an object does not restrict access to the file.

Keep basic hosts unchanged. Enable stack and presentation visibility independently using existing Board host announcements. A host without an announced operation must omit it from discovery and refuse direct writes. Verify the installed client, HTTP and MCP against worker persistence, ordered identities, retry, competing edits, viewer restrictions, a foreign tenant and undo. Import a separate layered fixture, export and reopen, and check the audience view and relative stack after replay. Native and timing checks remain separate.

## Provider scope

Keep the eight geometry commands available on the existing layout engine. Reserve stack and visibility for a presentation-capable engine derived from the same registry. The workspace can replay all ten while its service independently checks which commands it advertises. Verify failed batches including prefixes against the basic five commands, the eight layout commands and all ten presentation commands. All three must restore bytes, history, pending redo, revision and notifications together.
