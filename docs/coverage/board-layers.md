# BO-05 · Frame layers and presentation visibility

The [layer contract](../coordination/units/boards/BO-05.md) includes CMD-BOARD-STACK-FRAME and CMD-BOARD-HIDE-FRAME. An authorized editor chooses a different sibling and places the selected group immediately above or below it. Its children move with it. Inspect overlapping hits in the renderer before and after, including on undo, redo and reopen. Reject a locked reference frame, a locked source or parent, a missing reference, self-placement or a different parent. Keep selected identity and ordered frame membership stable. Preserve the frame file encoding.

Visibility is a presentation property. Hide and show an entire group during presentation while keeping every object selectable in the editor. Show that status on an authorized read through optional frame.hidden and indicate it in the editor. An omitted value means visible unless an ancestor is hidden. A presentation preview excludes descendants of a hidden frame while leaving the authoring view and saved geometry untouched. Hiding an object does not restrict access to the file.

Keep basic hosts unchanged. Enable stack and presentation visibility independently using existing Board host announcements. A host without an announced operation must omit it from discovery and refuse direct writes. Verify the installed client, HTTP and MCP against worker persistence, ordered identities, retry, competing edits, viewer restrictions, a foreign tenant and undo. Import a separate layered fixture, export and reopen, and check the audience view and relative stack after replay. Native and timing checks remain separate.

## Provider scope

Keep the eight geometry commands available on the existing layout engine. Reserve stack and visibility for a presentation-capable engine derived from the same registry. The workspace can replay all ten while its service independently checks which commands it advertises. Verify failed batches including prefixes against the basic five commands, the eight layout commands and all ten presentation commands. All three must restore bytes, history, pending redo, revision and notifications together.

## Evidence

At `40c8919e07c0ea8f60f6a6f436c815757860f300` a locked reference was accepted. The two host checks also failed to find the requested commands. Their original assertions about the shared geometry engine conflicted with BO-03. Keep that attempt as history only. The [separate scope failure](evidence/bo-05-8f3771b6-5-red.json) at `8f3771b6ff1ba204c7e998d9f197cbfbc41e1436` found both presentation operations in the geometry-only engine. Keep the original BO-03 check intact. The rollback contract now exercises all five basic, eight geometry and ten presentation commands as well as the full Board engine.

At `59254293d457b2889c49dd7f7157513c87d6be76`, 213 focused checks across 66 files passed. Changed files passed lint and format. All three strict type checks passed. The [60 layer observations](evidence/bo-05-59254293-integration.json) cover access, discovery, placement, visibility, stale writes, retries, restart and undo. The 303 earlier BO-01 through BO-04 observations matched. Browser checks confirmed overlap hit order, undo and redo, a suppressed subtree in preview and its continued availability to editors and viewers outside presentation.

The optional boolean frame.hidden in ACTION-FETCH changed this branch's output digest from `f4d1764fad155b2bd887b0be6147a0184fb7e9c2aa6ac3662a99dc72817d9f29` to `799588b7bcfe496e1f6c76c53fee071f657d8177fec8165222ab318f6efa73a5`. Combine sibling changes before updating the registry. No announcement or released answer changed. Native and performance evidence needs a final integrated revision for BO-01 through BO-05 and the commands. Keep all earlier reports as history.
