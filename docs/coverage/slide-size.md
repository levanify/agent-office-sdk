# SL-02 · Change canvas dimensions

CMD-DECK-SET-SLIDE-SIZE takes width and height in points from 72 through 4032, an explicit portrait or landscape orientation and the resize policy. Reject an orientation inconsistent with the supplied dimensions. A square accepts either. Apply the same operation to all slides, including hidden slides, and to the master and layout anchors used for new slides. Preserve note pages, master inheritance, rotation, group child coordinates and font sizes. A table grid scales with its frame. A locked object or an unsupported anchor must stop the operation before any change.

For an original canvas of 960 by 540, resize to portrait 480 by 720. Fit scales all anchors by 0.5 and centers them vertically with a 225-point margin. Crop fills the height with scale 4/3 and shifts the content 400 points left. A box at 90, 60 sized 180 by 120 becomes 45, 255 sized 90 by 60 for fit, or -280, 80 sized 240 by 160 for crop. Cropping keeps the off-slide content editable.

Check PPTX size and reopened anchors, undo, invalid sizes, locks, thumbnail and stage behavior and saved geometry after reload. Compare the installed typed client with HTTP and MCP for discovery, authorization, stale requests, retry, restart and undo. Keep combined checks, performance and native PowerPoint separate.

## Independent edits to the presentation

Creating the first speaker note also creates a notes master and adds a reference in the presentation. Undoing an earlier resize must complete on the main revision, restoring the original dimension and anchor without detaching this new master or removing the note. Redo must preserve the note as well. Keep genuine size conflicts eligible for review.

## Focused results

- The [initial sizing case](evidence/sl-02-0cb6e583-red.json) failed with `invalid`. Commit `bdc75f37` registered the command and added the controls to Format. The package check verifies native size units and both exact box positions after reopening.
- The [thumbnail case](evidence/sl-02-eaa45f0e-thumbnail-red.json) found the second thumbnail at 227 pixels, inside the first thumbnail, which ended at 352. Commit `4e3092a6` keys cached row positions to thumbnail height. The browser checked non-overlap before resizing, after both policies and after undo.
- Revision `2f5e8000` first reproduced an unnecessary review when undoing a size change. Further checks account for viewer redaction of a fully off-slide rectangle and require exact revisions. The [retained failing case](evidence/sl-02-bbeed9f9-undo-red.json) returned `needs_review` instead of `done`. Commit `4e3092a6` splits presentation fields and preserves conflicts on the same field. The peer note survived undo, redo and two subsequent edits.
- At `ee0dcad6` the installed client, HTTP and MCP produced [78 matching observations](evidence/sl-02-ee0dcad6-integration.json). Thirteen files passed 145 tests with 4,589 assertions. The deck inventories grew from 55 to 56 public edits. The editor still has 72 commands, with slide sizing available through Format. Strict server and browser types, focused lint and formatting passed.

Native PowerPoint, performance, the new command catalogue pin and integrated checks remain open. Counts refer to this workstream revision.
