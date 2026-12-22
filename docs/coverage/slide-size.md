# SL-02 · Change canvas dimensions

CMD-DECK-SET-SLIDE-SIZE takes width and height in points from 72 through 4032, an explicit portrait or landscape orientation and the resize policy. Reject an orientation inconsistent with the supplied dimensions. A square accepts either. Apply the same operation to all slides, including hidden slides, and to the master and layout anchors used for new slides. Preserve note pages, master inheritance, rotation, group child coordinates and font sizes. A table grid scales with its frame. A locked object or an unsupported anchor must stop the operation before any change.

For an original canvas of 960 by 540, resize to portrait 480 by 720. Fit scales all anchors by 0.5 and centers them vertically with a 225-point margin. Crop fills the height with scale 4/3 and shifts the content 400 points left. A box at 90, 60 sized 180 by 120 becomes 45, 255 sized 90 by 60 for fit, or -280, 80 sized 240 by 160 for crop. Cropping keeps the off-slide content editable.

Check PPTX size and reopened anchors, undo, invalid sizes, locks, thumbnail and stage behavior and saved geometry after reload. Compare the installed typed client with HTTP and MCP for discovery, authorization, stale requests, retry, restart and undo. Keep combined checks, performance and native PowerPoint separate.

## Independent edits to the presentation

Creating the first speaker note also creates a notes master and adds a reference in the presentation. Undoing an earlier resize must complete on the main revision, restoring the original dimension and anchor without detaching this new master or removing the note. Redo must preserve the note as well. Keep genuine size conflicts eligible for review.
