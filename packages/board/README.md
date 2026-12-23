# @office/board

**Boards are in preview.** Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet.

Known limits: in the workspace a board has no comments panel, and it downloads only as PowerPoint slides.

Use `boards.create(title, host)` to start a board and `boards.open(bytes, host)` to reopen a saved one. Handle refusal results before applying edits. A session host supplies IDs and time. The public module also exports the viewport, spatial index and frame routing operations.

For offline edits, supply a revision and access grant to `boards.offline`. Recheck the grant when resuming.
