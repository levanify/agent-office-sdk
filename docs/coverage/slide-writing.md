# SL-16 · Vertical slide writing

D07 and D08 expose clockwise and counterclockwise quarter-turn writing on text boxes and shapes, alongside the current horizontal mode. Use `writingMode` inside `setShapeStyle.look.textBox` and `addShape.look.textBox` with values `horizontal`, `vertical` and `vertical270`. Persist the standard DrawingML values `horz`, `vert` and `vert270`. Keep `setParagraphStyle.style.rightToLeft` independent. A writing change preserves words, runs, insets, shape placement and rotation, and all unrelated appearances. Imported upright stacked modes remain distinct and unchanged until an explicit change.

Show current flow and paragraph direction through the existing “Text format of” object. Verify rotation, selection, mapped pointer input, mixed Hebrew and Latin runs and insertion in the real editor. The insertion caret must follow the text axis in a rotated shape. Exercise full and clean PowerPoint saves, repeated writes, rollback, undo and redo, role boundaries, restart and conflicting edits through installed SDK, HTTP and MCP. Track desktop PowerPoint and release performance separately.

## Focused verification

At `bde0a50d`, the shape creator and style edit refused vertical modes and the reader omitted stacked writing. At `18bf8bbd`, connector creation accepted text-box settings that could never apply. The reader and editor now use the layout's effective mode. A connector with explicit text-box settings fails before insertion.

On `a2c26bceeef77088bb7f9cabb690afd01e693fff`, 263 tests across 27 files passed with 2,948 assertions. The editor case verified the rotated caret and pointer selection in mixed Hebrew and Latin text, replacing exactly one letter, then verified the saved XML, undo, redo and reload. All 111 writing observations matched through the installed SDK, HTTP and MCP. Another 282 typography, list and format observations matched after the shared reader and panel changed. The engine, browser and server passed strict typing, lint and formatting.

Imported upright modes remain distinct on inspection and save. Their existing painter approximates the glyphs as turned text. Desktop PowerPoint, release performance and combined checks remain open.
