# BO-08 and BO-11 · Board typography and shape presets

Follow the [typography](../coordination/units/boards/BO-08.md) and [shape](../coordination/units/boards/BO-11.md) contracts. Use styleFrame and renameFrame under the existing Board layout and operation permissions. Reuse the saved shape's text bounds and the shared font book in the editor and SVG. Center each line in the shape using measured world coordinates. Wrap long labels at the same boundaries and preserve literal text. Clip the original frame at the containing region without shifting its text. Zoom should scale glyphs and spacing together, preserving line breaks and the stored style.

Test the shape center and an unoccupied corner over a lower frame, edit at high magnification, undo, redo, restart and compare the rendered result with the exported SVG. Include immutable template copies, viewer and tenant refusals, retry and competing edits across installed client, HTTP and MCP. Check invalid sizes, colors and presets. Keep the native and timing checks separate. Render only visible intersections and keep font preloading within the Board opener.

## Focused verification

At f4cd4b58 the browser placed the label center 91.40625 pixels left of the diamond center. The empty corner already selected the shape underneath. At 36c0f27e the editor measures the label in the shared drawing text box. At cca13397 the browser centering check passed and its coordinates, font properties, text and line breaks matched the independently saved SVG after five zoom steps, undo, redo and reload.

The focused run passed 197 cases in 56 files. All [72 client comparisons](evidence/bo-08-cca13397-integration.json) matched. Template copies retained the label and shape, and undo restored the same SVG bytes. Integrated, native and performance qualification remains open.
