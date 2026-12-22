# SL-20 · Vector media in slides · D10

Start from `52fd558c86e2a8722739ebf4fae68c102c3d22f5`. Implement the
[vector workflow](expanded-plan.md#L1619) on the existing addPicture
and replacePicture commands. Preserve their bitmap-only behavior.

## Contract

An optional `svg` upload ID supplies passive vector art alongside the
required `upload` PNG rendition. Keep the slide position, crop and
replacement rules from [SL-19](picture-replacement.md). Author a local
DrawingML bitmap relationship and a distinct Office SVG extension
relationship. Never fetch a linked resource. Use the vector for display
when supported. The bitmap remains available to readers without SVG.
Expose the current `picture.rendition` on agent content and object reads
as `svg` for supported vector art, `bitmapFallback` for a vector
extension with only a usable bitmap, `bitmap` for ordinary raster art
and `unavailable` when no supported source is present. Replacing with
a bitmap removes the previous vector association.

Limit new SVGs to 1 MiB of UTF-8 XML, 1,024 elements, 32 nested levels
and positive integral pixel dimensions up to 4,096 on either axis.
Allow simple static geometry, solid colors and grouping. Reject
unsupported elements, external resources, event handlers, executable
content, links, foreign markup and declarations with side effects.
Validate before any browser image decoding. Require compatible PNG
proportions and refuse missing uploads or invalid input atomically.
In the editor generate the alternate PNG locally from the same artwork
when adding or replacing a picture.

## Verification

Use synthetic, self-contained artwork and a matching bitmap. Inspect
the actual slide XML, embedded media, relationship types and references,
drawing instructions, saved session and reopened PPTX. Verify
replacement, undo, redo and the bitmap fallback after an unsupported
vector import. Exercise discovery, access, replay, concurrency, editor
insertion, zoom and agent inspection. Check the generated bitmap in an
independent decoder. Leave native Office comparison and coordinated
qualification open.

## Focused evidence

At `a555b685` the engine refused both requests for embedded SVG
artwork and omitted the current bitmap rendition. `f8da0fd1` added
the two local image relationships and passive artwork checks. The
three cases and the focused deck and core regressions passed, 85 cases
in total. The PPTX was independently parsed, reopened, rendered and
read back after switching to an unsupported SVG and selecting its PNG.

At `852b9f3a` Chromium's insertion produced no picture. The first
failure occurred on the new SVG insertion, before the browser could
reach the subsequent crop and replacement controls. `e5d5574b`
validated the artwork before decoding it and submitted a local PNG and
the vector together. Chromium measured more painted pixels after zoom
and decoded the exported 160 × 80 PNG with the expected solid color.
The same case cropped the picture, replaced it with a valid 4 × 2 PNG
and switched it back to SVG. Both retained the 90 × 60 frame and 25%
left crop. The earlier SL-19 server and panel fixture has a valid PNG
header and an invalid compressed stream. Its placement assertions
remain useful. The new image check supplies separate visual evidence.

At `4ddde298` both isolated HTTP and MCP cases and both Chromium cases
passed. Temporary database cleanup, focused lint, formatting and strict
engine, server and browser types passed. New SVG uploads require pixel
width and height. Complex styles, text, filters and external references
are outside this passive subset. A direct SDK caller supplies a matching
PNG. The command checks PNG structure and proportions but cannot prove
that caller-supplied pixels depict the same artwork. The editor derives
its PNG from the actual SVG. No native Office, load or release claims
are made. Viewer copies remain subject to the existing privacy rules.
