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
