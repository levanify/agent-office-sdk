# SL-19 and CMD-DECK-REPLACE-PICTURE · D10

Start at `4782d55e2da9b2976f21e01fdd646927cfe8ede3`. Follow the
[replacement scenario](expanded-plan.md#L1618) and the existing D10
contract. Work with supported bitmap uploads. SVG stays separate.

## Placement and inspection

Keep the four original crop fractions and the old visible frame's
center. Use the proportions of the *visible* part of the new bitmap.
Its effective width equals the bitmap width times 1 − left − right.
Its height uses top and bottom in the same way. Fit these dimensions
inside the current frame with one scale factor. This preserves placement
when proportions match. A different aspect can shrink one dimension.
An uncropped replacement continues to fit the entire image. Keep the
rotation, flips, shared originals and existing description unless a
replacement description is supplied.

Expose the current `picture.crop` fractions and `picture.frame` in
slide points with rotation and flip flags in object and content entries
for positioned pictures. Use the same geometry for targeted and whole
slide reads. Never include the media bytes or internal path. Refuse a
missing or malformed upload, a non-picture target and an imported crop
with no visible area. A refusal must leave the deck unchanged.

## Checks

Use a 2:1 bitmap at x 40, y 20, width 160 and height 80. Crop 25% left,
12.5% right, 12.5% top and 37.5% bottom. The visible frame has x 80,
y 30, width 100 and height 40. A square replacement with the same crop
uses width 50 and height 40 at x 105, y 30. An uncropped square fitted
to the original frame remains 80 by 80. Check exported source rectangle,
frame, media relationship, description and unaffected duplicate, undo,
redo, snapshot and PPTX reopening. Verify the public SDK and independent
HTTP and MCP agent operations, discovery, permitted and denied access,
tenant separation, concurrent retries, undo and imported copy.

## Transport contract

After the local presentation boundary passed, an isolated request at
`b935f69ace4694fdd30045029c4a38794de70cd4` failed the server reply
check. The new placement was absent from the shared object and content
contracts. Include the optional placement shape in both replies.
Require four numeric source fractions and a frame with numeric x, y,
nonnegative width and height, rotation and both boolean flips. A
negative fraction can extend the image canvas. Preserve older entries
that omit the entire placement. Reject incomplete or mistyped geometry.
