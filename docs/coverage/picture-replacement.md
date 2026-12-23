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

## Focused evidence

At `4e854f7f` all three engine cases failed. The crop reset, the
inspection omitted placement and replacement accepted an invisible
source. `b935f69a` repaired placement in the replacement edit and
object and content reads. At `6da7598f` both the isolated server case
and the direct reply case failed. `ce7fef40` bound both forms of
inspection to the shared optional picture contract. `805fc9d3` checked
the editor's Replace button against separate MCP reads before and
after undo and redo.

The focused runs passed 85 deck and related cases, 20 contract cases,
one HTTP and MCP scenario and one Chromium editor scenario. Both server
runs used isolated temporary databases and passed cleanup. The first
browser attempt used an incomplete accessible name. Including the
percent unit matched the existing field. Engine, server and browser
strict types, focused lint and formatting passed.

Keep SL-19 partial until integrated validation, performance and native
PowerPoint evidence are available. The coordinator owns merging parallel
additions to the shared fetch schemas and updating their shared hashes.
No native application, protected reference or release decision changed.

## Unset crop and repeated uploads · D10 SL-19

The D10 every-edit round trip compares the saved package before and
after replacing the uncropped logo with another upload of identical
bytes. The original replacement operation wrote an explicit full-image
source rectangle in this case. Preserving the old fill alone removed
that distinction. Restore the explicit native source rectangle for
replacements with no prior rectangle. Keep an existing rectangle,
including asymmetric proportions and native attributes, unchanged.
Check the exported slide XML as well as exact undo and replay.

At `8bc5a5c2`, the exported logo had no source rectangle after
replacement. `3866c2a9` fills only the missing rectangle and preserves
one that is already present. The exact D10 round trip and focused
matching-upload case passed in the 81-case SL-26 run including
asymmetric crops, undo and replay. Original assertions are unchanged.
