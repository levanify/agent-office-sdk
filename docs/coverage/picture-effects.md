# SL-21, SL-21-EXT · Picture effects · D10

Start from `1cf69867d1211af4e6a90e6a33695c74de5122bb`. Extend
[setShapeStyle](expanded-plan.md#L1620) for pictures. Keep the existing
line and shadow fields. Add three independently optional look fields.

- `glow` takes a colour and a 1–100 point radius.
- `reflection` takes a 0–100 point gap in `distance`, a starting
  opacity from 0 through 1 and a length from 0.01 through 1 of the
  picture height. Mirror the cropped picture below its local frame.
  Fade to transparent over the requested length.
- `filter` offers grayscale, blackWhite at 50% and sepia duotone.
  Use standard DrawingML picture transforms. No application-specific
  artistic image layer is required for these three presets.

Use `none` to clear each setting. Preserve siblings, source and crop,
placement and unrelated imported effects. Refuse a conflicting effect
graph or an unsupported variation of the property being replaced.
Reject non-picture targets and invalid settings without partial writes.

Expose `picture.effects` with a conservative painted `bounds` box in
slide points, resolved border and shadow, plus each supported active
glow, reflection or filter. Respect rotation and flips. A 120 × 60
picture at (100, 70) with a four-point line and eight-point glow
covers x 90–230 and y 60–140. Add a sharp shadow 16 points right to
extend the right edge to 238. Add a half-height reflection six points
below to reach y 166. Its combined bounds are (90, 60, 148, 106).

Test the actual slide XML, drawing instructions, supported effects
combined and cleared, native data preserved through unrelated changes,
snapshot and PPTX reopening, viewer restrictions, shared agent reads,
undo, retries, conflicts and editor controls. Bound the painter to
fixed sampling steps. Native PowerPoint appearance, unsupported
application-specific effects and coordinated release checks remain
separate evidence.

## Focused evidence

`0a500599` recorded three runtime failures against the original
commands. The strict SDK also required explicit rotation and flip
defaults on the comparison rectangle. After setting the product patch
aside, `b6fcb63e` supplied those three defaults in the renamed
picture-appearance case and reproduced all three failures with
identical assertions. The receipts bind to that typed replay. No
protected reference, prior claim or assertion changed. `134690f1`
implemented the treatments, conservative bounds, typed reply and
drawing. The 70 focused engine and return-path cases passed. Snapshots,
PPTX reopening, raw XML and transformed instructions were checked.

`1714a61d` found no picture filter in the Format panel. A first pass
nested the options inside the field label. The browser saw all four
choices as part of the label. A separate label now identifies the
control. The integrated editor case checks agent discovery, role and
tenant restrictions, concurrent replay, changes through both
transports, stale edit refusal, undo, redo and an imported copy.

`33b7d7f1` passed the two isolated Chromium scenarios with database
cleanup. Engine, server and browser types, focused lint and formatting
passed. The painter approximates glow with eight outline passes and
reflection with 24 clipped bands. The supported Office subset is
DrawingML outer shadow, border, solid glow, unblurred downward fading
reflection, grayscale, fixed threshold and sepia duotone. Other
artistic layers and arbitrary reflection transforms are outside the
verified subset. Native appearance, performance and integrated release
evidence remain open.

## Replacement after styling

Extend SL-19, SL-20 and SL-21 together. When changing the media behind a
styled picture, retain the color treatment, transparency and unrelated
imported filters and extension data. Remove the old source identifiers.
Switch only the Office SVG extension while keeping other extension
siblings in their original order. A separate imported image layer that
points at another asset cannot be safely rebound. Refuse that case
without altering the deck. Verify vector-to-bitmap and bitmap-to-vector
edits, exported relationships, agent reads, imported effects and undo.

At `c812b070` replacement discarded grayscale and a separate imported
image layer. `2ed6fb3a` keeps the existing DrawingML effects and
unrelated extension children while switching SVG and bitmap bindings.
It refuses to transfer effects with their own media references. Both
cases and the focused regressions passed, 89 cases in total. Strict
engine, browser and server types passed alongside focused lint and
formatting. All 49 claim histories touched on this branch were checked
again against the retained native comparison catalogue.
