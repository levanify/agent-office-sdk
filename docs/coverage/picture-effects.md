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
