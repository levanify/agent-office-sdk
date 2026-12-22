# SL-25 · D08 · Shape gradient and stroke editing

Baseline `1ac365a326a284ed08e5c44ebbe787a81ea6bb41`. The
[shape paint contract](expanded-plan.md#L1629) requires gradient
stops, theme resolution, stroke patterns and saved geometry.
The reader and painter already handle multiple gradient stops.
Creation currently accepts only the two endpoint form. The editor
shows a generic fill description and cannot edit individual stops.

## Inputs and outputs

Keep the existing two-colour syntax. On `addShape` and
`setShapeStyle`, also accept a linear `look.fill` with angle in
degrees and 2–128 `stops`. Each stop has a normalized position
`at` and a fixed or theme `colour` with optional opacity. Preserve
equal-position stop order for sharp transitions. Store angle and
stop offsets at DrawingML precision. Keep line width, native dash
and theme references independent from fill edits.

On `setShapeStyle`, `look.gradientEdit` edits an existing explicit
linear gradient in place. Support setting the angle, moving,
adding, removing and recolouring individual stops by zero-based
index. Reject contradictory fill operations, unknown indices and
invalid ranges atomically. Keep unrelated theme and opacity nodes.
Preserve unsupported imported gradients unless explicitly replaced.

Targeted shape inspection returns `shapePaint` with resolved fill
and stroke colour, opacity, native dash name, width, and the list
of stop offsets and colours for gradients. Make linear stops
operable in Format. Preserve normal shape selection and geometry.
Reuse the existing drawing resolver. No change to slide backgrounds.

## Acceptance

Edit a three-stop theme gradient with a translucent middle colour
and a dashed stroke. Verify actual painted instructions, raw PPTX
relationships to the theme and stop attributes, slide coordinates,
saved and reopened decks, undo, redo, permissions, retry and
transport discovery. Check earlier two-colour gradient import,
multi-selection refusal and competing style changes. Keep the
native Office and integrated release gates open.
