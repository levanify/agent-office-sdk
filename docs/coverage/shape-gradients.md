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

## Focused evidence

`68e2f040` recorded three SDK failures and one reply-schema failure.
`473f8622` added linear stop creation, per-stop editing and resolved
inspection. The three SDK cases, three adjacent picture-effect
regressions and the client case passed. The painted result contained
the theme-derived colour, the 40% opaque middle stop and dash lengths
of 8, 6, 2 and 6 points. Independent package checks matched the
native theme slot, 0.60 edited stop position, 75° angle and dotted
stroke. The transform and untouched theme stop were unchanged.

`b8c93458` recorded the missing Format control.
`d4c2a4ce` supplied the editor. Chromium, PostgreSQL, HTTP and MCP
passed a separate 23-assertion case for creation, stop insertion,
movement, angle, dash, atomic replay, permission denials, undo, redo,
removal and import. Database cleanup passed. Engine, server and
browser types, targeted lint, formatting, 14 claim histories and
79 linked hashes passed.

Editing an individual stop keeps the other native colours. The
editor's opacity control explicitly sets that stop's resolved RGB
with the new opacity, so changing opacity can detach a theme colour.
Use a theme colour object with opacity through the SDK to retain
that link. Radial gradients, patterned strokes, custom dash creation
and native PowerPoint qualification are outside this focused result.
Full validation and measured performance remain open.

## Follow-up contract · SL-25 theme retention

At `8694cd9e`, editing opacity in Format supplies a fixed colour
to the colour operation. This replaces the theme relationship of
the selected stop even when the user only intended to adjust alpha.
Support `gradientEdit` with action `opacity`, index and normalized
opacity. Change only the alpha transforms of an explicit stop. Keep
the native colour type, theme slot, tint or shade and every other
stop. Verify through the editor and the exported presentation.

`04f700b0` reproduced the missing `accent2` scheme reference in
the actual file downloaded after the editor changed opacity to 40%.
`f38f5222` replaces only the stop's alpha transforms. The earlier
editor limitation above is resolved. The same browser now finds
`accent2`, 75000 luminance modulation, 25000 offset, 40000 alpha and
the original second colour. Both PostgreSQL browser cases passed
alongside four SDK and client checks, three strict type checks,
lint, formatting and three affected proof histories with 35 hashes.
