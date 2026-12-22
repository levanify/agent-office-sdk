# SL-22 · D08 · Connector attachments

Start from `a70b80dcf635e6d1f7bddf24d58939d23c49dc45`. The
[roadmap case](expanded-plan.md#L1626) requires attaching lines and
keeping both ends aligned when shapes move. Existing imported ties
already follow compatible movement and release on target deletion.
Reuse those native ties and existing movement semantics.

## Contract

Add an optional `connectorPorts` to addShape and setPosition. Each
`start` or `end` names `target` by shape address or stable anchor and
`site` by the nonnegative, zero-based index from the actual geometry.
An omitted end keeps its existing coordinates and association. A null
end on an existing connector detaches it in place. For new lines, use
the requested position as the seed for unattached ends. On setPosition,
reconnect one line at a time in a separate edit from any manual move.
Keep straight, bent and curved line transforms, including group-local
coordinates. A site follows its target's rotation, flips and group
transforms. Use native drawing numbers and indices in the slide.

Expose `connectionSites` on supported shapes and pictures and
`connector` on lines in object and targeted content replies. Give x
and y in slide points. Give a stable `target` and a `site` for each
attached endpoint. Preserve text extraction and ordinary unbound
drawing behavior. Reject inaccessible, cross-slide, non-shape,
connector-to-connector, unknown and out-of-range sites atomically.
Honor locks. Detect conflicting movement or removal of an attachment
target, including any containing group.

## Checks

Start with 80 × 40 rectangles at (20, 30) and (300, 90). Their right
and left sites are (100, 50) and (300, 110). Move the first, rotate
and flip the second, then verify both endpoints in content and in
independently parsed PPTX XML. Reattach one end, detach the other and
verify deletion, copy, undo, redo, snapshot and PPTX reopening.
Exercise the editor, typed SDK, HTTP and MCP agent workflows with
role, isolation and retry checks. Native Office trials remain separate.
