# SL-03 · Resolve and edit a slide background

SL-03 and CMD-DECK-SET-BACKGROUND already accept a solid colour, an uploaded image, a two-stop gradient and null to restore inheritance. Add the missing gradient controls. Show the effective fill and the level supplying it in the editor and in an object read. Read `Background of Slide 1` or substitute the stable slide ID. Keep current slide and shape addresses intact, including a shape named Background. Return a slide identity, a source of slide, layout, master or default and fill details. Keep picture bytes, file paths and upload IDs private.

Resolve the same fill for drawing and inspection. A local solid, gradient or picture overrides the layout and master. Null restores the next applicable layer without changing another slide. Retain gradient angle and both colours, source and opacity through PPTX export and reopen. Verify deterministic inspection after reorder and undo. The editor must switch between a gradient, a picture and the inherited fill without recreating a slide.

Compare the offline installed client, HTTP and MCP for discovery, retry, restart, stale edits, invalid inputs, cross-organization isolation, permission checks and undo and redo. Native PowerPoint and timed performance are separate gates.

## Use and inspect

Open Format without a shape selected. Set the start and end colours, enter an angle from 0 to 360 degrees and choose Apply gradient. Picture as background uses the existing upload flow. Use inherited background clears the override for the selected slides.

For a typed action client, HTTP or MCP use `fetch` with the file ID, `what: 'object'` and `place: 'Background of Slide 1'`. The first object has the stable slide ID. The JSON in its text contains `source` and `fill`. Use that ID as a member of `slides` for `setBackground`. The command accepts, for example, `background: {from: '#13579B', to: '#ACE024', angle: 135}`. Use `background: null` to restore inheritance.

## Focused results

The [initial read](evidence/sl-03-b27d0d2b-red.json) returned `invalid`. During implementation the browser showed the old layout status even after the saved file contained a gradient. The slide facts previously represented gradients and pictures as the same generic value. Commit `ed60429d` shares a fill resolver across drawing, facts and inspection. The browser case checks current status against persisted XML after each edit and after reload.

At `ed60429d` 13 focused files passed 150 tests with 2,273 assertions. These include the protected display regressions. [All 78 fill observations](evidence/sl-03-ed60429d-integration.json) and [78 repeated sizing observations](evidence/sl-02-ed60429d-integration.json) matched. The installed client, HTTP and MCP compared the inherited colours, angle, stops, roles, rollback, restart, privacy and undo. Strict server and browser types, focused lint and formatting passed. Native PowerPoint, performance and combined release qualification remain separate.
