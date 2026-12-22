# SL-06 · Master and layout editing

Inspect Slide designs as an editor to obtain the native master and layout IDs, their placeholder drawing IDs and types, geometry in points, and affected slide identities. Report any slide-local placeholder geometry that overrides inherited positions. Restricted roles must not be able to read unused templates, sample text, paths or metadata. Reject ambiguous layout names. Accept a unique layout name or native layout ID.

Create a named layout from an existing one on its master. Create a new named master together with a first layout and its own design, starting from an imported layout. Retain existing layouts and their placeholders. Author or rename a layout or its master, add placeholders, position an existing placeholder or restore layout inheritance. Preserve unedited content, theme references, media and unsupported markup. Resolve native IDs without relying on array order. Refuse conflicting names, invalid boxes, missing placeholders, unsafe locks and invalid binding requests atomically.

Bind a slide to the target layout, including explicit shape-to-placeholder bindings by ID. Preserve shape identities, text, styling, notes and manual geometry. Show which positions will continue to use a local override before applying. Verify imported layout variants, saved PPTX relationships, typed clients, editor controls, restart, retries, permissions, undo, redo and conflicts. Keep PowerPoint trials and timed qualification separate.

## Focused results

The imported layout case at [08c4e029](evidence/sl-06-08c4e029-red.json) recovered the original master but received an invalid refusal for the missing creation command. Revision `0d53dc5e` added the edit, a paged design reader for editors, a format panel and a separate undo record for the presentation master list. A new layout retains its source master. A cloned master receives its own theme. The editor can add or reposition placeholders and show the local position overrides before binding.

At `e670e699`, 168 tests across 22 files passed with 5,081 assertions. The reopened PPTX contained both original designs, distinct new masters and the added placeholder at its exact native coordinates. Other cases verified shape IDs after swapping content slots, master inheritance after a rename, role restrictions, browser undo and redo, registry coverage, independent peer work and review after a conflict. Strict engine, browser and server checks, lint and formatting passed.

The [integration record](evidence/sl-06-e670e699-integration.json) links 75 [observations](evidence/sl-06-e670e699-observations.json) from the installed SDK, HTTP and MCP. The same run refreshed [size](evidence/sl-02-e670e699-integration.json), [background](evidence/sl-03-e670e699-integration.json) and [theme](evidence/sl-05-e670e699-integration.json) comparisons for shared presentation code. Native, performance and integrated qualification remain open.
