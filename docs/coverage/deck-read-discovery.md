# ACTION-FETCH · Discover presentation object addresses

SL-03, SL-05, SL-06, SL-08, SL-09 and SL-10 use the same object reader. An agent should be able to ask about a deck before deciding which edit to request. The public fetch schema must name the object mode and show usable place examples for slide backgrounds, the inherited theme, available designs, sections, numeric labels and text formatting. Keep both sheet range and cell history instructions.

Use Background of Slide 1, Theme of Slide 1, Slide designs, Slide sections, Slide numbers and Text format of Slide 1/Title 1. Slide 1 and Title 1 illustrate the addresses supplied by the outline. The result comes from the current file under the existing access checks. A missing or inaccessible target must never fall through to a different object. Examples must not contain a real file identifier, tenant or session.

The examples live in the shared typed action used by clients and discovery. Listing tools must require no artifact access or extra request. A read must leave the revision, undo queue, original file and native field caches unchanged. Exercise the generated schema and verify each route against a real fixture, including after reopening. Keep client comparisons and release qualification separate from the schema check.
