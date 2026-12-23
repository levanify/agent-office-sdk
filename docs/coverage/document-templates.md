# DO-56 · API templates

A Word document can hold typed slots that an editor or a program fills with business data. Write a slot as text in the document. Use `{{client}}` for text, `{{total:number}}` or `{{total:number:#,##0.00}}` for a number and `{{due:date}}` or `{{due:date:yyyy-MM-dd}}` for a date. A question mark after the name, as in `{{note?}}`, makes the slot optional. A name starts with a letter and has up to 32 letters, digits or underscores. Slots work in the body, tables, headers and footers.

Repeat content with a marker paragraph `{{#items}}` before it and `{{/items}}` after it. In a table, put the two markers in the first and last cell of the rows to repeat. One section cannot hold another, and each name marks one section.

Use one command, `populate`, with `values` by slot name. A text slot takes text. A number slot takes a number. A date slot takes a calendar day such as `2026-12-18`. A repeated section takes a list with one object for each row, and an empty list removes all rows. `null` leaves an optional slot blank. Refuse an unknown name, a value of another type, a blank required slot, a malformed slot or an unknown row field before anything changes, and name it with its place. A value is plain text and is never read as another slot.

Leave a slot without a value as it is. With `requireAll: true`, blank the optional slots without a value and refuse if a required slot has none. Say which slots and where they stand.

Keep each filled value in a Word content control that remembers its slot, and keep the template of each repeated section in the file. Populating again replaces the values and writes the rows of a section again, so the second run with the same data gives the same text and the same number of rows. Text outside slots and sections stays, also when people changed it in between.

`dataRevision` is a whole number that the sender counts up. Store the last one. Refuse an older one with `changed_since` and accept the same or a newer one.

Inspect with an object read of `@slots`. Return each slot with its place, name, type, state and current text, and each section with its fields and number of rows. Only editors and owners get this list. Inspection changes nothing.

Preserve slots, values and sections through undo, redo, save, Word export and reopening. Verify the editor, direct SDK, installed client, HTTP and MCP with roles, tenant isolation, stale changes, retry and refusals. Native Word display, performance and release qualification remain separate.
