# DO-48 · Live Word references

An editor can choose a public bookmark in the Reference menu. Offer
its page, and its words when the bookmark covers one paragraph. Omit
missing destinations and internal Word marks. Keep distinct text
references attached to their original targets even if separate local
editing sessions start numbering new identifiers from the same value.
Reuse a mark only for the same target range.

Check that moving a picture and its caption across a page boundary
changes both the number and page in the rendered text and in the saved
Word fields. Edit the text of a referenced heading and check dependent
fields. Preserve locked fields and unsupported switches with their
stored results. Verify undo, redo, reopening, permissions, stale edits,
retries and isolation with the editor, installed client, HTTP and MCP.
Native Word and measured timing remain separate checks.

## Checked on b7d148399c1bbc55e06b7890249968365c675d9c

The two local references previously shared an internal bookmark.
The editor omitted named spans. A heading immediately after a picture
caption returned that caption's words. The focused run passed 100
tests across 12 files, with 416 assertions and 36 matching installed
client, HTTP and MCP results. Earlier figure movement already passed.
The real DOCX check inspects both native field codes and resolves each
bookmark back to the paragraph of the moved picture's caption.

The supported page reference is the ordinary bookmark page with an
optional hyperlink. Locked fields and imported alternate Word number
formats keep their supplied results. Custom Word switches, including
chapter-relative page formats, are outside this refresh guarantee.
This is local functional evidence. Native Word, timing and combined
registration and release checks remain open.
