# DO-67, DO-68 and DO-69 · Word files in and out

## DO-67 · DOCX exchange

Import, edit and export exist. The added case proves them over the installed
SDK, HTTP and MCP with a document that has two sections, a header, a merged
table, Roman step numbers, a web link, a reference field, tracked changes and
a part of an unknown vendor.

- After one word edit, every `word/` part except the main one comes back byte
  for byte. The relationships of the main part are the same, in any order.
- In the main part only the edited words differ. An edited part is written
  again as XML. An empty element that came as a pair of tags leaves as one tag,
  and the mark that keeps spaces stays only where words start or end with one.
  The fixture is written that way, as Word writes its files.
- Importing the export as a new file gives the same text.
- A retry of the edit changes nothing more. A viewer gets a clean copy with
  the sections and merged cells, without tracked words or names. An outsider
  gets nothing.

The service adds a property with its own file identity to the package. This is
how a returned file finds its original.

Reopening in Word stays open. Public files that other programs wrote were
opened and written back in the audit.
