# DO-71 · Rich text and HTML copies

Write RTF through exportAs('rtf') and HTML through exportAs('html') on
the document session. Both are copies for transfer. Neither format is
imported. Clipboard HTML keeps its own path.

Both start from the clean copy, so comments, removed tracked text and
sources never leave. Refuse documents whose Word settings enforce an
editing restriction, because the copies would drop it.

## Shared structure

Keep headings, named paragraph styles, alignment, indents, spacing,
font, size, bold, italic, underline, strikethrough, colour, highlight,
superscript, subscript and capitals. Keep numbered and bulleted lists
with level, number format and first number. Keep web, mail, telephone
and in-document links, tables with spans and nesting, page breaks,
footnotes and stored PNG, JPEG and GIF pictures.

Report each kind of loss once in notes. Name drawings, charts,
equations, embedded objects, unsupported picture types, headers and
footers in HTML, text columns and approximate page layout. Omit hidden
text and say so. Refuse output above 64,000,000 bytes.

## RTF

Write 7-bit RTF with font, colour, style and list tables. Encode every
character outside printable ASCII as a signed 16-bit Unicode escape.
Escape braces and backslashes, including inside field instructions.
Store GIF pictures as a reported loss, since RTF has no GIF form.

## HTML

Write one UTF-8 page that works offline. Package pictures inside it as
data addresses. Write nested ol and ul elements, not typed numbers.
Escape all text and attributes. Include no script, no event handler,
no remote font and no remote request. A content policy blocks loading
anything else. Only links that the document may open become anchors.

## Acceptance

Transfer styled lists and hyperlinks through both formats with loss
reporting. Check literal markup in text and link targets, wide
characters, nested and merged tables, numbered lists that start after
one, and equal bytes for repeated copies. Opening in Word or a browser,
service, agent and editor surfaces, and performance stay separate.
