# ooxml

Office files as packages of XML parts.

- `xml/` reads and writes elements. Nothing in the product writes XML as text
- `package/` opens and saves the zip with its parts, relations and content types
- `check/` says whether a package is sound, also compared with the file it came from

It knows nothing about spreadsheets, decks or documents.
