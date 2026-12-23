# Audit of seven document features before version 1

State of commit `ad7b0a40f`, read on 23 December 2026. None of the seven had a
row in `claims.json`. Tests ran before any product change.

| Feature | Works today | Missing | Proof found |
| --- | --- | --- | --- |
| DO-67 DOCX exchange | Import, edit and export keep parts that the reader does not know. Comments, sources, macros and signatures are reported. | A recorded case that takes sections, tables, fields, numbering, tracked changes and relationships through one edit over the clients. Reopening in Word itself. | `documents/files.test.ts`, `server/documents.test.ts`, the public file run below |
| DO-72 Page printing | A PDF or picture of the whole document or of one place, with embedded stand-in fonts and the page breaks of the editor. | Choosing several pages or a range, in order. | `documents/pages.test.ts`, `pictures.test.ts` |
| DO-73 PDF creation | Selectable words, subset fonts, web links on linked words, a flat list of pages, notes about fonts and pictures. | Links inside the document, `HYPERLINK` fields, headings in the contents. | `pictures.test.ts` |
| DO-57 Coauthoring | Two people edit at once. Changes to different places merge, conflicts ask again, undo keeps the work of others. The editor shows carets and names. | The server never moves a stored caret when text before it changes. An agent has no document selection. | `two-people.test.ts`, `live.test.ts`, `undo-keeps-others-work.test.ts` |
| DO-66 Signature workflow | A signed upload comes back byte for byte. The first change needs a person, ends the signature and is written in the history. Copies and viewers never get one. | Whether the signature is valid is never checked or shown. No signing. | `signed-files.test.ts` |
| DO-68 DOC reader | Nothing. An old file is refused with advice to save a current one. | All of it. | `files.test.ts` F04 |
| DO-69 DOC writer | Nothing. | All of it. | None |

## Runs

- Engine, layout and PDF suites: 57 passed. The eight failures of that run
  were four server suites started without their database.
- The same four server suites with a database: 43 passed, none failed.
- Public DOCX files of Apache POI and the Open XML SDK, kept outside this
  repository: 695 of 718 opened, 2,524 writes, none lost anything. The 23
  others were refused as damaged, locked, nested too deeply or not a document.

## Needs somebody else

- Reopening in Word, comparing its page breaks and printing on paper.
- A signing provider with its account and certificate. DO-66 can check
  signatures and show their state without one, but cannot make them.

## Parts to share

The compound file reader and writer of the old Excel format live in `sheet`,
and engines never import each other. Old Word files need several streams, so
the container belongs in `ooxml`.
