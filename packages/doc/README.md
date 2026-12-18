# doc

Documents.

- `model/` is a list of blocks that keep their XML, with typed readers on top
- `edits/`, `file/`, `layout/`, `read/`, `editor/` as in every type

## Pages

Pages are laid out with our own fonts, and an edit lays out only what changed. Every result equals a full new layout.

- `documentPages(doc, fonts, before?, typing?)` lays out everything. Give the pages that you had as `before`, and it keeps their work
- `layOutInSteps(doc, fonts, before?, typing?)` does it piece by piece. `go(enough)` makes one page, asks `enough()`, and stops when that says true. It returns `done`. Until then the pages that were not reached are the earlier ones, and `isCurrent(index)` says which are up to date. A page that shows the number of pages is up to date only at the end. If the document changes, start again with these pages as `before`
- `typing` is a paragraph with letters that are not saved yet: `{ block, from, to, text, style? }`, counted in the saved text. All places then count in the text as drawn

What pages answer. Pages count from 0, places are `{ block, offset, endOfLine? }`, and lengths are points from the top left corner of the page.

| Ask | Answer |
| --- | --- |
| `sizeOf(index)` | Width and height, without drawing the page |
| `page(index)` | The drawing. The same object as before when nothing on it changed |
| `pageOf(block)`, `numberOf(block)` | The first page of a block, and the number printed on it |
| `placeAt(index, x, y)` | The nearest place in the text |
| `caretAt(place, index?)` | Where the caret stands. A header answers for the page you ask for |
| `lineOf(place, index?)` | The line: part of the page, block, `from`, `to` and frame |
| `linesOn(index)` | All lines, without repeated heading rows |
| `upright(place, x, by, { page, screen }?)` | The place one line up (-1) or down (1) at the same `x`, or `screen` points away, through cells, columns and pages |
| `framesOf(from, to, { from, to }?)` | The frames of chosen text, on all pages or on those |
| `drawingsOn(index)` | Pictures, charts and shapes: address, frame, floating or in the text |
| `cellsOn(index)` | Cells, also of tables in tables: rows and columns count from 0. A cell over several rows has a frame in each |

`parts(index)` is the inside of a page and may change: `body` (with `flow`, the column that it is in), `notes`, `header`, `footer` and `rules`.
