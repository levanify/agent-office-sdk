# Version 1 Sheets audit

First read on 23 December 2026 at `ad7b0a40f`, and brought up to date the same day after the work below. It asks one question of each feature: does it already work without a test that says so, or is something missing? The answers come from reading the edits, the editor and the readers, and from running each acceptance scenario against the public workbook session. SH-24 and SH-25 belong to the personal-views branch and are left out.

## What the features share

- Every feature here is an edit. HTTP, MCP, the installed client and the editor all send the same command through one path, so roles, isolation between organisations, stale revisions, simultaneous edits, retries, undo and redo are decided once. One lifecycle can check them all, as long as each ID sends its own command and compares its own cells.
- SH-10 to SH-13 share the cell style. SH-29 and SH-30 share the table. SH-31, SH-42 and SH-43 share the calculator and have no command of their own: a client writes a formula with `setCells` and finds the function in the formula catalogue.
- No editor test touched these features through a claim. Several unlinked cases in `files-in-our-app.test.ts` do use them: duplicate rows, text splitting, shapes, a picture and a styled phrase.

## Per feature

| ID | Worked at the start | Missing at the start |
| --- | --- | --- |
| SH-08 | Relative formulas, dates past a month end, months, weekdays, quarters and numbered words, by command and by the corner handle | A series that goes up or left from one cell counts forwards. 5 dragged up gives 8, 7, 6, 5 and Excel gives 2, 3, 4, 5 |
| SH-09 | Search by value, shown text or formula, replacement with undo, the find panel | Only proof |
| SH-10 | Part of a text styled in a linked cell keeps the other run and the link | A part could begin or end inside an accented letter, a joined emoji or a flag |
| SH-11 | Borders, fills, wrapping, alignment | The look of a cell did not say its alignment when read |
| SH-12 | Currency, dates, colours for negatives, local month names, refusal of a broken code | Only proof |
| SH-13 | 0 to 180 degrees and stacked letters, on screen, on the printed page and in a fitted row | 181 to 254 degrees were accepted, and no Excel file can hold them. The look of a cell did not say its alignment when read |
| SH-14 | Floating pictures: add, replace, move, resize, delete, export | A picture inside a cell, which sorts with its row |
| SH-15 | Four shapes, text, attached connectors that follow a moved shape | Only proof |
| SH-26 | Preview, typed keys, first or last, undo | Keys that are formulas, and more than 10,000 rows |
| SH-27 | Quotes, longer delimiters, collision preview, literal fields | Only proof |
| SH-28 | `TRIM` as a formula | Cleaning cells in place |
| SH-29 | Headings, stripes, filter, totals, growth, refusal to overlap | Only proof |
| SH-30 | Column and row references through renames, insertions and deletions | A column of formulas made here is not carried on to a new row. Only one that came from Excel is |
| SH-31 | Empty cells, texts, truth values and hidden rows, as in Excel | Only proof |
| SH-42 | `PMT`, `PV`, `NPV`, `IRR`, `XIRR` with refusals to converge | Only proof |
| SH-43 | Compound units, complex numbers, incompatible units | Only proof |

## What was built

- SH-08: a series that goes up or left from one cell counts away from it.
- SH-10: a styled part holds whole characters. A part of one is refused.
- SH-11 and SH-13: reading a look says its alignment and angle in the words that set them. Angles that Excel cannot hold are refused.
- SH-14: `addPicture` with `inCell` puts a picture inside a cell. It sorts, copies, clears, prints, saves to XLSX and opens from the form that Excel writes. Formats that cannot hold it say so.
- SH-26: keys may be calculated or hold pictures, and lists may have 100,000 rows. Deleting many separate rows took time with the square of their number. It now takes one pass, for every edit that deletes rows or columns.
- SH-28: `clearCells` with `what: "spaces"`, and **Clean up spaces** in the Data menu.
- SH-30: a table column goes on with its formulas, however they came there.

The other eight needed no change to the product.

## Known limits

- SH-14: a formula that reads a picture inside a cell gives `#VALUE!`. Excel can show the picture there through `=B2` or a lookup. Whether `ISERROR` and similar functions agree with Excel on such a cell has not been compared.
- SH-26: a duplicate removes the whole row, so it is refused when that row holds cells outside the selection. Excel closes up only the selected columns.
- SH-28: non-breaking spaces stay, as with `TRIM`. Text copied from web pages often holds them.
- SH-30: a formula that names a column its table lacks is written and shows `#REF!`. Excel refuses it. A formula that names a missing table is refused.
- SH-43: `CONVERT(100,"C","F")` holds 211.99999999999997 and shows 212.
- A formula of an Excel add-in keeps its last result. When an input changes, also through `TODAY()`, the result is marked as out of date. A downloaded full copy then holds `#N/A` there and in the cells that depend on it, and leaves out formulas that could hide the error. The [plan](../implementation-plan.md) says why.
- That copy is more careful than the editor. A lookup whose table holds such a cell, or an `OFFSET` that could point at one, leaves as `#N/A` even where the editor knows its number. The list before the download names each of these cells.
- A formula of an add-in can be kept and moved with its sheet, but a range that holds one cannot be copied or filled.

## Comparisons written after the product

The evidence rule wants a test that failed by comparison before the product changed. For the rows below the first test either did not exist or stopped on a refusal. Each comparison here was written after the product, and it was then run on the files of the commit just before the change, where it failed. Its commit holds only the test, stands on that earlier commit and was merged later. The same case passes on the current code.

| Rows | Case | Ran on |
| --- | --- | --- |
| SH-12, `setStyle`, `copyCells` | `pasted-attributes.test.ts` | `ab396c627` |
| SH-15, `placeOnSheet` | `chart-leaves-drawings.test.ts` | `e54d4bcfb` |
| SH-27 | `split-access.test.ts` | `16df9f456` |
| SH-28 | `trimmed-in-place.test.ts` | `664033a9e` |
| SH-29 | `table-colour-rules.test.ts` | `3b660f3a4` |
| `setCells` | `checkbox-values.test.ts` | `d0118da95` |
| `deleteRows` | `repeated-rows.test.ts` | `1c1662f50` |
| `clearCells` | `spare-spaces.test.ts` | `664033a9e` |
| `addPicture` | `picture-in-cell.test.ts` | `db16bffeb` |
| `setGroup`, `setSize` | `kept-hiding.test.ts` | `9efdac53c` |
| `setHyperlink` | `link-taken-back.test.ts` | `91f000fca` |

SH-15 is the weakest of them. Tabs that a chart fills did not exist then, so a shape was refused there too, only with another reason. SH-28 was also seen to fail before the work, on the unknown option.

## Not listed for agents until the release

`packages/server/src/contract/announced.json` decides which edits a server mentions. An edit that no release has announced is carried out, but agents do not find it. On 23 December that held for 42 edits: 13 of Sheets, 11 of Documents and 18 of Decks. They include `addPicture`, `addShape`, `setTextStyle` and `splitText`, which SH-10, SH-14, SH-15 and SH-27 need.

A name is announced by the second of two releases with different days. `finished-edits.test.ts` therefore asks which edits the next release would still leave out. An edit may stay out only when `held-back.data.ts` names it and says why.

## Outside this audit

No native Excel, performance or long-run checks were made, so every claim stays partial. The private workbooks in `test-files/` were only counted, and nothing from them is kept here.
