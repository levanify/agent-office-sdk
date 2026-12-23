# What the first version includes

**Decided on 23 December 2026: version 1 is Sheets, Documents and Decks.** Boards, Contact tables and PDF editing come along as previews. Exporting a sheet, document or deck to PDF is part of version 1 and is not a preview. [release-1.md](release-1.md) says what the first beta has, and [status.md](status.md) says how far each part is proven.

This page is the plan behind it. It was proposed on 18 December 2026, after studying the open source code of Univer and BetterOffice and Univer's public feature lists. The tables were brought up to date on 23 December 2026. "Edit" means that the edit is built and tested here, and not that Office has confirmed it. Sites come later.

## The rule

Every feature in an Office file gets one of three treatments:

| Level | Meaning |
| --- | --- |
| **Edit** | People and agents can create and change it |
| **Show** | It displays and is saved unchanged, but cannot be edited here |
| **Keep** | It may not display, but it stays in the file and still works in Office |

Nothing is ever dropped without saying so. If a formula cannot be calculated, we keep Excel's saved value and mark the cell. Formulas that use it calculate from that value and carry the same mark. If an input changes, the mark becomes "out of date", and from then on nothing is calculated with it.

A feature earns **Edit** if a finance team needs it to finish a model, deck or report, or if an agent needs it to produce finished work.

## Spreadsheets

| Level | Features |
| --- | --- |
| **Edit** | Cells, formulas, number formats, fonts, fills, borders, merged cells |
| | Rows, columns and cells: insert, delete, resize, hide, group, fill, paste special |
| | Sheets, named ranges, tables, freeze panes |
| | Sort, filter, find and replace, dropdown lists and other limits on input, basic conditional formatting |
| | Charts, comments and old notes, web links, page setup for printing, sheet protection, goal seek |
| | Links to other workbooks: keep, point elsewhere, or turn into values |
| | Shapes, text boxes and pictures: added, moved, resized and deleted |
| | Pivot tables with slicers, sparklines, saved scenarios |
| **Calculate** | 483 functions. The 235 that we promised first are listed in [formula-coverage.md](formula-coverage.md), starting with the 35 the test files use |
| | Array formulas such as `FILTER` and `XLOOKUP` |
| | Circular references, when the file turns them on |
| | **Sensitivity tables**, which Excel calls data tables |
| **Show** | Saved results of data add-ins such as FactSet, and values from other workbooks |
| **Keep** | Macros, which never run, and form controls |

**What your models changed.** The twelve unique test models are described in [research/test-files.md](research/test-files.md).

- **Functions:** they use 35 built-in ones, 29 in cells and six more in conditional formats and named ranges. In a throwaway test, all but 754 of about a million results are identical to Excel's, and those agree to at least 10 digits ([details](research/calculation-test.md)).
- **Speed:** the largest model has 134,381 formulas, so speed is a requirement from the start.
- **Errors:** some models hold about 19,000 `#REF!` results. We show the same errors Excel does.
- **Data add-ins:** about 1,830 formulas call paid data services. We keep their saved results, calculate from them, and mark both.
- **Sensitivity tables:** none of these models has one. They stay in the first version, because valuation models use them and neither reference product appears to calculate them. They come last among the spreadsheet features, once we have a file to test against.

## Decks

| Level | Features |
| --- | --- |
| **Edit** | Slides: add from the deck's own layouts, duplicate, delete, reorder, hide |
| | Text, bullets, text boxes, common shapes, lines, pictures, tables |
| | Align, distribute, group, find and replace |
| | Speaker notes, slide numbers, footers, comments |
| | Numbers, tables and charts linked to a spreadsheet |
| **Charts** | Column, bar, line, pie and scatter |
| | Bridge, football field, combo, stacked with totals, line with growth arrow |
| | Themes and master text, sections, slide size, backgrounds, diagrams |
| | Transitions, builds, motion paths, audio and video |
| **Show** | Shadows. SmartArt, from the drawing PowerPoint stores beside it |
| **Keep** | Macros and controls, which never run. Pictures in old Windows formats show a placeholder |

Agents use the deck's own layouts and theme colours, so a new slide matches the template.

## Documents

Kept basic on purpose. BetterOffice needs about 390,000 lines for documents, against about 143,000 for spreadsheets and 79,000 for decks, including some tests.

| Level | Features |
| --- | --- |
| **Edit** | Text, headings and named styles, lists, links, tables, pictures |
| | Page breaks, headers, footers, page numbers, footnotes, captions, cross-references, table of contents |
| | Comments |
| | Numbers, tables and charts linked to a spreadsheet |
| | Existing tracked changes: accept or reject. New ones for simple text changes |
| | Columns, text wrapped around pictures, equations, drawings, form choices, sources, endnotes, subject index |
| | Plain text boxes that a file brings. Mail merge for up to 500 recipients |
| **Show** | Other text boxes that a file brings |
| **Keep** | Macros, which never run |

Two limits to accept:

- **Page breaks may differ from Word.** In its own tests, BetterOffice matches Word's page count on 1,537 of 1,776 documents, about 87%.
- **Only simple text changes can be written as tracked changes.** Suggestions that touch several paragraphs or fields are reviewed in our own drafts instead.

## All three

Organisations with their own people and files. Live editing together, locks, history, restore, drafts, search, permissions, tracing, and PDF export. Folders and subfolders, which people and agents can make and rearrange. The front-end SDK shows any of the three beside a chat, with full manual editing and a panel of files. All of it is available to agents through one MCP server, and to applications through the same API. [Three things](implementation-plan.md#what-only-the-live-connection-has) need the live connection, because they mean nothing without it. And a few decisions stay with a person.

**Not in the first version:** sharing between organisations. [It is planned](implementation-plan.md#later-sharing-between-organisations), and needs both sides to agree. Until then, someone from another organisation can only be invited as a full member.

## Preview

Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet. [release-1.md](release-1.md#preview) lists the known limits of each.

| Preview | Package |
| --- | --- |
| Boards | `@office/board` |
| Contact tables | `@office/table` |
| PDF editing | `@office/pdf` |

One typed list says which kinds are previews: `previewKinds` in `packages/core/src/define/preview.ts`. The workspace, the server, the descriptions of the packages and the tests read it. To take a kind out of preview, take it off that list.

## How the engine is built

Each file type follows the same path, which BetterOffice also uses:

```
Office file  <->  model  ->  layout  ->  drawing instructions  ->  screen, picture or PDF
                    ^
                 changes
```

- **One set of drawing instructions.** The browser, the PDF and the picture an agent checks are all drawn from it, so the agent sees what the person sees.
- **Shared parts are written once.** Reading Office files, measuring text, shapes, colours and charts serve all three types.
- **Changes are the only way to edit.** Every change can be undone, and it either applies completely or is refused.
- **Cells are found by permanent ID.** BetterOffice stores them by address, which is why it blocks row inserts while people co-edit.
- **Free fonts stand in for Office fonts.** Carlito and Caladea are made to match the widths of Calibri and Cambria, so lines break in the same places.

We write it in TypeScript (decided 18 December 2026), so one language runs in the browser and on the server. In a test, the largest model recalculated in 0.03 to 0.05 seconds, so speed is not a reason to change language.

## Test files

The first 14 Excel files are in `test-files/`. Still needed are a model with a sensitivity table, some decks and some reports. The files stay out of version control and are never published or shipped. Only counts appear in our documents.

The most useful are files that are awkward in real life:

- **Models** with sensitivity tables, circular references, scenario switches and several linked sheets
- **Decks** on a company template, with native charts and tables
- **Reports** with numbered headings, tables, footnotes and tracked changes

Each file also needs a PDF saved from Office, which is how we check that ours looks right. Word, Excel and PowerPoint are installed on this Mac, so these can be made here.

Only share files that Claude is allowed to read. Work files need permission first.
