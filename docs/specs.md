# Specs: every function, written before its code

Written on 18 December 2026, before the building began, and kept up to date with it. [status.md](status.md) says what exists and how far it is proven.

Three lists describe everything the SDK does. Together they are the spec.

| List | Covers | Where |
| --- | --- | --- |
| **Actions** | The things an agent or application can ask for | [implementation-plan.md](implementation-plan.md#10-one-list-of-actions-mcp-server-and-api) |
| **Edits** | Every way to change a file | This page |
| **Functions** | Every Excel function we calculate | [formula-coverage.md](formula-coverage.md) |

[capabilities.md](capabilities.md) adds the awkward cases that each one must survive.

## From spec to code

| Step | What is written | The build refuses if |
| --- | --- | --- |
| 1. **Spec** | The name, inputs, result and every reason to refuse | The code has an edit, action or function that is not on these lists |
| 2. **Cases** | Examples with a starting file, the edit and the expected result. At least one for each refusal and each awkward case | A listed refusal or awkward case has no example |
| 3. **Answers** | Excel, PowerPoint or Word does the same thing, and we save its answer | An answer was typed by hand where Office should have given it |
| 4. **Proof that the cases work** | The new cases run against the code as it is on the main branch | A new case already passes there, and is not marked as describing something that worked before |
| 5. **Code** | The smallest code that passes | Any case fails, old or new |
| 6. **Break it** | For calculation, charts, merging and access, a script damages the finished code in small ways | No test notices the damage |

Step 4 is what makes this test-driven in practice. A case that passes before the code exists tests nothing new. **It must also fail for the right reason.** The runner that we protect finds each edit by name and reports one of four things: the edit is not there yet, a different result, a different refusal, or "could not run". A missing file, a broken helper or a crash is "could not run", and that counts as no proof. So a case names its edit as plain text. If it imported the edit, it could not even start while the edit does not exist. It compares the branch with the main branch, so the order of commits does not matter.

**Every line has a status:** planned, or done. All start as planned. The unit that builds a line marks it done, and from then on the build refuses to lose it. So the first unit can pass although nothing is built yet, and nobody can quietly drop a finished line. **A line that stays planned is caught too:** the script for [releases](build-units.md#what-is-complete-at-each-release) refuses to ship while one that belongs to that release is left. Unit 5.1 runs it first, as a rehearsal.

**The lists move next to the code.** Once unit 0.1 exists, each line lives in a small file beside its edit, and this page is generated from them. Two agents adding two edits then never change the same file.

**A change to behaviour starts at step 1 too.** A bug report becomes a new case that fails, and then a fix. [factory.md](factory.md) describes that loop.

### What cases look like

The cases sit next to the code they describe:

```ts
// sheet/src/edits/rows/insert-rows.cases.ts
export const cases = casesFor('insertRows', [
  {
    covers: 'S02 inside a range used by a formula',
    given: { B2: 10, B3: 20, B4: '=SUM(B2:B3)' },
    edit: { before: 'Sheet1!3', values: [[null, 5]] },
    judge: 'excel',
  },
  {
    covers: 'S02 at the top of a range',
    given: { B2: 10, B3: 20, B4: '=SUM(B2:B3)' },
    edit: { before: 'Sheet1!2', values: [[null, 5]] },
    judge: 'excel',
  },
  {
    covers: 'S05 content that may hold positions',
    given: file('with-slicer.xlsx'),
    edit: { before: 'Sheet1!3', values: [[null, 5]] },
    expect: refused('unsupported', { names: 'slicer' }),
  },
])
```

The first two have no expected answer in the file. Excel provides it, and it is saved separately. In the first, the sum grows to include the new row and becomes 35. In the second it does not, and stays at 30. People and agents often guess the second one wrong, which is why Excel decides.

## How to read the lists

- Every edit can be refused as `changed_since`, `locked`, `deleted`, `not_allowed` or `invalid`. The lists show only the reasons that are special to that edit.
- On a protected sheet, an edit is refused as `not_allowed` if it touches locked cells, unless the sheet's own settings allow it. Excel stores a separate permission for formatting, inserting, deleting, sorting, filtering and more, and we follow each one. Changes that follow from an edit on another sheet are never refused for this.
- An edit that inserts, deletes or moves rows, columns or cells, and one that renames or deletes a sheet, is also refused as `unsupported` when the workbook holds [content that may hold positions](implementation-plan.md#3-office-files).
- A colour is one of the theme's, such as `accent1` with a lighter tint, or a fixed one. Agents are told to use the theme's, so a deck stays on its template.
- The edits for comments need the commenter role. All others need the editor role. The workspace edits need the editor role in that workspace.
- Every edit also gets the 11 automatic tests in [capabilities.md](capabilities.md#tests-every-edit-gets-automatically).
- "Proves" names the capabilities that its cases must cover.
- Every edit needs a control in one of the editors, in the unit that builds that editor. A few exist only inside the server and say so.
- These refusals are my first draft. When step 3 shows that Office behaves differently, we follow Office, or write down why we do not. Reviewers have already corrected several.

### Rules for every input

| Question | Answer |
| --- | --- |
| What happens to settings I leave out? | They stay as they are. `null` removes one |
| Which units? | Points for sizes and positions, degrees for angles. On a sheet, a chart or picture is placed by cells |
| How do I write a cell? | A number, text, or `true` and `false`. Text that starts with `=` is a formula. Anything else says what it is, in a field called `kind`: `{ "kind": "text", "text": "=A1" }` is the text itself, `{ "kind": "date", "date": "2026-12-31" }` is a date, `{ "kind": "dateTime", "dateTime": "2026-12-31T14:30" }` is a date with a time, in the time zone of the file, `{ "kind": "time", "time": "14:30" }` is a time alone, and `{ "kind": "skip" }` leaves the cell alone. `null` clears it |
| How do I refer to something this batch makes? | By the name given with `as`. See [editing](implementation-plan.md#editing) |

### What may be written where

Eleven edits put content into cells: `setCells`, `fillCells`, `copyCells`, `moveCells`, `clearCells`, `replaceText`, `setReferences`, `sort`, `goalSeek`, and `insertRows` or `insertColumns` when they bring content. Pasting by hand uses the same ones. So the rules stand here once, and one function checks them for all of them. It looks at **every cell that an edit really rewrites,** also when the edit is about something else. `setTable` turns the first row into headings, so a formula in it would become text. Excel does that without asking. Ours needs a yes for it:

| The cell | What happens |
| --- | --- |
| Holds the formula of a [spilled result](https://support.microsoft.com/en-us/excel/dynamic-array-formulas-and-spilled-array-behavior) | The new content replaces it, and everything it spilled disappears |
| Shows part of a spilled result | Typing there, pasting over it and clearing it may each differ, and Excel decides. Our starting point for typing: the new content stays, and the formula's own cell shows `#SPILL!`. Unit 1.4 records all four in Excel: typing, pasting, clearing and replacing |
| Is empty, and a result grows into it later | Nothing now. If the cell is filled by then, the formula shows `#SPILL!` |
| Belongs to an old array formula | Refused, unless the edit covers all of it |
| Is a result of a sensitivity table | Refused, unless the edit covers the whole table |
| Is covered by a merged cell | Refused, with the address of the cell that shows |
| Is inside a pivot table | Refused |
| Is a heading of a table | It becomes text, two equal headings get a number, and formulas that use the name follow |
| Holds a linked number, or a source | Refused, unless the same call names where the new number comes from, with a `citeSource` or `linkTo` behind the edit, or the edit says that the link may go with `linksMayGo`. One rule for every edit that writes, also in decks and documents |
| Is locked on a protected sheet | Refused as `not_allowed` |
| Would get a formula that we cannot calculate: a function, a name or a table that nobody knows, another workbook, or an answer that only Excel has | Refused, also when it is copied or filled. The message says which one. What the same request makes later, such as the name, counts as there. A file that arrives with such a formula keeps it |
| Would get the result of another cell as a plain value, such as a copied sensitivity table or a part of a spilled result | Refused when that result is missing. When it is out of date or may be old, refused until a person has confirmed it with `oldIsFine` |

Excel makes each of them in step 3, and it decides where this table is wrong. Typing into a spilled result is tested in real Excel before anything is built on it: unit 1.4 writes the refusals, and 1.11 the cases with results that spill.

## Edits for every type

| Edit | Input | Also refused when | Proves |
| --- | --- | --- | --- |
| `rename` | New title | The title is empty | T12 |
| `replaceWith` | A saved snapshot. Inside the server only, for `restore` | The snapshot is of another type | E07 |
| `addComment` | Place, text, people to notify. In a spreadsheet this is Excel's newer kind, with replies | A person named has no access | T12 |
| `replyToComment` | Comment, text | The discussion is resolved, or it is one of Excel's old notes, which hold no replies | T12 |
| `editComment` | Comment, text | It is someone else's comment | T12 |
| `resolveComment` | Comment, resolved or open | | T12 |
| `deleteComment` | Comment | It is someone else's, and the person is not an owner | T12 |
| `linkTo` | Place, source cells, format | The source is missing. It is out of date or may be old and that is not confirmed. It is a draft, or cannot be opened. If some readers cannot open the source, an agent waits for a person | L01, L02, P10 |
| `updateLinks` | Links, or all. The reply has the old and the new value of each number that changed, and only of those | The person cannot open a source they named. With "all", those are skipped and listed. If some readers cannot open the source, an agent waits for a person, as for `linkTo` | L03, L04, L10 |
| `removeLink` | Link. The number stays as plain text | The number is missing: somebody types a real one, or removes the text as well. It is out of date or may be old, and a person has not confirmed it. An agent waits for one. The trace then says that it was [typed from an unconfirmed result](implementation-plan.md#where-a-state-must-not-get-lost) | L01, F11 |
| `citeSource` | Place, then a file and page, a web address, or a note saying why. Quote: for a web address, its words, because we never open it | The page does not exist, or the person cannot open the file | L05, L06, L09 |
| `removeSource` | Place | | L05 |

## Edits shared by two or more types

Written once, in `draw`, and used wherever they apply.

| Edit | Input | Also refused when | Proves |
| --- | --- | --- | --- |
| `setText` | Place, part of the text, new text | It would remove a linked number or a source, and neither says so nor names the new one in the same call | D07, W01 |
| `setTextStyle` | Place, part of the text, font, size, colour, bold, raised and so on. Also for part of the text in a cell, such as a footnote mark | | D07, W01 |
| `setParagraphStyle` | Paragraphs, alignment, spacing, bullets, level, named style. In documents also: keep with the next one, keep its lines together, start on a new page | The named style does not exist | D07, W02, W04 |
| `replaceText` | Text to find, replacement, where, match case | It would change a formula, unless asked to, or a linked number, unless it says so or names the new source in the same call. In cells, as in [the table above](#what-may-be-written-where) | S01, D07, W01 |
| `setHyperlink` | Place, address or place in the file. Works on cells too | The address could run code | S28, D07, W01 |
| `addPicture` | Position, picture, description for screen readers | The file is not a picture, or is too large | D10 |
| `replacePicture` | Picture, new picture | The file is not a picture, or is too large | D10 |
| `cropPicture` | Picture, edges | Nothing would be left | D10 |
| `addTable` | Position, rows, columns, content | It has no cells | D09, W03 |
| `setTableCells` | Table, cells, content, style | | D09, W03 |
| `insertTableRows` | Table, before which row, content. A merged cell that it crosses grows | | D09, W03 |
| `deleteTableRows` | Table, rows | It would remove every row | D09, W03 |
| `insertTableColumns` | Table, before which column, content. A merged cell that it crosses grows | More columns than Office allows | D09, W03 |
| `deleteTableColumns` | Table, columns | It would remove every column | D09, W03 |
| `mergeTableCells` | Table, cells, merge or split | The cells are not a rectangle | D09, W03 |
| `setTableLayout` | Table, column widths, row heights, heading rows that repeat, style | The table would be wider than the page or slide, unless asked to | D09, W03 |

## Chart edits

The same in all three types. Each changes the chart model, never the file's XML.

| Edit | Input | Also refused when | Proves |
| --- | --- | --- | --- |
| `addChart` | Position, kind or finance chart, source. For a scatter chart, one range for x and one for y, for each series | The source has no numbers, or x and y have different lengths. A number in it is out of date or may be old, and a person has not confirmed it. A missing one leaves a gap in the chart, and never a zero. The chart says that something is missing | H01, H02, H15 |
| `setChartData` | Chart, new source or numbers, series in rows or in columns | As for `addChart` when the source has an old or missing number. The shape of the data does not suit the kind, or unknown content such as error bars reads the old data | H03, H09, H13 |
| `addSeries` | Chart, name, source, kind, axis. A straight line at one value or at the average is a kind | As for `addChart` when the source has an old or missing number. The kinds cannot share a chart, such as pie and line | H04 |
| `removeSeries` | Chart, series | It is the last one. Delete the chart instead | H04 |
| `moveSeries` | Chart, series, new position | Unknown content reads data by its position | H04, H13 |
| `setSeries` | Series, name, kind, first or second axis, colour, points, labels from cells. Moving the first series to a second axis creates that axis, and moving the last one away removes it. **A new kind:** to scatter, the edit gives x and y for each series. From scatter, the labels are the x values if all series share them, and otherwise the edit gives some. To pie, all series change together, and the pie shows the first, as in Office. The others are kept with their numbers, colours and source, and come back when the kind changes again | Nothing would be left on the first axis. Office cannot put the kinds in one chart, which a table made in Office says. Trend lines, error bars or marks have no place in the new kind, unless the edit says that they may go | H05, H06, H08 |
| `setAxis` | Chart, axis, scale, range, format, title, shown or hidden, units such as millions, where it crosses the other, labels on one or two levels such as quarters under years. On a log scale, the reply lists points at or below zero, which Office leaves out | The smallest value is not below the largest. On a log scale, a limit is zero or less, or the base is not between 2 and 1,000. Where Office moves a limit instead, we do the same | H06 |
| `setFinanceParts` | Finance chart, which bars are totals, low, high and middle markers, start and end of the growth arrow | The chart is not of that kind | H02 |
| `setChartText` | Chart, title, labels, legend, table of its data below | | H07 |
| `setChartStyle` | Chart, colours, gaps, overlap, gridlines | | H07 |
| `copyChart` | Chart, where to | The target cannot hold charts | H10 |

Charts are moved, resized and deleted with `setPosition` and `deleteShapes`, like any other shape. Edits that move cells shift every chart that reads them, and are refused if a chart holds [a reference we cannot update](implementation-plan.md#why-charts-break-and-how-we-prevent-it).

## Spreadsheet edits

| Edit | Input | Also refused when | Proves |
| --- | --- | --- | --- |
| `setCells` | Top left cell, values and formulas | [The table above](#what-may-be-written-where) says so | S01, N12, N14 |
| `setNote` | Cell, text, or none. Excel's old kind of comment, without replies | | S26 |
| `clearCells` | Range, what to clear | As for `setCells` | S01 |
| `copyCells` | Range, where to. Everything, values, formulas or formats. Optional: rows and columns swapped, skip blanks, only visible cells, or add, subtract, multiply or divide what is there. Formulas shift as in Excel. Values copied onto themselves freeze formulas, and the old formula stays in the history and the trace | As for `setCells`. A frozen result is missing, or it is out of date or may be old and a person has not confirmed it | S19, S23 |
| `setReferences` | Range, then fixed, moving, or fixed for the row or the column only | As for `setCells` | S24 |
| `fillCells` | Range, direction, copy or continue a series | As for `setCells` | S19 |
| `setStyle` | Range, font, fill, borders, number format, alignment | The number format is not valid | S06, S07 |
| `moveCells` | Range, where to | It would split a merged cell, a table, an array formula or a sensitivity table | S04, L02 |
| `mergeCells` | Range, merge or split. What stays is what Excel keeps | Any content would be lost or would move, and the person has not confirmed. That includes a single value outside the first cell. It overlaps a table, a pivot table, an array formula, a spilled result or a sensitivity table | S29 |
| `insertRows` | Before which row, content. Formulas in it are read as the author saw the sheet | Content would fall off the sheet, or it would split an array formula or a sensitivity table | S02, S04, S05 |
| `deleteRows` | Rows. The undo brings back the formulas, names, charts, rules and tables that it changed | A row does not exist or is named twice. It would remove a table's heading, part of an array formula or a sensitivity table, or every row of the sheet. To empty a sheet, clear it | S03, S04, S05 |
| `insertColumns` | Before which column, content | As for rows | S02, S04, S05 |
| `deleteColumns` | Columns | As for rows | S03, S04, S05 |
| `insertCells` | Range, move the others down or right | Content would fall off the sheet. It would split a table, a merged cell, an array formula or a sensitivity table | S20 |
| `deleteCells` | Range, move the others up or left | As for `insertCells` | S20 |
| `setSize` | Rows or columns, size or fit to content | | S08 |
| `setHidden` | Rows or columns, hidden or shown. All of them may be hidden, as in Excel. The editor then shows how to bring them back | | S08 |
| `setGroup` | Rows or columns, level, open or closed | More than seven levels, which is all the file format can hold | S08 |
| `addSheet` | Name, position | The name is used, too long, or has characters Excel forbids | S09 |
| `renameSheet` | Sheet, name | As for `addSheet`, or a pivot table reads that sheet | S09, S27 |
| `moveSheet` | Sheet, position | | S09 |
| `copySheet` | Sheet, name, position | As for `addSheet` | S09 |
| `deleteSheet` | Sheet. The undo brings back every formula, name, chart and rule that used it | It is the last visible sheet, or a pivot table reads it | S09, S27 |
| `setSheetView` | Sheet, frozen panes, zoom, gridlines, tab colour, hidden | It would hide the last visible sheet | S09, S17 |
| `setName` | Name, what it refers to, sheet or whole file | The name looks like a cell address, is `R` or `C`, or has characters Excel forbids | S10 |
| `deleteName` | Name | | S10 |
| `setTable` | Range, name, headings, total row, style. Two equal headings get a number, and a formula in a heading becomes text, as in Excel | A heading is a formula, unless the edit says that it may become text. It overlaps another table, a merged cell, an array formula, a spilled result or a sensitivity table | S11 |
| `removeTable` | Table. The cells stay | | S11 |
| `sort` | Range, columns, order. Records where each row went. A mark on one point of a chart goes with its row | Merged cells of different sizes. Part of an array formula, of a sensitivity table or of a pivot table, in the rows that move or where they go. A chart or other content with positions that we cannot update | S12, L02, H16 |
| `setFilter` | Range or table, conditions, or none. Each table has its own filter, and the rest of the sheet has one | The sheet's own filter is somewhere else, unless told to replace it | S13 |
| `setConditionalFormats` | Range, rules in order | A rule uses something we cannot calculate | S14 |
| `setInputRule` | Range, then a list to choose from (typed, cells, a name or a formula), or a limit on numbers, dates, times or length, or a formula that must be true. Help text, and whether a wrong input is stopped, warned about or only mentioned | The cells with the choices are not a single row or column. A formula uses something we cannot calculate | S25 |
| `setSensitivityTable` | Which table, or none to make a new one. Then range, row input, column input, or remove. The table is named by any cell in it, a result or a cell of its edges, so a new range is never mistaken for a second table. It has no ID, because Excel gives it none. A cell on the edge of two tables is refused, with a result of each. Result cells that no longer belong to it become empty, or keep their last numbers if asked to | An input is on another sheet, which Excel does not allow. The new range would cover filled cells, unless confirmed. A number that is to be kept is missing, or it is out of date or may be old and a person has not confirmed it | S15 |
| `setPageSetup` | Sheet, print area, size, scale, breaks, repeated rows, and text at the top and bottom of each page, such as "Confidential", the page number or the date | | S16 |
| `setCalculation` | Circular formulas on or off, limits, time zone for dates, and Excel's own setting for when it calculates. Here we always calculate, and keep that setting for Excel | | N10, N16 |
| `recalculate` | For this moment, which moves `TODAY` and `NOW`, with new random numbers, or both. Its own step in the history. Excel draws new random numbers at [every calculation](https://support.microsoft.com/en-us/excel/functions/rand-function). Here they would then move under everyone's hands, so they move only when asked. When we compare with Excel, they move as they do there | | N25 |
| `confirmResults` | Cells, or all. Results that only Excel can work out, and that are out of date or may be old, count as saved numbers from then on. The trace keeps who said it and the day. With `values`, a person or an agent gives the new values of data provider formulas, and the formulas stay | Nobody said that they still hold. No such number is old. The result is missing, or it only rests on an old one | F11 |
| `protectSheet` | Sheet, which cells stay editable, what else stays allowed, such as formatting or sorting, password, on or off | The password is wrong | S18 |
| `goalSeek` | Result cell, wanted value, input cell, how close is enough, limits. Starts from the present input, and records the number it found | A cell that it needs is out of date, may be old or is missing. The search did not get there. The message says how close it came, and that this does not prove there is no answer | S21 |
| `setOutsideLinks` | Another workbook: keep its values, point to a file here, or turn the formulas that use it into values. Undo brings the formulas back | The person cannot open that file. A result that would become a value is missing, or it is out of date or may be old and a person has not confirmed it | S22 |
| `placeOnSheet` | Chart, picture or shape, cells it covers, moves and sizes with cells or not | | S17, S28 |

## Deck edits

| Edit | Input | Also refused when | Proves |
| --- | --- | --- | --- |
| `addSlide` | Layout, where, content for its boxes | The layout is not in this deck | D06 |
| `duplicateSlide` | Slide, where. For a slide of another deck, that deck and its revision. It then takes the layout with the same name here, and if there is none, its own layout and theme come along. What may come with it follows the [rules for copying](implementation-plan.md#copying) | | D06, H10 |
| `moveSlides` | Slides, where | | D06 |
| `setSlide` | Slide, layout, hidden, section | The layout is not in this deck | D06 |
| `deleteSlides` | Slides. A deck may have none, as in PowerPoint | | D06, D11 |
| `addShape` | Kind, position, text, style | | D04, D08 |
| `setPosition` | Shapes, place, size, rotation, flip | The size would be negative | D08 |
| `setShapeStyle` | Shapes, fill, line, shadow, text fitting | | D08, D02 |
| `arrangeShapes` | Shapes, align, distribute, bring forward | | D08 |
| `groupShapes` | Shapes, group or ungroup | Only one shape, shapes on different slides, or a box that belongs to the layout | D08 |
| `copyShapes` | Shapes, where to: a slide, also of another deck. Position | The target cannot hold one of them | D08, L07 |
| `deleteShapes` | Shapes | | D08, D11 |
| `setNotes` | Slide, text. `replaceText` does not search the notes. It says so, and names the slides whose notes still hold the words | | D11 |
| `setFooter` | Slides, number, date, text | Neither the layout nor the master has a place for it | D07 |
| `setBackground` | Slides, colour or picture, or the layout's own | The file is not a picture | D03 |

`addShape`, `setShapeStyle` and `copyShapes` work on slides only. `setPosition` works in documents too. On a sheet, the shapes, text boxes, pictures and charts of a file are shown, `placeOnSheet` moves, resizes and renames them, and `deleteShapes` deletes them. New shapes are not drawn on a sheet, and the text and look of a shape stay as they are in the file. `copyShapes` and `copyChart` into another file carry [only what the person may see](implementation-plan.md#copying).

## Document edits

| Edit | Input | Also refused when | Proves |
| --- | --- | --- | --- |
| `insertBlocks` | Before which block, paragraphs, tables, pictures or charts | | W01 |
| `splitParagraph` | Place in the text | | W01 |
| `joinParagraphs` | Two neighbouring paragraphs | A table is between them | W01 |
| `moveBlocks` | Blocks, where to | It would split a table | W01 |
| `deleteBlocks` | Blocks | | W01 |
| `setList` | Paragraphs, numbering, level, restart | | W02 |
| `setNamedStyle` | Style, font, spacing, numbering, page rules such as keep with the next one, what it is based on | It would be based on itself, directly or through others | W01, W02 |
| `insertBreak` | Place, page or section | Inside a table | W04 |
| `setSection` | Section, page size, margins, direction, optional mirror for all sections | A section-local mirror switch or margins leaving no room for text | W05 |
| `setHeaderFooter` | Section, which pages, content | | W05 |
| `setPageNumbers` | Section, style, first number | | W05 |
| `addFootnote` | Place, the words it stands behind and which of them if they appear more than once, text | Inside another footnote, a header or a footer | W04 |
| `setFootnote` | Footnote, new text, or remove it | | W04 |
| `addCaption` | Picture, table or chart, text. Numbers itself | | W09 |
| `addReference` | Place, the words it stands behind as for `addFootnote`, then a heading, caption, page or footnote | It refers to nothing | W09 |
| `insertContents` | Before which block, levels | | W06 |
| `updateContents` | Table of contents, levels | | W06 |
| `reviewChanges` | Tracked changes, accept or reject | | W07 |

## Workspace edits

These change [the folders of a workspace](implementation-plan.md#folders). They are sent like any other edit, with the workspace as the target.

| Edit | Input | Also refused when | Proves |
| --- | --- | --- | --- |
| `addFolder` | Name, inside which folder. Sent only by `create` | The name is taken, empty, over 100 characters or has a slash. It would be deeper than 10 levels | G01, G04 |
| `renameFolder` | Folder, new name | As above | G01 |
| `moveItems` | Files and folders, into which folder | An item is named twice. A folder would end up inside itself, or too deep. A folder there has the same name | G02, G03, G05 |
| `removeEmptyFolder` | Folder | It holds something that the person can see. A file they cannot see moves to the nearest folder that stays, and nothing says so | G01, G05 |

Deleting a folder with something in it is the action `delete`, because a person has to approve it.

## What is left out on purpose

Anything listed as "Show" or "Keep" in [first-version.md](first-version.md) has no edit here. Neither do Excel's scenario manager and Solver. An agent that asks for one gets `unsupported`, with the name of what is missing. Adding one later means adding a line here first.
