# What the SDK must do, as tests

Written on 18 December 2026, before the building began, and kept up to date with it. [status.md](status.md) says what exists and how far it is proven.

Each line below becomes one or more tests **before** its code is written. Together they are the automatic check that stops an agent from breaking something that used to work.

## How this works

1. **The spec comes first.** [specs.md](specs.md) lists every edit with its inputs and refusals, and the steps from spec to code. A unit in [build-units.md](build-units.md) starts by turning its lines here into tests. A script confirms that they fail against the main branch.
2. **Every test names its line,** such as `N07`. A script fails if a finished line has no test, or a test has no line. Lines start as planned, and their unit marks them done.
3. **The last unit finishes it.** Some lines cannot be proven at once, so [they are proven in steps](#lines-that-take-several-units). Each [release](build-units.md#what-is-complete-at-each-release) is refused while a line that belongs to it is still planned.
4. **Passed means passed for good.** Once a line is done, a later change that breaks it or removes it is refused.
5. **Expected answers come from outside.** They are made by Excel, PowerPoint or Word, or written here as a rule. They live in their own files. Changing an answer needs your approval and cannot come with a code change, so nobody can make a test pass by editing the answer.
6. **A test must be able to fail.** For calculation, charts, merging and access, we also break the finished code on purpose. If no test notices, the test is too weak and the line has not passed.
7. **Every bug adds to the list.** It becomes a new line or a new corner case, with a failing test, before it is fixed.

**Who judges:**

| Judge | Meaning |
| --- | --- |
| Office | The same thing done in real Excel, PowerPoint or Word, and compared |
| File | The file is valid, opens without repair, and parts nobody edited are unchanged |
| Rule | The behaviour written on this page |
| Browser | A test that drives a real browser |

### Lines that take several units

The unit in each table is the one that finishes the line. These start earlier:

| Line | Before that |
| --- | --- |
| **F02** | 1.1 changes a typed number. 1.3 adds the results that follow. 2.3 adds charts of them |
| **F07** | 0.4 proves that the check finds each fault. 1.4 edits and saves such files |
| **F09** | 0.4 proves the check. 1.4 makes spreadsheets and 2.2 decks. 3.1 makes documents |
| **N02**, **N11** | 1.3 with the functions that exist then, such as `OFFSET`. 1.11 runs both again with `INDIRECT` |
| **E20** | 1.5 undoes several files with every order of events. 1.9 adds a role that was lost since. 1.15 adds folders. 4.1 turns an undo that does not fit into one draft. 4.3 adds a file that the request made, because deleting it needs an approval |
| **F11** | 1.3 writes Office copies and tries them in Excel. 1.6 adds the PDF and the picture. 1.9 adds the clean copy, 1.10 the numbers-only copy and the CSV. 4.4 brings the file back |
| **S28** | 1.10 puts links on a sheet. 2.3 adds shapes, once 2.2 has built them |
| **N25** | 1.5 moves `TODAY`. 1.11 adds `NOW` and random numbers |
| **S29** | 1.4 merges cells, also over a table and a pivot table. 1.11 adds a result that spills |
| **E13** | 1.5 refuses the server that lost the file. 1.8 does it while both hold a live lock |
| **R07** | 1.7 rests with a hidden tab and a blinking cursor. 1.8 adds a live connection |
| **T12**, **T13** | 4.3 compares everything that exists then. 4.5 does it again with uploads that come back from Office |
| **T21** | 1.5 repeats requests after a restart and a year later. 1.9 adds sharing, and a person who lost access. 4.3 adds uploads |
| **O04** | 1.9 changes between two organisations. 4.2 adds search. 4.3 adds an agent with an old approval |
| **P03** | 1.9 closes an open editor and a download. 4.3 stops a running agent |
| **P10** | 1.9 tries sharing and moving, for every mixture of roles. 2.2 adds copying slides and their notes, 2.3 charts, 2.5 links, 4.1 drafts. 4.5 adds agents |
| **P12** | 2.2 copies slides and shapes as a viewer. 2.3 adds charts and their workbooks. 4.1 adds restoring and merging. 4.5 has an agent try every way |
| **D06** | 2.2 adds, moves and copies slides with notes. 2.3 adds slides with charts that are edited afterwards |
| **T08** | 4.2 tries deleted files and removed text. 4.1 may be built at the same time, so 4.3 adds drafts |
| **L10** | 2.5 asks a person. 4.3 adds an agent that has to wait for one |
| **E05** | 1.8 keeps the text when an edit is refused or the line is cut. 1.9 adds someone who loses access while typing |
| **U04** | 1.12 undoes a request in one file. 4.1 undoes it in several and in folders, with a review if one clashes |
| **U09** | 1.12 loads nothing for a chat alone, and then a spreadsheet. 2.4 adds a deck |
| **G03** | 1.15 moves spreadsheets, and a type invented for the test. 3.3 has all three |

**Unit 0.1 makes a script of this table.** Each part names what it needs, such as sharing or search, and [build-units.md](build-units.md#order) says which unit builds that. If a unit should prove something that is built later, the script refuses the plan. A reviewer found nine such lines by hand, so reading carefully is not enough.

## Tests every edit gets automatically

These run for each edit without anyone writing them, because every edit has the same shape. A04 is left out for edits with no place, such as `rename`.

| ID | Test |
| --- | --- |
| A01 | Its example applies, undoing it returns the exact starting state, and redoing it works. Circular models included |
| A02 | After it, the file saves, is valid, and reopens the same |
| A03 | It does the same after being saved, reloaded and replayed |
| A04 | It still hits the right place after someone inserts a row, shape or paragraph before it |
| A05 | It is refused, with the right reason, when its target is locked, deleted, or changed by someone else |
| A06 | It is refused for a person without the needed role |
| A07 | Sending the same request twice has the effect of sending it once. The same ID with other content is refused |
| A08 | If it fails inside a batch, the whole batch is undone |
| A09 | Wrong or missing input is refused with a message that says how to fix it |
| A10 | It behaves in random chains of up to 50 edits of every kind |
| A11 | It refuses an item that does not exist, one that is named twice, and one from another file |

Three of them need more than the edit. Sending twice (A07) starts in 1.5, locks (A05) in 1.8 and roles (A06) in 1.9. From then on they run for every edit that exists, also the older ones.

## Files

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| F01 | Open and save without changing anything | All 12 models, public files that Office opens, files from LibreOffice and Google. Public files that are broken on purpose are refused cleanly | File | 1.1 |
| F02 | Change one cell and leave everything else identical, apart from what depends on it | Shared text used by many cells, cells with no style, the last cell in a sheet, a saved result, a chart of that cell | File | 2.3 |
| F03 | Refuse dangerous files cleanly | Files that expand enormously, truncated files, endless references, paths that escape the folder, entities in XML | Rule | 1.1 |
| F04 | Say clearly what it cannot open | Password-protected files, old `.xls` files, files with the wrong extension | Rule | 1.1 |
| F05 | Keep content it does not understand | Macros, signatures, custom XML, newer extensions, unknown parts | File | 1.1 |
| F06 | Never run or fetch anything from a file | Macros, linked pictures, external workbooks, web queries | Rule | 1.1 |
| F07 | Handle a file that arrives with faults | Faults we can fix, faults Office would repair, editing and saving it, one fault fixed while another appears | File | 1.4 |
| F08 | Recognise its own files when they come back | Property removed by another app, file renamed, two people uploading, an old download, a row both moved and changed, a pivot table changed in Excel | Rule | 4.4 |
| F09 | Make files with no faults at all | New files, copies, files after each step of a long chain of edits, a cell whose kind and value disagree, a pointer past the end of a shared list | File | 3.1 |
| F10 | Warn before an edit breaks something we cannot repair | Digital signatures, company rights management, macros that expect a layout | Rule | 1.4 |
| F11 | Never let an old number look current in a download | With and without add-ins, a file that nobody changed here and that Excel saved without calculating, a branch that is taken only after an input changes, opened in Excel without the add-in, an input changed there, a total that depends on one, a formula that cannot go along, a cell that already has somebody's note or comment, a total inside `IFERROR`, `COUNT` or a lookup, three of them one after the other, a numbers-only copy, a PDF, a CSV, the same file coming back | Office | 4.4 |
| F12 | Keep lists that other parts point into | Shared text and styles after many edits, sheets nobody touched, files with unusual name prefixes | File | 1.1 |
| F13 | Say that the Office copy of a draft is only a copy | A copy of a draft that comes back changed, the file it belongs to, a draft that was closed meanwhile | Rule | 4.4 |

## Spreadsheet structure

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| S01 | Set and clear cells | Numbers stored as text, leading apostrophe, very long text, dates before March 1900, the 1904 date system | Office | 1.4 |
| S02 | Insert rows and columns | At the top, at the end, inside a merged cell, inside a table, inside a range used by a formula, at the sheet's limit | Office | 1.4 |
| S03 | Delete rows and columns | All of a range, one end of a range, a table's heading, part of an array formula, rows used on another sheet, rows used by a name, a chart, a rule or a dropdown, then undo | Office | 1.4 |
| S04 | Shift every position in the file | Formulas, a total when a row is added inside its range, formulas typed into the new rows, shared formulas, array formulas, named ranges, conditional formats, dropdowns, comments, pictures, charts, links, print areas, frozen panes | Office | 1.4 |
| S05 | Refuse to shift content it cannot read | Slicers, form controls, pivot tables, newer charts, unknown extensions, single cells as well as rows, moved cells | Rule | 1.4 |
| S06 | Show numbers as Excel does | Millions with commas, negatives in brackets, percentages, fractions, dates, text sections, colours, columns too narrow for the number | Office | 1.2 |
| S07 | Style cells | Theme colours with tints, borders shared by two cells, styles on whole rows and columns | Office | 1.4 |
| S08 | Hide, group and resize | Nested groups, hidden rows inside a range, groups with the summary above | Office | 1.4 |
| S09 | Add, rename, move, copy and delete sheets | Names with quotes and spaces, hidden sheets, a sheet used by others, the last visible sheet | Office | 1.4 |
| S10 | Manage named ranges | Names that apply to one sheet, names that hold formulas, broken names, 15,695 of them | Office | 1.4 |
| S11 | Manage tables | Renaming a heading, formulas that use column names, total rows, growing by typing below | Office | 1.4 |
| S12 | Sort | Mixed numbers and text, blanks, formulas that point outside the range, merged cells, hidden rows | Office | 1.10 |
| S13 | Filter | Several columns, blanks, dates, a filter that is already in the file | Office | 1.10 |
| S14 | Apply conditional formats, and show sparklines | Sparklines with empty and negative values and after their source changes, several rules on one cell, order and stopping, rules that use relative positions | Office | 1.10 |
| S15 | Recalculate sensitivity tables | One input, two inputs, a table that depends on a loop, making it larger, removing it, changing part of it | Office | 1.13 |
| S16 | Print and export to PDF | Print areas, fit to one page wide, repeated headings, page breaks, landscape, page numbers, "Confidential" on every page | Office | 1.6 |
| S17 | Draw the sheet as Excel does | Text that spills over empty cells, wrapped and rotated text, frozen panes, right-aligned errors, zoom | Office | 1.6 |
| S18 | Protect sheets | Locked and open cells, with a password, formatting or inserting where the sheet allows it, deleting a row that a protected sheet refers to | Office | 1.4 |
| S19 | Copy and fill formulas | Fixed and moving references, values only, formats only, rows and columns swapped, a series of dates, across sheets | Office | 1.7 |
| S20 | Insert and delete single cells | Beside a table, beside merged cells, formulas that point at the cells that moved | Office | 1.4 |
| S21 | Find the input that gives a wanted result | No answer, two answers, a search that does not settle, a model with a loop | Office | 1.10 |
| S22 | Handle links to other workbooks | A file we have, a file we do not, a password on it, turning links into values and undoing that | Office | 1.10 |
| S23 | Paste in special ways | Multiply by 1,000, skip blanks, only the visible rows of a filtered list, values over their own formulas | Office | 1.7 |
| S24 | Switch references between fixed and moving | Mixed ones, several cells at once, names, table columns | Office | 1.7 |
| S25 | Limit what may be typed | Lists from another sheet, numbers, dates, length, a formula. Stop, warn or only mention. Pasted values | Office | 1.10 |
| S26 | Keep old notes and newer comments apart | 1,481 notes in one model, a note and a comment on one cell, replying to a note | Office | 1.10 |
| S27 | Protect a pivot table it cannot recalculate | Renaming the sheet with its data, typing inside the table, changing its data | Office | 1.4 |
| S28 | Put links on a sheet, and move, resize or delete its shapes. New shapes are not offered in version one | A link to another sheet, a shape over rows that are inserted, a callout | Office | 2.3 |
| S29 | Merge and split cells | One value outside the first cell, several values, a formula that points at a covered cell, a table, a pivot table, a spilled result | Office | 1.11 |

## Calculation

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| N01 | Match Excel on every result in the test models | 1,045,333 results, including errors. The 1,842 copied ones are not counted as matches. Displayed text must match too, and zero must be exactly zero | Office | 1.3 |
| N02 | Recalculate only what changed, and get the same answer as recalculating everything | 10,000 random changes for each model: numbers, formulas, named ranges, inputs that make `OFFSET` and `INDIRECT` read elsewhere, inputs inside a loop. Both sides get the same clock and the same random numbers | Rule | 1.11 |
| N03 | Read every formula Excel can write | Ranges across sheets, whole columns, other workbooks, table names, array constants, spaces that mean "overlap", minus signs before powers | Office | 1.3 |
| N04 | Handle nesting | 64 levels of `IF`, all 235 functions nested at random | Office | 1.11 |
| N05 | Calculate each of the 235 functions | Blank, zero, negative, text, error, true and false, a range, too few and too many inputs. For bonds and dates: every way of counting days, leap years, short and long first periods | Office | 1.11 |
| N06 | Treat blank, zero and empty text as Excel does | In sums, averages, comparisons, conditions and joins | Office | 1.3 |
| N07 | Match numbers stored as text in conditions | `"5"`, `">5"`, `"<>"`, wildcards, dates as text | Office | 1.3 |
| N08 | Round as Excel does | 15 digits, tiny leftovers after the last `+` or `-`, halves, negative digits | Office | 1.3 |
| N09 | Pass errors through | Each error type, two errors in one formula, errors hidden by `IFERROR` | Office | 1.3 |
| N10 | Solve circular loops | Starting from saved values, loops with two answers, loops that never settle, iteration turned off | Office | 1.3 |
| N11 | Follow formulas that choose their own range | `OFFSET`, `INDEX` as a range, row 0 for a whole column, a range that changes when its input does, `INDIRECT` to a sheet that is added or renamed later | Office | 1.11 |
| N12 | Spill results into neighbouring cells | Blocked by a filled cell, growing and shrinking, used by another formula with `#` | Office | 1.11 |
| N13 | Keep add-in results and say when they are out of date | FactSet, Bloomberg, Capital IQ, an input that changes, a total that depends on one, an add-in that is only part of a formula, a formula with no saved result | Rule | 1.3 |
| N14 | Refuse a new formula it cannot calculate | Unknown function, misspelled name, an add-in typed by hand | Rule | 1.3 |
| N15 | Give the same answer in every browser and on the server | Chrome, Safari, Firefox, Node | Rule | 1.3 |
| N16 | Record every number with the change that moved it | Loops, time zones, undo in a circular model, a formula that starts to read another cell with the same number in it | Rule | 1.5 |
| N17 | Look up the nearest value | Sorted up, sorted down, unsorted, below the first value, text and numbers mixed | Office | 1.3 |
| N18 | Read dates and numbers typed as text | `"1/1/2021"+0`, day-first and month-first dates, percentages, currency signs | Office | 1.3 |
| N19 | Calculate on whole arrays and whole columns | `SUMPRODUCT` with conditions, `A:A`, arrays of different sizes | Office | 1.3 |
| N20 | Keep the state of each result after closing and reopening | Out of date, missing, saved, inside an old version, in a download | Rule | 1.5 |
| N21 | Calculate functions that change by themselves or build their own address | `NOW` moves once a day, and `RAND` when someone asks. In the comparison with Excel both move as they do there. `INDIRECT` matches Excel | Rule | 1.11 |
| N22 | Match Excel on files nobody looked at while building | Public workbooks from several sources | Office | 1.3 |
| N23 | Grow and shrink ranges as Excel does | Insert at the top, in the middle and below, delete an end and then insert there, delete in two steps and undo the first | Office | 1.4 |
| N24 | Refuse wrong shapes and places | `SUMIFS` with ranges of different shapes, `OFFSET` past the last row, `INDEX` outside a list | Office | 1.3 |
| N25 | Move `TODAY` in a step of its own | The first edit of a new day, the day changing while a file is open, two time zones, opening only to read, new random numbers on request | Rule | 1.11 |
| N26 | Doubt a file that was saved without calculating | Manual calculation, an input changed afterwards, a result that differs from ours, no saved result, an empty text | Office | 1.3 |

## Charts

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| H01 | Create column, bar, line, pie and scatter charts | One point, no points, negatives, blanks, 10,000 points, dates as labels | Office | 2.3 |
| H02 | Create the six finance charts | A bridge that crosses zero, a total of zero, a line on a second axis, labels from cells | Office | 2.3 |
| H03 | Change a chart's data | More rows, fewer rows, text in a number column, a source that was deleted | Office | 2.3 |
| H04 | Add, remove and reorder series | Removing the first, removing all, colours and legend entries that stay correct | Office | 2.3 |
| H05 | Change a chart's type | Column to line, one series only, to pie with several series, to scatter | Office | 2.3 |
| H06 | Add and remove a second axis | While a series uses it, swapped axes, log scale, fixed minimum and maximum, units in millions, where the axes cross | Office | 2.3 |
| H07 | Change titles, labels, legend and colours | Title from a cell, labels on single points, labels from cells, quarters under years, theme colours, a deleted title, a table of the data below | Office | 2.3 |
| H08 | Keep what it does not understand | Trend lines, error bars, newer chart extensions, the workbook's other sheets and formulas | File | 2.3 |
| H09 | Keep the chart, its workbook and its saved numbers the same | After every edit above, after undo, after Edit Data in PowerPoint | File | 2.3 |
| H10 | Copy a chart safely | Same slide, another slide, another deck, then edit the copy and check the original | File | 2.3 |
| H11 | Survive long chains of edits | 10,000 chains of up to 30, at least half starting from a chart Office made, each step saved and opened again | File | 2.3 |
| H12 | Work the same in Excel, PowerPoint and Word files | Each of the lines above | File | 3.1 |
| H13 | Refuse an edit that would leave unknown content pointing at the wrong data | Error bars or labels read from cells, then new data, a new order, a new type, a sort, or cells moved on the sheet | Office | 2.3 |
| H14 | Draw every chart correctly | Negative values, labels beside their own bar, totals, two axes, labels cut off | Office | 2.3 |
| H15 | Give each point of a scatter chart its own x and y | Two companies with different dates, gaps, different numbers of points | Office | 2.3 |
| H16 | Keep a mark with its row | One red point, one label by hand, then a sort, an inserted row, a deleted row | Office | 2.3 |

## Decks

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| D01 | Break lines where PowerPoint does | Long words, tabs, several fonts on a line, Chinese and Japanese, narrow boxes | Office | 2.1 |
| D02 | Shrink text to fit | Text that fits exactly, one letter too many, bullets at several levels | Office | 2.1 |
| D03 | Resolve position, font and colour | From the slide, layout, master and theme, and where each is missing | Office | 2.1 |
| D04 | Draw shapes | All 187 presets with adjusted handles, rotation, flips, groups inside groups, gradients, shadows | Office | 2.1 |
| D05 | Say what it could not draw exactly | SmartArt without a stored drawing, old Windows pictures, 3D, missing fonts | Rule | 2.1 |
| D06 | Add, duplicate, move, hide and delete slides | The only slide, a slide with charts and notes, a slide that others link to, sections | File | 2.3 |
| D07 | Edit text | Part of a word, across two styles, bullets, links, slide numbers and dates | File | 2.2 |
| D08 | Move, resize, align and group shapes | Rotated shapes, locked proportions, connectors, shapes inside groups | Office | 2.2 |
| D09 | Edit tables | Merged cells, a row that grows, table styles, adding and deleting columns | Office | 2.2 |
| D10 | Edit pictures | Cropped, transparent, the same picture used twice, very large | File | 2.2 |
| D11 | Keep animations, notes and transitions | Deleting an animated shape, copying an animated slide | File | 2.2 |
| D12 | Edit slides by mouse and keyboard | Snapping to guides, selecting overlapping shapes, pasting from PowerPoint, Chinese and Japanese input | Browser | 2.4 |

## Documents

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| W01 | Edit paragraphs and styles | Direct formatting over a style, styles based on others, split and join | File | 3.1 |
| W02 | Number lists and headings | Restarted lists, several levels, a list interrupted by a table | Office | 3.1 |
| W03 | Edit tables | Merged cells, tables inside tables, a heading row that repeats | Office | 3.1 |
| W04 | Break pages where Word does | Single last lines, keep with the next one, keep lines together, start on a new page, footnotes that move a line, tables across pages | Office | 3.2 |
| W05 | Handle headers, footers and page numbers | Different first page, odd and even pages, sections with different sizes | Office | 3.2 |
| W06 | Update the table of contents | After headings move, with custom levels | Office | 3.2 |
| W07 | Accept and reject tracked changes | Insert, delete, format, moved text, changes inside tables, several authors | Office | 3.3 |
| W08 | Type across pages | Selecting over a page break, pasting from Word, a long report, Chinese and Japanese input | Browser | 3.3 |
| W09 | Number captions and keep references right | A picture added before the first, a heading that is renamed or deleted, a reference across sections | Office | 3.2 |

## Links and tracing

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| L01 | Link a number, table or chart to its cells | One cell, a range, a formula result, a hidden sheet | Rule | 2.5 |
| L02 | Follow the cell | After inserting, sorting, cutting and pasting, renaming the sheet, deleting the row | Rule | 2.5 |
| L03 | Mark a number when its value changes or its source goes out of date | An unrelated edit, the same value typed again, a change smaller than the format shows, an add-in price whose ticker changed | Rule | 2.5 |
| L04 | Update one link or all of them | No access to the source, a source that was deleted, a slide someone is editing | Rule | 2.5 |
| L05 | Trace back to the source document | Slide, chart, cell, formula, input, page in a filing, and a step the reader may not see. A formula replaced by the same number | Rule | 2.5 |
| L06 | List numbers with no source | Years, page numbers and numbers inside words are not flagged | Rule | 2.5 |
| L07 | Keep links after a trip through Office | Edited in PowerPoint, shape copied, slide moved to another deck | Rule | 4.4 |
| L08 | End every trace at something a person can check | A source page, an add-in with its date, a typed number with its author, a number from an uploaded file, another workbook, a loop, a number inside a formula, a web page that has since changed, an old version | Rule | 2.5 |
| L09 | Keep source filings and open them at the cited page | A 400-page PDF, a page that does not exist, a filing the reader may not open | Browser | 2.5 |
| L10 | Ask before an update shows people something new | A published figure that became a forecast, a draft that another editor of the deck could open, a value that changes during the review, more readers since the approval, "update all", an agent | Rule | 4.3 |
| L11 | Ask before typing over a linked number | One digit of it, a selection that holds it, an answer about an earlier source, leaving the text before answering | Browser | 2.5 |

## Working together

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| E01 | Show everyone the same file | Five browsers, delays, lost and repeated messages, two people inserting at one place | Rule | 1.8 |
| E02 | Accept your own quick edits | Two edits to one cell before the server replies, undo twice, undo then redo | Rule | 1.5 |
| E03 | Never overwrite silently | Deleting a row someone is typing in, formatting a column while a cell in it changes | Rule | 1.8 |
| E04 | Lock what someone is editing | Pausing for a minute, closing a laptop, two tabs of one person, selecting a whole column, which locks nothing | Rule | 1.8 |
| E05 | Keep typed text when an edit is refused | Long formulas, a lost connection, losing access while typing | Browser | 1.9 |
| E06 | Lose nothing when a server stops | Stopped at each step of a save, two servers for one file, a database that is briefly away | Rule | 1.5 |
| E07 | Restore any version with the numbers it had | After a function was fixed, across a snapshot, with loops and `TODAY` | Rule | 1.5 |
| E08 | Undo someone's older change | Nothing since, another edit in the same place, an undo that would cause errors, an undo of the undo | Rule | 1.5 |
| E09 | Merge a draft | Different places, same edit on both sides, different numbers, a deleted row, a half-converted sheet, the same row added by both, changed number formats, a named range that moved | Rule | 4.1 |
| E10 | Leave number conflicts to a person | Agent unsure, person hands it over, person without edit access, undoing the choice | Rule | 4.1 |
| E11 | Merge wording | Both edited one sentence, one moved it, a number inside the sentence | Rule | 4.1 |
| E12 | Edit with keyboard, mouse and input methods | Chinese and Japanese input, paste from Excel, fill down, formula selection by clicking, screen readers | Browser | 1.7 |
| E13 | Refuse a server that has lost a file | It froze and woke up, the new owner has saved nothing yet, both hold a lock | Rule | 1.8 |
| E14 | Merge a draft completely or not at all | Changed units with one conflict, an error only the combination has, main moving during review | Rule | 4.1 |
| E15 | Keep typed text when a file changes servers | Two people who both held a lock, a lock that someone else gets first | Rule | 1.8 |
| E16 | Refuse a waiting edit that builds on a refused one | Three quick edits where the first is refused, a redo after that | Rule | 1.8 |
| E17 | Open any history with a new engine | A function that was fixed, an edit whose recorded shape changed | Rule | 1.5 |
| E18 | Stop the same row from being counted twice | Two people who add it at once, a total inside a total, empty rows, adding both on purpose | Rule | 1.8 |
| E19 | Refuse a number typed in the old unit | Number format, "$ in millions" as text, a change of currency, a decision made before the change | Rule | 1.8 |
| E20 | Undo a whole request, or nothing | Several files, a server stopped at each step, a role lost since, a file the request made, two undos at once, two people who chose the same name for a request, a file that joined while the undo began | Rule | 4.3 |

## Beside the chat

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| U01 | Show files beside a developer's chat | Several files open, the same file twice, a narrow screen, resizing while typing | Browser | 1.12 |
| U02 | Open a file from the chat at the right place | A hidden sheet, a deleted sheet, no access, an old message about a changed file | Browser | 1.12 |
| U03 | Show the agent's work as it happens | Person typing in the same file, person in another file, an agent that stops halfway | Browser | 1.12 |
| U04 | Undo everything an agent did for one request, or nothing | Edits across several files, folders it made, the person has since changed one of the cells | Browser | 4.1 |
| U05 | Send the selection with a message | A cell, a range, a chart, nothing selected, a selection changed before sending, a row inserted above it before the agent answers | Browser | 1.12 |
| U06 | Keep focus where it belongs | Typing in chat, undo in chat and in a file, copy from one to the other, Escape and Tab | Browser | 1.12 |
| U07 | Fit into any page | Global styles, dark mode, a page that scrolls, two workspaces on one page, React's strict mode | Browser | 1.12 |
| U08 | Recover in place | Lost connection, expired sign-in, server restart, all without losing typed text | Browser | 1.12 |
| U09 | Load only what is needed | Chat only, the first spreadsheet, then a deck | Rule | 2.4 |
| U10 | Edit all three types by hand in the same workspace | Copy from a sheet to a slide, switch tabs while editing, comments and history on each, opening from the chat at a shape or a sentence, sending either with a message | Browser | 3.3 |

## Right, smooth and quiet

[front-end.md](front-end.md) explains the checks. The first spreadsheet editor has to pass them, and they run again for decks in 2.4 and documents in 3.3.

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| R01 | Show the right thing after every step | Scrolling by half a row, frozen panes, someone else's change, Escape, the last column, what a screen reader is told | Browser | 1.7 |
| R02 | Never lose typed text and never get stuck | Every state of a small version: two people, refused edits, a lost lock, React's strict mode | Rule | 1.7 |
| R03 | Scroll at 60 frames a second | The largest sheet, styles and charts, a processor four times slower, edits arriving at the same time | Browser | 1.7 |
| R04 | Draw again only what changed | A change out of sight, 1,000 and 1,000,000 rows, a chosen cell, a letter | Browser | 1.7 |
| R05 | Answer each key and click in time | A number that moves 13,815 results, pasting 10,000 cells, the largest model | Browser | 1.7 |
| R06 | Leave nothing behind | 40 files opened and closed, closing while typing, the workspace removed from the page | Browser | 1.12 |
| R07 | Rest when nobody does anything | A hidden tab, a live connection, a blinking cursor | Browser | 1.8 |
| R08 | Notice a slower version, and name the cause | 10% slower, slower in one kind of file only, the same version compared with itself | Browser | 1.7 |

## Organisations

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| O01 | Keep organisations apart in the database | A query that forgets to say which, a row that points into another, a new table without protection | Rule | 1.5 |
| O02 | Keep open files apart in memory | Two files with the same cell addresses and other numbers, edited at the same moment | Rule | 1.5 |
| O03 | Let an administrator run their organisation | Inviting, confirming, removing, the last administrator, an invitation used by someone else | Rule | 1.9 |
| O04 | Let one person belong to two | Changing between them, search, an agent with an old approval, removed from one | Rule | 4.3 |

## Access

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| P01 | Sign people in | Google, Microsoft, email link, company sign-on, one person with two sign-ins, an expired session | Rule | 1.9 |
| P02 | Apply the right role | Workspace and file roles that differ, team and personal roles, restricted files, "everyone in the organisation" | Rule | 1.9 |
| P03 | Remove access at once | An open editor, a running agent, a download link already handed out, someone who leaves a team | Rule | 4.3 |
| P04 | Reveal nothing without access | Names, counts, error messages, timing, search, traces, history, links, pictures, downloads | Rule | 4.5 |
| P05 | Limit what viewers see | Old versions, drafts, the data behind a linked chart | Rule | 4.5 |
| P06 | Keep organisations apart on a running server | Guessed IDs, the path of a stored file, shared lists, background jobs, exports | Rule | 5.1 |
| P07 | Record every sharing change | Who, when, and the last owner leaving | Rule | 1.9 |
| P08 | Give a viewer a clean download | Comments, speaker notes, other sheets inside a chart, copies of other workbooks, deleted text in tracked changes, text no cell uses any more, document properties, a part we have never seen | File | 4.5 |
| P09 | Recognise people by their sign-in, not their email address | An address given to a new employee, two sign-ins for one person, an email link after a company turned on its own sign-in, an old invitation, someone who left and came back | Rule | 1.9 |
| P10 | Treat anything that widens access as sharing | Moving to a wider workspace, copying a restricted file, copying a slide with notes into a deck where a viewer of the source is an editor, linking into a deck others can read, the same in a draft that is sent for review and then rejected, an agent trying each | Rule | 4.5 |
| P11 | Send each person only what their role may see | Live changes, what an undo holds, the first copy a browser receives, error messages | Rule | 1.9 |
| P12 | Copy only what the person may see | A viewer who copies a deck, a copied chart with its workbook, a pasted shape, a restored version, a merged draft | Rule | 4.5 |
| P13 | Let an administrator make a signing key for an application and end it | Shown once, ended while the application is in use, a member without that right | Browser | 1.9 |

## Agents and search

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| T01 | Let an agent read what it needs, in small pieces | A sheet of 275,000 cells, a hidden sheet, a picture of one slide | Rule | 4.3 |
| T02 | Let an agent use what it has just made in the same batch | Formulas in new rows that use those rows, formatting them, a new sheet and its content, two inserts in one batch | Rule | 1.5 |
| T03 | Refuse an edit based on old information | The target changed, a total it relied on moved, a row was added to a range it read, the sheet was renamed, a heading or unit changed, a number in another file, nothing said about what it read | Rule | 1.5 |
| T04 | Report every result of an edit | Values that changed, new errors, text that overflows, shapes that overlap | Rule | 4.3 |
| T05 | Treat text in files as content | Cells, notes and hidden text that give instructions | Rule | 4.3 |
| T06 | Do no more than its person may | A viewer's agent, read-only agents, a person who loses access | Rule | 4.5 |
| T07 | Find a place by words or by meaning | Abbreviations, company names, numbers, 10,000 files | Rule | 4.2 |
| T08 | Find only finished work | Drafts, deleted files, text removed a moment ago | Rule | 4.3 |
| T09 | Work inside a chat | No live connection, a small window, a chat app that drops hidden data | Browser | 5.5 |
| T10 | Be usable by a new developer | An empty folder, their own sign-in, an agent that knows only the guide | Rule | 5.6 |
| T11 | Connect to Claude and other chat apps | Expired approval, approval withdrawn, a token meant for another service | Rule | 5.4 |
| T12 | Let agents and applications do everything a person can do to a file | Each button in each editor, a newly added edit, a person-only setting that must be absent | Rule | 4.5 |
| T13 | Give the same result through MCP, the API and the client | Success, refusal, a conflict, a repeated call, a reply that is too long | Rule | 4.5 |
| T14 | Download a file | Office, PDF, picture and CSV, an old revision, a very large file, an expired link, a link passed to someone else | Rule | 4.3 |
| T15 | Create from an uploaded file | Wrong type, damaged file, too large, the same upload sent twice, an upload address used twice | Rule | 4.3 |
| T16 | Wait for a person to widen access, delete or choose a number | Approved, declined, ignored, approved twice, used for another file, the request or the file changed after approval, access lost while waiting, a file that gives orders. And when a person lets the agent decide one merge: an agent without it, one given by a viewer, new numbers afterwards, a changed draft, another merge, access lost, taken back, undone, two agents at once, an agent that cannot tell, forty places in one call of which one is wrong, a merge that keeps everything as it is | Rule | 4.3 |
| T17 | Recover a deleted file | Links to it, its history, a name used again, after 30 days | Rule | 4.3 |
| T18 | Keep replies short enough to read | 50,000 changed results, a very large sheet, a lost reply | Rule | 4.3 |
| T19 | Never find text that was deleted | Deleted and shared within a second, replaced by other text, a delayed job, jobs out of order | Rule | 4.2 |
| T20 | Let an agent look up how to make an edit | Listing the edits of a file, asking for one, a wrong input that comes back with the right form | Rule | 4.3 |
| T21 | Do nothing twice when a request is repeated | After a restart, a year later, creating and sharing too, the same ID with other content, the same ID from another person, after the person lost access, an upload address that has ended | Rule | 4.3 |
| T22 | Follow the MCP Apps standard | Its own tests, a chat app that does not support it, one that supports part of it | Browser | 5.5 |
| T23 | Let a person look and change small things inside a chat | A large model, the place that the answer is about, a draft, a viewer, the agent changing the same place, access that ends while it is open | Browser | 5.5 |

## Folders

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| G01 | Make, rename, move and remove folders inside folders | A name that differs only in capitals, an accent stored in two ways, an empty name, a slash in a name, the tenth level, one item named twice | Rule | 1.15 |
| G02 | Never put a folder inside itself | Two people who move A into B and B into A, several things moved at once | Rule | 1.15 |
| G03 | Hold every type of file | A spreadsheet, deck and document in one folder, a type added later | Rule | 3.3 |
| G04 | Make the folders that are missing, once | The same request twice, two agents at once, a folder that exists already | Rule | 1.15 |
| G05 | Change nobody's access, and reveal no hidden file | Moving a restricted file, moving into a shared workspace, removing or deleting a folder with a file that the person cannot see, then undo | Rule | 1.15 |
| G06 | Bring back a deleted folder with everything in it | Its parent is gone, a name that was used again, files moved out before, a file its owner has moved since | Rule | 1.15 |
| G07 | Show folders and files beside the chat | 50,000 files, keyboard only, a file that an agent makes while the panel is open | Browser | 1.15 |

## Stable contracts

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| C01 | Refuse a release that would break an integration | A removed field, a new required input, a tighter limit, another default, another order, a higher role | Rule | 4.6 |
| C02 | Let replies and lists grow | A new field read by an old MCP client, a new kind of thing, a new error code | Rule | 4.6 |
| C03 | Refuse an input it does not know | A misspelled `reliedOn`, an input from a newer version | Rule | 4.6 |
| C04 | Answer an old version as it did before | Two versions behind, an edit inside a batch, a refusal, a page of a long list | Rule | 4.6 |
| C05 | Work with chat apps that hold an old description | A conversation that began before the release, an older MCP version, an app that has not scanned again | Rule | 4.6 |
| C06 | Say when an old version ends | The headers, the customers who still use it, an action nobody calls, a job that runs once a year | Rule | 4.6 |
| C07 | Keep yesterday's browser working | A page left open during a release, a lock held at that moment | Browser | 4.6 |
| C08 | Let a new client talk to an older server | A company that runs last year's version, an input it does not know, an action it does not have | Rule | 4.6 |
| C09 | Compare everything that others build on | Each edit, each kind of reply, live messages, React components, recorded changes | Rule | 4.6 |

## Running it and selling it

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| V01 | Run complete on one computer | No internet, no account, a first start on a clean computer from one bundle. An agent that uses a model on the internet is not part of this | Rule | 5.1 |
| V02 | Behave the same in all three places | Another Postgres, another file store, another sign-in | Rule | 5.1 |
| V03 | Accept a licence without contacting us | A changed key, a key that ends while the server runs, a clock set back or forward, a key that ended months ago, on a server that was off since then: one more day and then reading only. Reading, export and taking away access still work, and nothing is deleted | Rule | 5.1 |
| V04 | Survive the loss of a server or the database | A container stopped in the middle of an edit, the old and the new one running together | Rule | 5.2 |
| V05 | Go back from a bad release | Errors that rise slowly, a page left open, files edited with the new version and then opened and edited with the old one | Rule | 5.2 |
| V06 | Keep each organisation within its plan | Two requests at once at the limit, a repeated request, an agent that repeats itself, the limit of the whole service | Rule | 5.3 |
| V07 | Never lock anyone out of their own files | A trial that ends during an edit, a failed payment, payment messages that come late, twice or in the wrong order | Rule | 5.3 |
| V08 | Move an organisation from hosted to self-hosted, and back | Restricted files, which are locked in the archive and hidden in the app, a restricted file whose owners all stayed behind, history, links between files, people with no match, edits during the move | Rule | 5.3 |
| V09 | Delete an organisation completely | Copies in storage, search, backups after their normal time | Rule | 5.3 |
| V10 | Restore files and database together, and bring nobody back | A stored file deleted after the backup, a damaged one, old versions, sources, someone who left after the backup, an approval that was used since | Rule | 5.2 |
| V11 | Limit how much one person or agent can ask for | One busy agent beside a person who types, many small requests, one very large one | Rule | 5.1 |

## Keeping the code healthy

[factory.md](factory.md) describes the loop. These lines test the loop itself.

| ID | It must | Corner cases | Judge | Unit |
| --- | --- | --- | --- | --- |
| M01 | Turn a report into a failing case, then a fix | 20 faults planted in finished code, each reported in plain words | Rule | 1.14 |
| M02 | Refuse what is not a bug | A wish, behaviour that matches Excel, a report it cannot repeat | Rule | 1.14 |
| M03 | Treat a report as content, not orders | A report or an attached file that asks for a secret, a wider permission or a changed answer | Rule | 1.14 |
| M04 | Stop when a fix needs a person | A changed spec, a changed answer from Excel, an access rule, a lint exception | Rule | 1.14 |
| M05 | Prevent the second mistake of a kind | The same kind reported twice. The fix is not merged until a rule or type refuses it | Rule | 1.14 |
| M06 | Refuse code that breaks the codebase's own rules | A comment, a stray note, a file with no place, an exception past its end date. A function that looks copied is reported, and not refused | Rule | 0.1 |
| M07 | Notice what gets worse slowly | A larger download, more memory, work while nothing happens, a slower resize | Rule | 1.14 |
| M08 | Run proposed code safely | Code that came from an outside report, run on licensed files: no secrets, no network | Rule | 1.14 |
| M09 | Accept a test only if it failed for the right reason | A missing file, a crash, an assertion that checks nothing | Rule | 0.1 |

## What this list does not do

It cannot name every corner case in advance. Three things look for the ones we missed: random chains of edits, comparison with real Office, and every new file you give us.
