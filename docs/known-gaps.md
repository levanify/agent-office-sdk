# Known gaps, and the test that closes each

Before the building began, a review ran code against our experiments and found 47 ways past their checks. This page keeps them. **All 47 are closed, and each has a test whose name begins with its number.** The experiments stay as they were.

The script `packages/checks/run/capabilities.mjs` reads this page and fails on a number that no test names. A new way past a check gets a new number here, and a test before the repair.

## Unit 0.1: types, lint and contracts

### Must be refused

| No. | Example | What happens in the experiment |
| --- | --- | --- |
| K01 | `const imported = { ...s, number: SeriesNumber.parse(0) }`, then `makeChart([{ kind: 'bar', axes: 'primary', series: [imported, s] }])` | Two series get the number 0. A new chart must give out every number itself |
| K02 | `changeChart` is given the number of a series that was removed | It is accepted. A change may keep only numbers that this chart has now, and one that was given back is never used again, also after undo and reopening |
| K03 | `replay(deleteRows, file, { rows: ['r_1'] })` in an ordinary file of the sheet package | It deletes the last row without a check. Only the part that opens history may have `replay` at all. It is handed over, and cannot be imported |
| K04 | `Object.assign(undoWith(deleteRows, ...), { edit: 'restoreRows' })` | The undo now names another edit. The whole object has to be fixed, with its name |
| K05 | `const offered = { ...forAgents, decide: true } as const`, and then `const list: ForAgents = offered` | `decide` is on the list for agents. The list is worked out from the kind of each action, and the kind is checked again when it is called |
| K06 | `const prices: ReadonlyMap<string, Record<string, number>> = new Map(...)` at the top of a file | One file's price answers for another file. What may stand there is a plain value, a function, or a definition that is fixed all the way down. The rule looks at the resolved type, not at how it is written |
| K07 | `import { default as R } from 'react'`, then `R.useEffect(...)` | Accepted. The rule has to ask which function it is, not what it is called |
| K08 | `Date .now()` and `Math .random()`, with a space | Accepted |
| K09 | `import '../store//change.ts'` in an HTTP handler | Accepted. Rules about imports use the file that the compiler found |
| K10 | `import { sql as q }`, then a query outside the list of queries | Accepted |
| K11 | `const got = save`, then `expect(got).toBe(save)` | It counts as a test. Text cannot show whether a test means anything. Breaking the code on purpose can, so that decides |
| K12 | A file in a folder under `server/`, `whiteboard/src/model/` or `checks/` that the map does not know | No message |
| K13 | A contract in which a missing number may come with a `value` | The comparison lets it through |
| K14 | A contract in which a calculated cell may only be an error, and no longer a value | The comparison lets it through |
| K15 | A new field `speakerNotes` in the reply of `fetch`, with no kind of content and no role | Our server would send it. Each field belongs to a kind of reply, or the build stops |
| K16 | A cell with both `value: 42` and `error: '#REF!'` | It fits the contract today |
| K17 | A kind of reply that needs no field, which becomes `allOf: []` | That is not valid JSON Schema. Every schema we make is checked against the standard |
| K35 | `interface A { readonly cache: Record<string, number> }`, and the same with `Uint8Array` and `Date` | Accepted as if it could not change. The rule has to ask for the type, all the way down |
| K36 | `new Date(text)` with a variable, and `date.toString()` | Accepted. Both depend on the time zone of the computer |
| K37 | A contract in which a value was text, a number or yes and no, and becomes a whole number only | Called safe. A whole number is a kind of number, and the others have gone |
| K40 | `Object.assign(actions.fetch.parts.history, { role: 'viewer' })` | The role of a part changes, and its type still says `editor`. Every definition is fixed all the way down when it is made |
| K41 | A function that keeps a value on itself, `price.first = n` | Accepted, and one file's price answers for another. Nothing that stands at the top of a file may be assigned to, whatever its kind |
| K42 | `new Date(text)` where `text` is a parameter | Accepted. It gives two answers in two time zones. Engines may only give `Date` a number |
| K43 | `catch (e) { if (e instanceof RangeError) report(e) }` | Accepted, and every other error is lost. Each way through a `catch` has to report, pass on or stop |
| K44 | `kind` goes from `'give'` to `'give'` or `'grant'`, and the default of `limit` beside it from 50 to 1 | Called safe. Variants are matched by the values that they accept, and the defaults of every variant that still takes an old request are compared |
| K18 | A field called `filters.limit` beside a field `filters` with `limit` inside | A changed default goes unnoticed. Field names may hold only letters and digits, and places are kept as lists, not as text |

### Must be accepted

| No. | Example | What happens in the experiment |
| --- | --- | --- |
| K19 | An action in a file called `fetch.ts` | A rule takes it for the network function `fetch` |
| K20 | `Object.freeze({ limit: 3 })` at the top of a file | It is refused as shared state |
| K47 | `catch (e) { log(e) }` where `log` never returns | Refused, although nothing is lost |
| K48 | `Effect.catch(work, on)` where `on` fails with the rest of the errors or reports them | Refused, although nothing is lost |
| K38 | An edit that needs no fields, such as `recalculate`, with `record({})` | It does not compile |
| K39 | `export function sql()` and `export { sql } from './table.ts'` in the folder that owns it | Refused |
| K21 | One complete example of every package and every kind of file, with all twenty rules switched on | Our small editor ran with five rules switched off |

**There is one definition of each action,** and the contract, the list for agents and the list that the lint rules use are made from it. In the experiments they were three lists, and they disagreed.

## Unit 1.4 and 1.8: what gives a number its meaning

The rule already says that each of these needs a question. The script that tested it did not work them out. Units 1.4 and 1.8 try each in both orders, and 4.1 tries them again in drafts.

| No. | One person | Another person |
| --- | --- | --- |
| K22 | Inserts a row with a formula that uses Staff | Deletes the row Staff |
| K23 | Inserts a row with a formula that uses Staff | Changes the heading of the year above it |
| K24 | Types a number in the row EMEA | Renames that row to APAC |
| K25 | Types 5 under a unit or a heading | Deletes the row that holds it |

A formula that comes with a new row goes through the same function as one that somebody types. The label of a row counts as a heading.

## Unit 1.5, 1.7 and 1.8: answers that overtake each other

| No. | What happens | What must be seen |
| --- | --- | --- |
| K26 | Somebody types 7 and then 9 in one cell. The answer to the second arrives before the answer to the first | 9, the whole time. The experiment showed 7 for a moment. Each message says how far this browser's edits are included in the numbers, and only later ones are drawn on top |
| K27 | Somebody types 8, presses Escape, types 5. Only then does the lock for the first attempt arrive | The second attempt waits for its own lock. Each request for a lock has a number of its own |

| K34 | An agent has read that the total is 200. It becomes 240. The agent reads the total and a second file at once, and only the second reply has arrived when it writes "Total is 200" and names that reply | Refused. The request was shown both 200 and 240, and nothing that the edit names [settles which one it used](implementation-plan.md#the-one-conflict-rule). The same when both tokens are named, when the number goes back to 200 before the edit arrives, and in either order of the replies |

The ledger in the browser test made the same mistake as the editor. It has to follow the server's order by itself, and look at the screen after every single message.

## Unit 1.6 and 1.7: pictures and frames

| No. | What happens | What must be noticed |
| --- | --- | --- |
| K28 | The amount in a question, or a digit in the formula bar, is painted over. Both ends of the text are still there | The shape of each letter is compared there as well, as in the grid |
| K29 | A cell is drawn correctly and painted over in the same frame | Pictures of frames that were really shown, taken during typing and scrolling. What was drawn and what was seen are reported as two things |
| K30 | One frame is 15 ms late, and the next one catches up | One missed frame. Each gap counts by itself, and not the total |
| K31 | Chrome reports 285 of 300 pictures as shown | Not decided, so the test runs again. It is never a pass |
| K32 | A letter draws a part a second time, one frame later | Two. Counting goes on until nothing more is planned |
| K45 | A cell that is neither the old nor the new selection draws again | Named. The check knows which cells may draw, and not only how many |
| K46 | Somebody types a banknote emoji and deletes it. The editor and the ledger both leave half a letter | Nothing is left. A real text field in Chrome gives the expected answer, also for accents, and for words that are being composed |

## Unit 1.15: undo with a file one cannot see

| No. | What happens | What must happen |
| --- | --- | --- |
| K33 | Two files were moved together. The person who presses undo can no longer see one of them | Nothing moves, and the message is the same as for something that does not exist. The experiment moved only one of them back. A hidden file still goes along when its folder is brought back from the bin |

## What real Office has opened and compared

Version 1 is a beta. We opened files that our own code wrote in Word, Excel and PowerPoint for Mac 16.118 on macOS 26. "Matches" means that the values we wrote down beforehand were the same in the app, in its saved copy or in its PDF. It does not cover anything else in the file, other versions of Office, or Office for Windows. The first three rows are what the answers of 23 December 2026 show, given between 16:29 and 21:03 for exactly the files that the code wrote that evening: 136 files with 2,322 comparisons, and no difference. The other rows are single looks at the builds that they name. The decks with embedded files were opened on `99e134242`.

| App | Files | Result |
| --- | --- | --- |
| Word | 38 documents, 416 comparisons: text and styles, tables, numbering, page numbers that start again, contents and index, headers for first, even and odd pages, line numbers, sections, a column break, footnotes and endnotes, suggestions, captions, forms, code samples, a chart and a diagram, two files that Word itself saved as DOC and ODT, and one report as a full copy, a clean copy, a recipient copy, DOC, ODT and RTF | All 38 match, without a repair |
| PowerPoint | 12 decks, 259 comparisons: shapes, slides, styled text, aligned and grouped objects, a table, slide numbers, numbered steps, a diagram with notes and a chart, transitions, effects, and a deck in the PowerPoint 97 format that we saved as PPTX | All 12 match, without a repair |
| Excel | 86 workbooks, 1,647 comparisons: opening and saving one workbook as a full, clean and numbers-only XLSX copy and as XLS, XLSB and ODS, files that Excel itself saved as XLS, XLSB and ODS, formulas, charts, pivots with a real refresh, a protected sheet and locked tabs without trying the password, tables, sorting, filters, formats, input rules, notes, comments, links, shapes and printing | All 86 match, without a repair |
| Excel, PowerPoint and Word | 6 files with the eight chart kinds that came after the beta, 514 comparisons of kinds, titles, names, labels and numbers. On 24 December 2026, on commit `3cd08848a` | All 6 match. How the charts look was not compared |
| Excel | 11 chart workbooks whose files changed with these kinds. On 24 December 2026, on commit `3cd08848a` | All 11 match |
| Excel and Word | 1 workbook and 1 document that open with a password. Excel at 20:49 with 17 comparisons, Word at 15:01 with 11 | Both matched on 23 December. Not repeated on the final version, because no password is entered into Office automatically |
| PowerPoint | 13 decks with 106 different edits | Opened without a repair. The counts of slides, shapes, pictures, tables, charts, media, notes, comments and links are the same in PowerPoint's copy. How the slides look, and the texts and numbers in them, were not compared |
| PowerPoint | 7 decks with embedded Excel, Word and PowerPoint files | Opened without a repair, and each embedded file came back unchanged. A double click on an embedded file was not checked |
| Excel | 1 ODS workbook with dates, times, number formats, errors, and formulas with IFS, XLOOKUP and a wildcard | Opened without a repair. Values and formats right, seen by Claude in Excel for Mac 16.118. After a change to one cell, the two formulas that read it were right. In a second file, also merged cells, column widths and row heights |
| Excel | 2 copies of a workbook with a missing workbook link and a sensitivity table, one of them after the inputs of the table were deleted. Built on commit `0042f0591` | Opened without a repair. Excel keeps the formula of the table and calculates the cells that do not depend on the link |
| Word | 3 pairs of documents compared by our code, with every difference as a suggestion: an edited version, and two unrelated documents in both directions. Built on commit `e7526c2ca` | Opened without a repair. No suggestion is left after "accept all" or "reject all". "Accept all" gives the text of the second document. Formatting was not compared |
| Word | 1 clean copy of our own document with a chart to which we added style and colour parts by hand. Built on integration `2c6269ae0` | Opened without a repair, with the chart in its place. The clean copy made by the public source at `0abfedf56` does not open in Word. |
| Excel and PowerPoint | 1 clean workbook and 1 clean deck with such a chart. Built on integration `9e581a0ce` | Opened without a repair, with the chart in its place |
| Excel | 1 ODS workbook with hidden rows, a hidden column, a hidden sheet, rows hidden by a filter, and merged cells. Built with the repaired ODS writer before its commit | Opened without a repair. Everything hidden stays hidden and can be shown again, and the values are right |

### Not compared with Office

- **Eleven features.** The owner releases the beta without this comparison. [not-compared.json](coverage/evidence/not-compared.json) names each one with its reason.
- **Kept in the file, but not used by Office in our comparison.** Word did not build the contents and the index again. The replies of a discussion and a scenario stayed in the Excel file, but we did not see them on Excel's screen. Excel read the settings of a filter and did not filter again.
- **Office for Windows,** and every version other than 16.118 for Mac.

### Limits that we know

- A deck with 2 or 6 slides on each handout page, made before this version, prints 4 on a page until the number is set again.
- A copy made without a page layout shows `?` for the page numbers of references. The notes of the copy say so. When Word opens such a copy, it asks whether it may update the fields. Yes fills in the page numbers.
- A diagram that Word or PowerPoint has saved keeps all its items and texts and is shown in our editor, but `setDiagram` and `diagram` can no longer change it. They refuse and change nothing. The answer does not give the reason, and an agent that reads such a diagram does not get its texts.
- A shape that moves along a path after a click on another shape: PowerPoint knows the movement, the shape and the length. We have not checked the click itself in PowerPoint, because its scripting on the Mac cannot read it.
- A formula that reads another workbook becomes its last value when the file has no link to that workbook. The notes name the cells.
- When such a cell is out of date, the copy says `#N/A` and gives the last number in the notes. A formula that could hide this `#N/A` is left out too. If somebody types the same number over it in Excel, the upload cannot tell that from no change and keeps our formula.
- A sensitivity table whose input cells were deleted keeps its old numbers in our editor, marked as out of date. Excel shows `#REF!`.
- After "reject all" in a comparison, Word can keep one empty paragraph at the end, and a named field that only the second document has as an empty field. Pictures, notes, headers and footers that only the first document has are not in the comparison, and its notes say so.
- An ODS copy keeps values, supported formulas, number formats, merged cells, column widths and row heights. Other formatting and objects are left out, and the notes of the copy say so.
- "Hide the formula" on a protected sheet is a rule for the screen, not a secret. The file holds the formula, and agents, the SDK and downloads show it.
- Our structure check covers DOCX, XLSX and PPTX. DOC, XLS, XLSB, ODT, ODS and RTF have no such check before a download.

### Pivots in downloaded copies

Measured by exporting and reopening each case with our own code. A pivot that has rows, columns, a value, date groups or an order stays a pivot in a full XLSX copy. The kinds below do not. The full copy is refused with a message that names the pivot and the reason.

| Pivot | Full copy | Clean copy | Numbers-only copy |
| --- | --- | --- | --- |
| With a filter, a date window or a filter shared with another pivot | Refused | Values, other formulas stay | Values only |
| Shown as a running total or a share of the total | Refused | Values, other formulas stay | Values only |
| With a calculated measure | Refused | Values, other formulas stay | Values only |
| Not refreshed after its source changed | Refused | The values from before the change, and a note | The values from before the change, and a note |

- Clean and numbers-only copies, CSV, XLS, XLSB and ODS hold every pivot as plain values. The notes of the copy name each pivot. XLS, XLSB and ODS are refused while a pivot is out of date.
- Year headings of a date group are numbers in our pivot, such as 2024. Excel turns them into text when it refreshes the pivot. A formula such as `=B4=2024` on that heading is true with us and false in Excel. Measured in Excel for Mac 16.118.
- Read in the code and not measured: a pivot is also refused in the full copy when it has a pivot chart, no data rows, more than 500,000 source cells, or a field that holds both a blank and the text `(blank)`. The other kinds of "show as" take the same path as the two that we measured.

## Built in another way

The danger of these five is closed, but not in the way that the example expects.

| No. | How it is closed now |
| --- | --- |
| K02 | An edit names a series by its name or place, and the number is kept inside the chart, so nobody can hand in an old one. An undo gives back the same file with the same count, and a change that was meant for another series is refused by the conflict rule |
| K05 | `decide` is on the list for agents on purpose, because an agent may suggest an answer. Its kind stays `person_only`, the server looks at that kind at each call, and an agent can neither approve nor decline |
| K26 | The server sends all changes in one order, and a browser that misses one loads what it missed. An answer can still come first, twice or after a refusal, and the last thing typed stays visible |
| K35 | TypeScript has no type for bytes that cannot change, so the rule lets a field hold them. The state of a file and a recorded edit refuse them, and so does the top of a file |
| K45 | The grid is one picture, and its copy for screen readers is one component, so no cell draws by itself. The check names every cell whose part of the picture or of the copy changed |

## Where our numbers differ from Excel on purpose

Excel for Mac 16.118 loses digits in these calculations. We keep the mathematically right number, so a result can differ from Excel. Each example was calculated in both.

| Kind | Example | Excel | Ours |
| --- | --- | --- | --- |
| Spread of numbers near 100 trillion that differ by about 1 (AVEDEV, DEVSQ, VARA, VARPA, STDEVA, STDEVPA) | `DEVSQ(100000000000000,100000000000001,100000000000003)` | 4.666748046875 | 4.66666666666667 |
| Shape of numbers near 1E-250 or 1E250 (SKEW, SKEW.P, KURT) | `SKEW(1E-250,2E-250,3E-250,9E-250)` | #DIV/0! | 1.69638679932913 |
| Confidence with an extremely small probability (CONFIDENCE, CONFIDENCE.NORM) | `CONFIDENCE.NORM(1E-20,2,4.5)` | #NUM! | 9.33604484923406 |
| Inverse distributions with a probability next to 1 (F.INV, T.INV, BETA.INV) | `T.INV(0.999999999999999,1)` | 318564507734592 | 318309886183790 |
| A fractional power of a negative number in a power series | `SERIESSUM(-4,0.5,2,2)` | 0 | #NUM! |
| Rate of return when the first payment is 0 (XIRR) | `XIRR({0,-100,110},{40000,40100,40465})` | 0.0000000030 | 0.1 |
| A trend whose exact result is 0 (TREND) | `INDEX(TREND({1;4;9;16;25;36;49;64;81;100},{1;2;3;4;5;6;7;8;9;10}),2)` | -0.000000000000018 | 0 |

A text that would be longer than 32,767 characters is an error in both, with another word: `CONCAT(REPT("a",32767),"b")` gives `#CALC!` in Excel and `#VALUE!` here.

On 23 December 2026, `packages/checks/run/functions.mjs` compared 16,601 calls of 269 functions with Excel for Mac 16.118, both with the Mac character set. 16,598 agree; the three above are the others. "Agree" means 12 digits, and a little less for functions that search for an answer or work out loans. The other 214 functions have no call in this comparison.

Characters from 128 up depend on the computer. `CODE("€")` is 219 and `CHAR(128)` is Ä in Excel for Mac. Ours are 128 and €, the character set of Windows. In the comparison above, 57 calls of CHAR and 2 of CODE differ for this reason when we use our normal setting. Excel for Windows was not checked.

## Word files after one small edit

On 23 December 2026, `packages/checks/run/document-losses.mjs` tried 813 Word files: 812 public samples and one of ours. It made one edit at a time (new words, bold, a comment or a new paragraph), saved, opened the result again and took the edit back. It compared every part of the file that the edit had no reason to change.

- **Result:** 788 files were opened and compared, with 3,414 saves and 2,626 edits taken back. One real loss was found and repaired: a change to one comment dropped the likes and exact times of all other Word comments.
- **Refused with a reason, 23 files:** 13 are broken archives, 5 are locked with a password, and 5 are malformed or not Word files. In 11 of the opened files, Word protection stopped the edits.
- **Differences that remain, 55 files:** each kind was looked at and is in one of the two lists below.
- **Not compared, 2 files:** one is a Word 97 file under another name. The other, `bug65649.docx`, went past the 2 GB limit of this check.
- **Very long documents:** `bug65649.docx` is 475 KB but holds 12.6 MB of text XML. A server with its normal limits (2,048 MB and 60 seconds for one file) opened it in 9 seconds, then changed it and made Word copies. Its file worker used up to 1,240 MB. The server itself grew from about 190 to 600 MB when the file was changed. Another person kept editing a small document, and the slowest of those edits took 1.7 seconds. A file that needs more than the limit is refused with a reason.

These changes happen on purpose and do not count as a loss:

- The page numbers in a table of contents are worked out again after an edit, and also after it is taken back. Headings may keep a hidden bookmark that a contents line needs.
- Pictures, headers and footers that nothing in the document uses are left out when it is saved after an edit.
- New words in place of the whole text of a link, a field or a word with its pronunciation replace that object too.
- A new paragraph at the end takes the place of an empty last paragraph.
- Two comments with the same number get different numbers, and a reply gets its own marks in the text.
- A file in the strict form of the standard is saved in the usual form. An empty list of glossary entries is left out.

What stays open:

- Typing in a file that has Track Changes switched on is saved without marks. The editor, the answers for agents and a changed Word download all say so, and the setting stays in the file. "Suggest a change" makes a marked change.
- Eight samples from a test version of Word 2013 use an old name for the records of replies. Their replies appear as separate comments, and a change to any comment saves them that way. Released versions of Word do not use this name.

## Known limits

- When a person joins a group or an organisation in Agent Access, nobody is asked here about values from other files. The new member can then open every file that the group can open, also one with a value from a file that they may not open. Sharing a file or a workspace does ask.
- A workbook with more than about 1.5 million numbers, 240,000 simple formulas or 750,000 short texts cannot be changed on a server, whatever its memory is. It can be shared or moved only while it is as it was uploaded: a copy, or a file that was changed here, can hold something from another file, and the server cannot look into it to ask. `packages/checks/src/server/too-large-files.test.ts` checks this, and that the file comes back from the bin.
- Somebody who may only view a workbook can read up to about 2 million cells of it. With 3 million, the server refuses the cells, because it makes a second workbook without the parts that a viewer may not see. An editor can read them.
- A DATE or TIME field in a document prints the date that was saved last, not the date of today, and no note says so. Update the fields to change it.
- A workbook with formulas of an Excel add-in, such as FactSet, can download with `#N/A` where a number may depend on an old add-in result, even where the editor still shows that number, and the list before the download names each of these cells.
- Excel cannot load some formulas that other programs write. A copy holds the last number instead and names the cell. If a cell that such a formula reads changes, the copy says `#N/A` and gives the last number in a note. If such a formula fills several cells by itself, only its first number stays after an inserted row or a changed input.
- Very long tables in a document are slow. In a table with 4,000 rows and 12,000 cells, shading all cells took 7.8 seconds and replacing text in them took 4.1 seconds on the Mac that we test on, with an earlier build. Speed was not measured on this version.
- In our own app, scripts and other page files count towards the requests that the server allows in a minute: 600 for one sign-in, 20,000 for one organisation, and 3,000 for one network address where nobody is signed in yet. With an empty browser cache, opening a spreadsheet took 43 requests, a document 45, a deck 45 and the sign-in page 19. So the limit is reached at about 13 such openings by one person in a minute, 440 in one organisation, or 150 first visits to the sign-in page from one office network. The page then says that a part did not arrive and offers to try again. Browsers keep these files, so this is likely only just after a new release.
- Old Word files (DOC) have limits, so that one file cannot hold up the server. A file that repeats its parts far too often is refused, also when nobody meant harm. Fields inside more than 100 other fields stay as plain text, and a text box or shape that the file uses twice appears once.
- Endnotes can stand at the end of the document or at the end of each section. Word knows only one place for the whole document. When the sections of a document differ, the DOCX follows the first section with endnotes, and the notes of the download say so. A copy as DOC always puts all endnotes at the end of the document.
- A slot such as `{{Client}}` in a text box is not filled by a mail merge. The merge names the slot and does not start, so no letter goes out with it. `populate` with `requireAll` does not name braces that it cannot fill, such as `{{First Name}}`.
- A signature check says that parts were left out whenever the signer did not list every part, also when the listed parts are sound. It compares the IDs and types of links with exact upper and lower case. The standard ignores case, so it can call a rare sound file changed. We tried 12 files that other programs signed.
- When a checked paste is refused, the message lists every cell that fails. For 4,000 cells it has about 55,000 characters.
- A Word file with a damaged chart opens, but there is no clean copy of it. The message names the damaged part. The full copy and the file as it was uploaded can still be downloaded.
- OpenDocument files have limits, so that a small file cannot make a huge one. An ODT is refused when it holds more than 30,000 lists, or when its repeated table rows and cells hold more than 200,000 items together. An ODS is refused when more than 2 million rows and columns have their own size or are hidden, or when its merged cells cover more than 4 million columns together.
- A small file can still hold a million tabs or marks, because repeated text shrinks well in a ZIP file. This is so for DOCX and ODT. The server stops the worker that reads it when it reaches its memory limit, refuses the file and goes on, which took 3 to 10 seconds. One person gets one of the two workers at a time, so other people go on working. Two people of one organisation who do this together can hold both workers: everybody else then waits for their turn, up to 16 seconds in one measurement, and when more than 20 files of the organisation are waiting, its people are asked to try again in a minute.
- The words of a text box are missing from ODT copies and clean Word copies when a trial version of Office from 2008 wrote the box, or when the box has element names that the format does not have. We found one public file of each kind. The ODT copy says that drawings were left out, but not that there were words in them.
- Speaker notes are in no clean copy of a deck, also when an editor downloads it. The full copy has them.
- PowerPoint 2007 stores no picture of a diagram (SmartArt) in the file, and later files can have an empty one. The app then shows a frame with a note in its place. A clean copy has the text of all items of such a diagram, also of items that PowerPoint may not show, and the notes of the download say so. This includes people who may only view the deck, who cannot see this text in the app.
- The app does not draw a formula in the text of a slide and says so. The full and the clean copy keep it.
- Small readings above East Asian characters (phonetic guides) are left out of ODT copies, and the copy says so.
- A table keeps the width it was made with. In a narrower column, such as in a section with two columns, it runs over the edge and its last columns can be cut off on the page. Word may do the same, not checked.
- A table of contents is put below the paragraph with the caret, also when the caret stands in front of the first letter.
- Decks and Sheets show that typed text was not saved only after the person has left the text box or the cell. Decks has no buttons to type the words again or to copy them; the person has to select them in the question.
- When a connector in a deck is attached in a way that is not possible, `setPosition` answers with the refusal `invalid`. The published list of its refusals does not name `invalid` yet, so an agent that knows only the list does not expect it. Nothing is changed in the deck.
- After a document, workbook or deck is renamed, a full copy still has the title property that the uploaded file had. Word, Excel and PowerPoint show it under the properties of the file. Clean copies have the current title.
- Each letter of a mail merge has the current title of its template in its properties. Give the template a title that the people who get the letters may read.
- When a row or column is inserted between a closed group and its button, and the workbook is then downloaded as XLSX and uploaded again, the closed rows or columns count as hidden by hand. "Unhide" shows them, the button of the group does not. Nothing in them is lost. Files on the server keep the group.
- When more bytes arrive in an upload than were announced, the refusal rounds the announced size up to whole megabytes. For a tiny file it says "This is larger than 1 MB", although the file is far smaller. The app announces the right size, so this concerns programs that upload.
- Somebody who may edit a file that was shared with them from another person's "My files" cannot rename it. The title looks as if they could, and the refusal says "There is nothing with this ID, or you may not open it", although they have the file open. The owner can rename it.
- An agent can see the fields for joining and splitting PDFs even when the server has PDF editing turned off. Their descriptions say "Preview, may change". Such a request is refused with a message.
- Some rare ordinary formulas in XLS and XLSB files from Excel give another result here once they are calculated again, because we take the whole range where Excel takes one cell. Of 179 formulas that we tried, 5 differ: `SUM(ROW(B2:B9))`, `SUM(+B2:B9)`, `SUMPRODUCT(IF(A1:A6="x",B1:B6,0))`, `SUMPRODUCT(INDEX(B1:B6,ROW(B1:B3)))` and `SUMPRODUCT(VLOOKUP(E2:E3,E1:F4,2,FALSE))`. Right after opening they show the number that Excel saved.
- A few rare formulas give another result here than in Excel. `SUM(INDEX(B1>10,0,1))` counts a true value as 1, where Excel takes 0. `DSUM` and its family show `#VALUE!` for criteria whose heading is not in the table, where Excel counts all rows. About 45 older functions, such as `ERF`, `DELTA`, `CONVERT` and `DEC2BIN`, give a list for a whole range, where Excel gives `#VALUE!`. `ISPMT`, `PDURATION` and `HYPGEOM.DIST` show an error for a list, where Excel gives numbers. The trick that adds up only the visible rows of a filtered list, `SUMPRODUCT(SUBTOTAL(9,OFFSET(B1,ROW(B1:B6)-ROW(B1),0)),C1:C6)`, shows `#VALUE!` here. Downloaded files hold the formulas unchanged, so Excel shows its own result after calculating again.
- The TypeScript types of some edits ask for fields that the program fills in by itself, such as `where` in `addSlide`. The descriptions for agents and the checks at run time treat them as optional.
- When somebody leaves a very large organisation, their name disappears from the lists here only after they have tried to come in again. They cannot open anything from the moment they leave.
- When an agent sends a `request` that belongs to somebody else, the answer says to leave it out. For an edit that is wrong, because an edit needs one. Fetch the file again and send the `request` that comes with it.

## Four rare faults of charts on cells

The random run of 30 December 2026 found them among 300 chains. They are as old as 0.1.0-beta.11 or older. The random run counts them as known only in these four chains and in one of the next night, `chart-office --seed 3640131`, with the third fault (`packages/checks/src/long-runs/known-faults.ts`), so the same fault in another chain still fails it. The last two need the public workbooks in `reference/`.

- A label can stand on the wrong category after a chart gets new data. A label was set by hand on the point West, new cells were written with the categories in another order, and the chart was then pointed at them. Play it with `bun --no-env-file --no-install packages/checks/run/long.mjs chart-uploaded-sheet --seed 3630054 --length 8 --only 2,4,5`.
- When one person deletes all the cells of a chart and another changes its axis at the same moment, the numbers that the file keeps for the chart depend on who was first. The chart has lost its cells in both cases. Play it with `bun --no-env-file --no-install packages/checks/run/long.mjs chart-uploaded-sheet --seed 3630133 --length 8 --only 3,4`.
- Undo of a changed order of series can leave a different saved number in a chart that Excel made, where the saved number did not fit the cell. The cell is right. Play it with `bun --no-env-file --no-install packages/checks/run/long.mjs chart-office --seed 3630051 --length 30 --only 27`.
- Undo of a changed axis can leave the name of one of our XML namespaces in a chart that Excel made. Nothing uses it. Play it with `bun --no-env-file --no-install packages/checks/run/long.mjs chart-office --seed 3630137 --length 30 --only 19`.

The random run of 1 January 2027 found three faults, two of them again, and the released 0.4.0 has them too. It does not count these chains as known.

- A label that was set by hand on the point South stood on East after new cells were written with the categories in another order and the chart was pointed at them. This is the first fault above. In this chain one person also removed another series while somebody else coloured a point in it. Play it with `bun --no-env-file --no-install packages/checks/run/long.mjs chart-uploaded-sheet --seed 3650110 --length 8 --only 0,1,7`, or with `chart-office --seed 3650110 --length 30 --only 0,1,7`.
- Undo of a changed chart style can leave traces in a chart that Excel made: our XML namespace with a short note of ours, and new inner numbers for the two axes, the same in every place that names them. This is the fourth fault above. Play it with `chart-office --seed 3650073 --length 30 --only 21`.
- When a chart on a slide becomes a treemap and this is undone, the slide names an XML namespace beside the chart and no longer at its top. Both mean the same, so nobody sees a difference. Play it with `chart-deck --seed 3650001 --length 12 --only 0,2,6`, `--seed 3650009 --length 12 --only 2,6,10` or `--seed 3650069 --length 12 --only 6,9`.

## A rare fault in a table of contents

The random run of 31 December 2026 found this in one of 2,000 chains of documents, and knows it only in that chain. It is as old as 0.1.0-beta.11 or older. When one person makes the style Normal a heading and another gives a paragraph the style Title at the same moment, one paragraph of the table of contents gets another inner name, depending on who was first. Its words, look and link are the same. Play it with `bun --no-env-file --no-install packages/checks/run/long.mjs doc-two-contents --seed 3640096 --length 8 --only 4`.

## Work left on the release proof

- Breaking 82 of the 743 functions in the catalogue made none of the tests that we tried fail. [catalogue-gaps.md](coverage/catalogue-gaps.md) lists them.
- For 0.1.0-beta.1 the full test run was on 0cfaf8717, not on the released commit. For 0.1.0-beta.2 every test that GitHub can run ran on the pull request of the release. `bun run ready beta` does not read those reports yet.
- [narrowed-schemas.json](coverage/evidence/narrowed-schemas.json) lists what was removed or narrowed since the last public version. A list of all added fields is still to be made.
- Speed has to be measured again.
- Going back to the published version 6fc28da98 was tried with 23 small files, each made with one of the new edits: 20 did not open in the old version, and after updating again all 23 opened. The other 20 new edits were not tried this way.
- [remaining-work.md](remaining-work.md) lists all work that is left after the beta.

## Typing that meets another change

A typed change is checked against the paragraph as it was when the person began. If another change to the same paragraph is saved first, the typed change is refused, even when the words would still fit. The editor then shows the whole typed text. In Documents the person can type it again or copy it, in Sheets type it again, and in Decks copy it from the question. Decks and Sheets ask once the person has left the text box or the cell.

- This also happens with the person's own insert when the server has to do it, such as a date or a number from a spreadsheet, because it does not wait in the same line as typed changes. The two dialogs that add these stay open until the server has answered, so nobody can type in between.
- It also happens when an agent changes a paragraph just before the first key. The paragraph is held for the person only from that key on.

`packages/checks/src/beside-chat/typing-meets-change.test.ts` checks that the words are kept.
