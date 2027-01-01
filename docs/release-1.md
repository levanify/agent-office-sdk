# Version 1: what is in it

This page says what 0.4.0 has. The facts come from the code and the tests as they stood on 23 December 2026, with the eight chart kinds, the repairs of 24 December, the new PDF editor, the move of accounts to Agent Access and the work on large financial models of 25 to 27 December added. The [guide](guide/run-it.md) says how to install it.

Spreadsheets, documents and slide decks work and are tested here, but not every feature has been compared with Microsoft Office. Keep the original of every file that matters.

Version 1 is **Sheets, Documents and Decks**. People and agents work on the same files. PDF editing and the Office add-ins come along as previews.

"Works here" below means that it is built and has tests in this repository. It does not mean that Excel, Word or PowerPoint has confirmed the result. See [known limits](#known-limits).

## For all three

- Open Office files, edit them and save them as Office files again. Export to PDF and to pictures.
- Work on one file at the same time. If two people change the same number, a person decides.
- Comments, history, going back to an older version, undo, and drafts that are merged later.
- Folders, search, sharing and a bin.
- Numbers in one file that follow a cell in a spreadsheet, and a trail from a number back to its source.
- The same actions for agents over MCP and HTTP. Sharing and deleting wait for a person.
- React parts that show the editors beside a chat, and SDK sessions that need no server.

PDF export of a sheet, document or deck is part of version 1 and is not a preview.

## Sheets

| Part | Works here |
| --- | --- |
| Cells | Typing, filling, sorting, filtering also by a typed date, finding and replacing, merging, splitting text, limits on input, tick boxes in cells, notes and comments |
| Look | Fonts, fills, borders, number formats, conditional formats, groups, frozen panes, page setup |
| Formulas | 491 functions, array formulas, named functions, circular references when the file turns them on, goal seek, scenarios and sensitivity tables. Checks of a financial model for balance, cash, signs and uneven rows. The View menu shows formulas in place of results |
| Reports | A form that is built from the names in the workbook. It changes 1 to 64 inputs, shows the new results first and then writes them as one change with one undo. It keeps no recipes and has no schedule |
| Data | Tables, pivot tables with slicers and drill-down, links to other workbooks |
| Drawings | Charts, among them radar, gauge, candlestick, funnel, treemap and sunburst, sparklines, shapes, and pictures over the cells or inside one |
| Protection | Protected sheets and workbooks, and rules for ranges |
| Macros and add-ins | A workbook keeps its macros, which never run. An agent can list and read them, and is told when an edit moves cells that they use. Formulas of Bloomberg, Capital IQ, FactSet and LSEG keep their last value, and take new values without losing the formula |
| Files | Opens XLSX, XLSM, XLTX, XLSB, XLS, ODS, CSV and TSV. Saves as an Excel file, XLSB, XLS, ODS, CSV, TSV and PDF. Hidden rows, columns and sheets stay hidden in ODS. A copy in another format can lose things, and the download says what |

**Passwords.** A person can upload a workbook, document or deck that is locked with a password, and download an Excel, Word or PowerPoint file with one. The app asks for the password. An agent cannot give one, and passes on the address of the page where the person types it. After the upload the file on the server is no longer locked. Apps that use the SDK directly can open and save such files too.

## Documents

| Part | Works here |
| --- | --- |
| Text | Headings and named styles, lists and tasks, links, equations, code samples, spelling suggestions, finding and replacing |
| Pages | Sections, columns of the same or different widths, headers, footers, page and line numbers, page breaks, watermarks |
| Tables and pictures | Tables with merged and nested cells, pictures, drawings, diagrams, charts, and a table that stays linked to a spreadsheet |
| References | Table of contents, bookmarks, captions, cross-references, footnotes, endnotes, sources and a subject index |
| Review | Comments. Tracked changes in a file can be accepted or rejected, and simple text changes can be suggested as tracked changes. Two separate documents can be compared, and the result is a new document with the differences as tracked changes |
| Reuse | Templates with named slots, a Word file for each of up to 500 recipients in one ZIP, reusable parts, Word fields, and forms in which only some fields can be filled |
| Files | Opens DOCX, DOCM, DOTX, DOTM, DOC and ODT. Saves as a Word file, DOC, ODT, RTF, HTML and PDF. A PDF can hold only chosen pages. A copy in another format can lose things, and the download says what |

## Decks

| Part | Works here |
| --- | --- |
| Slides | Adding from the deck's own layouts, copying, ordering, hiding, sections, slide size, backgrounds, themes and master text |
| Objects | Text, shapes, freehand lines, tables, pictures, diagrams, charts and bridges, embedded Word, Excel and PowerPoint files, grouping and aligning |
| Movement | Transitions, builds, motion paths and morph |
| Sound and video | Adding and trimming clips, and recording narration after the person agrees |
| Movies | Saving a deck as an MP4 file of up to 30 minutes, with its transitions, builds and automatic sound. The browser makes it, an agent cannot. Tried in Chrome only |
| Presenting | Presenter and audience windows, speaker notes, pointer and ink |
| Accessibility | Descriptions of objects, and an order in which a screen reader reads them |
| Files | Opens PPTX, POTX, PPSX, PPTM, POTM, PPSM and [old PPT files](#old-powerpoint-files). Saves as a PowerPoint file, PDF and pictures. A PDF can jump between slides. Handouts and speaker pages can be printed to PDF, and speaker pages keep the look of the deck's own notes |

### Old PowerPoint files

A PPT file from PowerPoint 97 to 2003 becomes a new deck. The PPT file itself stays as it was, and the deck downloads as PPTX, not as PPT. After the upload, a message names what was lost.

| What happens | To what |
| --- | --- |
| **Kept** | Slides in their order and size, hidden slides, automatic advance times, shapes, lines, groups, text with its look, bullets, links to web pages and e-mail addresses, pictures, master backgrounds and drawings, descriptions of shapes and pictures |
| **Simpler** | Embedded objects and charts become pictures. Tables become groups of boxes and lines. Speaker notes become plain text. A shape that PPTX does not have becomes a rectangle |
| **Left out** | Animations and transitions, sounds and films, macros, comments, links to slides, files and programs, shadows and 3-D looks, and pictures that cannot be read, such as those in old Macintosh formats |

The message does not mention tables and the look of speaker notes. Check those yourself.

These files do not open, and the message says why: files with a password, files from PowerPoint 95 or older, and damaged files. A file that was saved for PowerPoint 95 and 97 together does open. Of 147 public test files, 114 open. Of the other 33, 5 have a password, 2 are from PowerPoint 95 or older, and 26 are damaged. Most of the damaged ones were made to break programs.

## Preview

Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet.

| Preview | Known limits |
| --- | --- |
| **PDF editing** | In our check of 400 ordinary PDFs, all opened and their first page was displayed, and 48 of 50 trial changes to a line of text worked. Scanned pages have no text to edit. Text in Chinese, Thai, Hindi, Hebrew and some other scripts can often not be changed. Changing a signed PDF makes its signature invalid. Watermarks, page numbers, Bates numbers and layers work only in simple PDFs |
| **Excel and PowerPoint add-ins** | They run only as a local development pane, and installing the package does not add them to Office |

The previews are marked in the workspace, in what agents read, in `GET /v1/description` and in the packages `@office/pdf` and `@office/office-addins`. A server has PDF editing only if its owner turns it on.

Boards and tables are not part of this project any more. They are two projects of their own: [Agent Whiteboard SDK](https://github.com/levanify/agent-whiteboard-sdk) and [Agent Tables SDK](https://github.com/levanify/agent-tables-sdk).

## Left out of version 1

- **Running macros.** They stay in the file and never run. Rows and columns can be inserted and removed around buttons and form controls, which move with their cells. An embedded object or an old macro sheet still prevents it, and we say so when somebody tries.
- **Removing duplicates from only the chosen columns.** Here it removes the whole row, and we refuse when that would touch cells outside the choice. Excel closes up the chosen columns.
- **Saved report recipes and reports on a schedule.**
- **A hosted service.** You run the server yourself.
- **Payment.** Plans exist in the code, but no payment company is connected.
- **Letters.** The server sends no email.
- **Use inside other chat apps.** We have not tried it in any app but our own example.
- **Automatic bug fixing.** The tools exist, but the drill with real agents has not been done.
- **Packages on npm.** You install them from the archives of the release or build them from the source.
- **Sharing between organisations,** and sites.
- **A dark look, and other languages than English** in the workspace.

## Known limits

- **Office has not confirmed most of it.** Excel, Word and PowerPoint for Mac 16.118 opened our test files without a repair, and what we compared in them matched. [known-gaps.md](known-gaps.md#what-real-office-has-opened-and-compared) lists the files, what was compared and what was not. Most of this ran on earlier commits of 23 December. Office for Windows was not tried.
- **80 of these files have other bytes now.** Since 25 December we pack files in another way. In 69 of them every part is the same, in 10 workbooks only names of XML vocabularies were added at the top of a part, and one workbook that came from an old .xls file keeps its own colours and fonts. Office has not opened the new bytes.
- **Eleven features were not compared with Office.** They are five kinds of pivot table (ranks, running totals and shares of the total, shared slicers, date windows, calculated measures, charts that follow a pivot), the password of a protected sheet, workbooks and Word documents that open with a password, macros kept in a workbook, macros and controls kept in a slide deck, and usage rights for a slide deck. They passed our own tests. [not-compared.json](coverage/evidence/not-compared.json) gives the reason for each.
- **Not every proof is there.** This version needs a test that passes for each feature. Office was checked only where it matters most, and speed was not measured on this version. [beta-proof.json](coverage/beta-proof.json) lists what each feature does without, and why. 14 parts, among them watched cells, the slide jump menu and reusable text blocks, are built and tested but share their record of proof with another feature. The stricter check for a release to customers has not passed.
- **Some files do not open.** In our public test files on 20 December, 463 of 496 workbooks, 695 of 718 documents and 345 of 362 decks opened.
- **Some results differ from Excel.** On 23 December we compared 16,601 calls of 269 functions with Excel for Mac, and 3 of them differ. This was with the character set of the Mac. With our normal setting, which is that of Windows, 59 more calls of CHAR and CODE differ. 214 functions have no call in this comparison. [known-gaps.md](known-gaps.md#where-our-numbers-differ-from-excel-on-purpose) has examples. Check important numbers.
- **Large workbooks have a new engine.** Workbooks with 1,000 formulas or more are calculated on the server by an engine in Rust. In 101 financial models it adds no difference from Excel that our usual engine does not have. In loops the last digits can differ between the two. `OFFICE_RUST_ENGINE=off` turns it off. [The calculation engine](guide/run-it.md#the-calculation-engine) has the rest.
- **Some pivot tables cannot leave as Excel pivots.** A pivot with a filter, a slicer, a date window, a running total or a calculated measure works here, but the full Excel copy is refused and names the pivot. The clean copy and the numbers-only copy hold its values instead. These kinds have not been compared with Excel. [known-gaps.md](known-gaps.md#pivots-in-downloaded-copies) has the table.
- **Very large workbooks need more memory.** The limit is about 3.4 million numbers or 760,000 formulas on a server with 4 GB. `OFFICE_WORKER_MEMORY` raises it. A larger one can be downloaded as it was uploaded. [Memory and large files](guide/run-it.md#memory-and-large-files) has the rest.
- **A chart label can land on the wrong category.** You set a label or colour on one point by hand, then give the chart new cells in which the categories stand in another order. The label can then stand on another category, beside a number that it was not written for. Look at such labels again after you change the data of a chart. [known-gaps.md](known-gaps.md#four-rare-faults-of-charts-on-cells) has the steps.
- **Undo of some chart changes leaves traces in the file.** After undoing a change of the style or axis of a chart that Excel made, or a change to a treemap on a slide, the file can keep a short note of ours, other inner numbers for the axes, or an XML namespace in another place. In the four charts that we compared, the numbers and the look that the file gives the chart were the same.
- **Stopping the server cuts answers off.** A change that is running at that moment is saved, but whoever sent it loses the connection. Sent again with the same `changeId`, it is answered as done and not done twice. With a new `changeId` it is done twice.
- **A token of your app is good until its time is over.** This is about people who come from your own app, with `HOST_APP_SECRET`. Whoever still has such a token can use it until then, also after the person signed out. An administrator whom your app has made an ordinary member stays one in Office for as long. The longest time is one hour, and your app can choose a shorter one.
- **A new workspace can come twice.** If the connection breaks after the server has made the workspace and before its answer begins, the page asks again and a second one with the same name can appear. The same happens after an answer 502, 503 or 504, and when an answer begins and then stands still for two minutes. Nothing is lost.
- **A file that needs too much memory or time is refused.** One that ran out of memory is tried once more at most, so that other people can go on.
- **Pages can break in other places than in Word.** Page numbers in a table of contents come from our own layout. Where the screen shows a document without pages, a new table of contents lists only the titles.
- **No locked presentation** has been opened in PowerPoint, and no Word file that our server locked has been opened in Word.
- **A comparison of two documents** marks changed words, not changed formatting. Pictures, notes, headers and footers that only the first document has are left out, and its notes say so.
- **A movie** has not been compared with one from PowerPoint. Clips and paths that wait for a click stay still in it.
- **A workbook with formulas of an Excel add-in,** such as FactSet, can download with `#N/A` where a number may depend on an old add-in result, even where the editor still shows that number, and the list before the download names each of these cells.
- **A formula that reads another workbook** stays in an Excel copy only while the file has its link to that workbook and the number is up to date. Otherwise the last number or `#N/A` stands in its place, and the download names the cell.
- **Track Changes** does not mark what you type here, even when it is switched on in the Word file. We say so in the editor and with the download. Use "Suggest a change" for a change that a reviewer should see marked.
- **Text boxes** in an uploaded document can be edited only when they are plain and all their text has the same look. The others stay as they are.
- **Chinese, Japanese and Korean text** is kept, but we bring no font for it.
- **Sheets that run from right to left** are drawn from left to right.
- **Page breaks of a sheet** are only shown in the editor, and set through the SDK or an agent. The View menu shows the breaks and print areas that were set, not where a full page ends by itself.
- **Some sheet commands say nothing when there is nothing to do:** ungrouping without a group, freezing at A1, cleaning up spaces, and changing the `$` in references.
- **Hidden slides and rows are not secret.** Viewers can receive or find them.
- **Not tried:** Windows, Safari, Firefox, touch, screen readers and real internet traffic.
- **Speed was not measured on this version.** Earlier builds missed some of our targets. [status.md](status.md#where-it-does-not-reach-its-own-limits) has the older numbers.

Keep the original of every file you upload.
