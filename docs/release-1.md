# Version 1: what is in it

**This is a draft. Version 1 is not released.** It will be released as a beta. There is no version number, tag or date for it yet. The facts come from the code, the tests and [status.md](status.md) as they stood on 23 December 2026. Other work on Sheets, Documents and Decks was still going on that day. Check every line again before a release.

**Beta.** Spreadsheets, documents and slide decks work and are tested here, but not every feature has been compared with Microsoft Office. Keep the original of every file that matters.

Version 1 is **Sheets, Documents and Decks**. People and agents work on the same files. Boards, Contact tables, PDF editing and the Office add-ins come along as previews.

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
| Cells | Typing, filling, sorting, filtering, finding and replacing, merging, splitting text, limits on input, notes and comments |
| Look | Fonts, fills, borders, number formats, conditional formats, groups, frozen panes, page setup |
| Formulas | 483 functions, array formulas, named functions, circular references when the file turns them on, goal seek, scenarios and sensitivity tables |
| Data | Tables, pivot tables with slicers and drill-down, links to other workbooks |
| Drawings | Charts, sparklines, shapes, and pictures over the cells or inside one |
| Protection | Protected sheets and workbooks, and rules for ranges |
| Files | Opens XLSX, XLSM, XLTX, XLSB, XLS, ODS, CSV and TSV. Saves as an Excel file, XLSB, XLS, ODS, CSV, TSV and PDF. A copy in another format can lose things, and the download says what |

A workbook, document or deck with a password can be opened and saved by an app that uses the SDK directly. The app asks for the password itself. Our server and agents cannot do this.

## Documents

| Part | Works here |
| --- | --- |
| Text | Headings and named styles, lists and tasks, links, equations, code samples, spelling suggestions, finding and replacing |
| Pages | Sections, columns of the same or different widths, headers, footers, page and line numbers, page breaks, watermarks |
| Tables and pictures | Tables with merged and nested cells, pictures, drawings, diagrams, charts, and a table that stays linked to a spreadsheet |
| References | Table of contents, bookmarks, captions, cross-references, footnotes, endnotes, sources and a subject index |
| Review | Comments. Tracked changes in a file can be accepted or rejected, and simple text changes can be suggested as tracked changes |
| Reuse | Templates with named slots, a Word file for each of up to 500 recipients in one ZIP, reusable parts, Word fields, and forms in which only some fields can be filled |
| Files | Opens DOCX, DOCM, DOTX, DOTM, DOC and ODT. Saves as a Word file, DOC, ODT, RTF, HTML and PDF. A PDF can hold only chosen pages. A copy in another format can lose things, and the download says what |

## Decks

| Part | Works here |
| --- | --- |
| Slides | Adding from the deck's own layouts, copying, ordering, hiding, sections, slide size, backgrounds, themes and master text |
| Objects | Text, shapes, freehand lines, tables, pictures, diagrams, charts and bridges, embedded Word, Excel and PowerPoint files, grouping and aligning |
| Movement | Transitions, builds, motion paths and morph |
| Sound and video | Adding and trimming clips, and recording narration after the person agrees |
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
| **Boards** | In the workspace a board has no comments panel, and it downloads only as PowerPoint slides |
| **Contact tables** | In the workspace they have no comments panel. They open and download only as a `.records` file |
| **PDF editing** | In our check of 401 ordinary PDFs, 342 opened, and none of those could be displayed, searched or edited, because compressed page content is not supported |
| **Excel and PowerPoint add-ins** | They run only as a local development pane, and installing the package does not add them to Office |

The previews are marked in the workspace, in what agents read, in `GET /v1/description` and in the packages `@office/board`, `@office/table`, `@office/pdf` and `@office/office-addins`. A server has Boards, Contact tables and PDF editing only if its owner turns them on.

## Still being built

These belong to Sheets, Documents or Decks. This draft was checked against revision `a450287e2`, where we found no test that shows them. Move a line up only when its tests pass on the release candidate.

- **Sheets:** removing duplicates from only the chosen columns. Here it removes the whole row, and we refuse when that would touch cells outside the choice. Excel closes up the chosen columns.
- **Documents:** a screen that compares two documents. An app can already compare them through the SDK.
- **Decks:** export as a film.

## Left out of version 1

- **Macros.** They stay in the file and never run. A workbook with macros cannot have rows, columns or sheets added or removed.
- **A hosted service.** You run the server yourself.
- **Payment.** Plans exist in the code, but no payment company is connected.
- **Letters.** The server sends no email.
- **Use inside other chat apps.** We have not tried it in any app but our own example.
- **Automatic bug fixing.** The tools exist, but the drill with real agents has not been done.
- **Packages on npm.** You build them from the source.
- **Sharing between organisations,** and sites.
- **A dark look, and other languages than English** in the workspace.

## Known limits

- **Office has not confirmed most of it.** Excel, Word and PowerPoint for Mac opened a few sample files. In the last customer check, 71 of the 241 original capabilities still needed a comparison with real Office, and 84 still needed the owner's review.
- **Some files do not open.** In the last public set, 463 of 496 workbooks, 695 of 718 documents and 345 of 362 decks opened.
- **Some results differ from Excel.** In the last broad comparison, 222 of 15,756 calls disagreed. Check important numbers.
- **Pages can break in other places than in Word.** Page numbers in a table of contents come from our own layout.
- **Files with a password** are refused by the server and for agents.
- **A workbook with formulas of an Excel add-in,** such as FactSet, can download with `#N/A` where a number may depend on an old add-in result, even where the editor still shows that number, and the list before the download names each of these cells.
- **A formula that reads another workbook** is left out of a download, and the download says so.
- **Track Changes** does not mark what you type here, even when it is switched on in the Word file. We say so in the editor and with the download. Use "Suggest a change" for a change that a reviewer should see marked.
- **Text boxes** in an uploaded document cannot be edited.
- **Chinese, Japanese and Korean text** is kept, but we bring no font for it.
- **Sheets that run from right to left** are drawn from left to right.
- **Page breaks of a sheet** are only shown in the editor, and set through the SDK or an agent. The View menu shows the breaks and print areas that were set, not where a full page ends by itself.
- **Some sheet commands say nothing when there is nothing to do:** ungrouping without a group, freezing at A1, cleaning up spaces, and changing the `$` in references.
- **Hidden slides and rows are not secret.** Viewers can receive or find them.
- **Not tried:** Windows, Safari, Firefox, touch, screen readers and real internet traffic.
- **Speed** missed its own targets in some runs. [status.md](status.md#where-it-does-not-reach-its-own-limits) has the numbers. Large private models of ours open in 2 to 10 seconds in the engine, measured once each, without the server and the browser.

Keep the original of every file you upload.
