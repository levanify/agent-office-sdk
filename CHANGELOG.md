# Changelog

## Unreleased

Office runs on [Node](https://nodejs.org) 26 now, in place of Bun. Files, databases, settings, addresses and answers stay as they were.

### Breaking

- The packages and the tools need Node 26 or newer, and no longer run on Bun. Install them with npm: take `bun` out of the `engines` of your `package.json`, run `npm install --ignore-scripts`, and start your program with `node`. The `overrides` stay as they are.
- `office-server` and `office-tools` have Node inside, and no Bun. The server starts with `node server/serve.js`. There is no program `/app/office-server` any more. An installation that uses our `compose.yaml` takes the new one, as with every update.

### Changed

- A file worker gets three quarters of `OFFICE_WORKER_MEMORY` for its objects. The limit on the whole worker stays as it was.
- The server uses `pg` for the database and Node's own web server with `ws`, in place of the ones of Bun. Addresses, limits and answers stay as they were.
- The news about access needs one connection to the database where it needed two. With `OFFICE_DATABASE_CONNECTIONS`, the app gets the one that is free now.

### Fixed

- In Chrome, "Whole words" found a word right behind a letter like 𝒙, though the two are one word. It no longer does.
- A page that answered without reading a large form left the rest of the form in the connection, and the next request on that connection got no answer. The server reads the rest away now.

## 0.5.0

Office is built with [Effect](https://effect.website) now. Files, databases, settings and `@office/core` stay as they were, and so do the HTTP and MCP tools, apart from a few rare addresses and answers that are named below. Update Agent Access to 0.5.1 first, and then start this version with the same database. If your program calls `createServer` or `startServer`, read the breaking changes.

### Breaking

- `morePages` is a list. Each page has a `method`, a `path` and an `answer`, which takes the `Request` and the address of the caller and gives a `Response`. Before, it was a function that got a Hono app: write `[{ method: 'GET', path: '/hello', answer: () => new Response('Hello') }]` in place of `(app) => app.get('/hello', (c) => c.text('Hello'))`.
- `office.http` is no Hono app any more. It has `fetch(request, { peerAddress })`, `request(path, init)` and the list `routes`.
- `office.listen` gives `pendingRequests` and `pendingWebSockets` as before, but no other parts of the server of Bun.
- `office.keeper` has only `openFiles` and `tidy`. The classes `Keeper`, `Database`, `LicenceWatch` and `Settings` are in `@office/server/effect` and are no longer in `@office/server`.
- Schemas are written with Effect's `Schema`. A program that called `parse` or `safeParse` on a schema of `@office/core` calls `readAs(schema, value)`.
- A program that hands us a schema hands us one of Effect: `FileHost.ask`, `pictureOfCells`, `SheetPreview`, `tabPreference`, `trusted`, `idIn` and the `defineEdit` family.
- Lists in inputs and replies are readonly in the types. A `Refusal` carries the tag `_tag: 'Refused'`: make one with `refuse(...)`. `PivotInfo.columnDates` may be missing. IDs of two versions of `@office/core` in one program are different types.

### Added

- `deckFrom`, `documentFrom`, `workbookFrom` and `sheetPagesFrom` say with a value that a file is damaged, where `readDeck` and the others throw. `@office/draw/editor/effect` gives the helpers of the editors as Effects.
- `@office/server/effect` gives the server as Effects, with typed errors, for programs that use Effect themselves. `office.effect` is the same office in that form.

### Changed

- The fixed part of an address has to be written plainly: `/v1/%6de` is answered with 404, and was read as `/v1/me` before. IDs may still be written with codes. A code that is broken, such as `/files/100%`, is answered with 404 too, where the app opened before and said that there is no such file.
- The message for an MCP tool or resource that does not exist no longer begins with "MCP error -32602:". The code is the same. A body that is JSON but no MCP message gets the code -32600 in place of -32700, and an empty list gets the status 400 in place of 202. The answers of `/mcp` name their content type with `charset=utf-8`, and their fields stand in another order.
- A cookie that names an organisation in quotes is not read any more. Our pages never wrote one.
- Loading takes longer: the first script of our app is 97 KB compressed instead of 74 KB, `@office/core` needs about 0.05 seconds more to load, and an empty server about 25 MB more memory.
- `office.join` of `useOffice()` gives a plain object with the same fields and functions, and the same one each time. Before, it gave the connection that the function had made.
- The words of an error about broken stored data are other ones: "Our own data has another form", with the field and never the value.

### Fixed

- A change that had begun when a program closed the office is saved. Before, one of several changes at the same moment could be lost. Whoever sent it still loses the connection, as [known limits](docs/release-1.md#known-limits) says.
- If the workers, the messages between servers or the database cannot close, the others of these are closed all the same, and `close` still rejects with the reason.
- An answer that breaks off on the way is asked for again, and a file that was made, renamed or removed is no longer reported as failed then.
- When a browser never finishes the preview of a recorded narration, the panel says after half a minute that there is no recording. Before, it went on preparing for ever.
- A new workspace comes once, also when the connection breaks before its answer arrives. `POST /v1/workspaces` takes a `changeId` for that, as the other changes do, and the same one again gives the same workspace.
- Somebody who signs out while they are being signed in is out at once. This needs Agent Access 0.5.1.
- Whoever sends a `request` of another session is told to read again without it. Before, the message asked to leave it out, also where an edit needs one.

## 0.4.0

Charts look more like they do in PowerPoint, and an agent can no longer change the wrong place because something moved in the meantime. An edit that would do so is now refused, where the server answered "done" before. The reply says what to read again. If your agents follow the [guide](docs/guide/agents.md) and send the latest `seen`, you have nothing to do.

### Added

- A program can draw a slide as PNG or JPEG without `@office/server`. `pagePicture` in `@office/draw` takes the canvas from the caller, and our server draws its pictures with the same function. A [new guide](docs/guide/use-a-deck-without-a-server.md) opens, edits, reads, draws and saves a deck in one short program.

### Changed

- An edit is refused if somebody moved the slide, paragraph, chart or cell that its address meant, also in a formula, and the reply says once where places are now.
- When an agent sends two edits of the same slide table, text or PDF page at once, the second one is refused if it would undo the first. Before, both were answered with "done", and the first one was lost.

### Fixed

- When one of two value axes in a chart of a file is deleted, all series are drawn on the axis that is left, as in PowerPoint. Before, the preview kept two scales. The notes for agents go by the same axis.
- Columns that share their value axis with a line in percent keep plain numbers on that axis, as in PowerPoint. Before, 40 orders read as 4000%. The axis also leaves room above the line at 100%.
- A chart is drawn when one of its series has no numbers. Before, a grey box stood in its place. The empty series keeps its name in the legend and its place beside the columns, and a warning names it.
- When you set the step between the dates of a chart axis, its unit is saved, too. Before, PowerPoint could take a step of 91 days as 91 months, and showed one single date for three years of prices (#145). The preview reads a step in days as days, also when the file does not name the unit of the axis.
- A chart label keeps its own words when it is moved or coloured, also words from a spreadsheet cell. It keeps its place when it is changed again later, and its own text takes a new colour. When the words of the series change, the label takes the new one.
- A chart label that was moved away from its bar stands where PowerPoint puts it, also for bars below zero, for reversed axes and in stacked bars. Before, it could go the other way. The file does not change.
- When a bridge becomes an ordinary chart, such as columns, the totals that AgentOffice had worked out stay, if the chart holds its own numbers. Before, they were left out. Pies, doughnuts, treemaps and sunbursts still leave them out, because a total beside its own parts would count twice. A chart that follows a workbook or cells keeps its blank totals. The server now also says that the new chart no longer marks which rows are totals, and which of them are blank (#100).

## 0.3.0

Office can now run where the disk is lost at every restart, with a Postgres database that somebody else runs. If you run it as before, you have nothing to do.

### Added

- Files can be kept in S3-compatible storage, such as Cloudflare R2, in place of a folder. Set `S3_BUCKET`, `S3_ENDPOINT`, `AWS_ACCESS_KEY_ID`, `AWS_SECRET_ACCESS_KEY` and, if the storage needs it, `S3_REGION`. The record of what was taken away goes into the same bucket. The folder stays the default. The [guide](docs/guide/run-it.md#files-in-a-bucket) says what differs. The backup, restore and move commands still work with a folder only.
- `OFFICE_DATABASE_POOLER` names a pooler such as PgBouncer in transaction mode. `OFFICE_DATABASE` stays the direct address, and the server listens there for changes. The [guide](docs/guide/run-it.md#a-database-that-others-run) says which connection goes where.
- `OFFICE_DATABASE_CONNECTIONS` says how many connections the server opens at most. It is 21 unless you set it, as before, and at least 5. For `startServer` and `createServer` this is `database.mostConnections`.
- `@office/server` has `openBucket` and `filesInBucket`, for programs that call `createServer`. `startServer` takes a bucket as `files`.
- The guide says how much memory a server needs that runs in one container by itself.

### Fixed

- A new database can be set up by a user who owns it and has `CREATEROLE` without being a superuser, as the guide always said. In 0.2.0 and 0.2.1 this ended with "permission denied for schema door".
- When only some of the accounts of the server exist already, it makes the missing ones and gives them their rights. When another user made them, it says what that user has to grant.
- The names of the server's own accounts keep the ending that some providers put behind a user, such as `office_owner.abc123`.
- A copied slide or slide chart is kept in the same form everywhere. When somebody copied a slide and changed the notes or the chart of the original at once, while a change of somebody else came in, their open page kept the copied part in another form than the server. The words and numbers were right, and nothing was lost.

## 0.2.1

### Fixed

- Error bars on horizontal bars run along the bars in PowerPoint, too, also when the chart had another kind before. Before, they stood upright there and squeezed the bars. The next change to a chart that was saved that way repairs it.
- Hiding a value scale of a chart with two scales keeps its bars and lines at their height in PowerPoint. The same holds when a line with its own scale is added.
- The warning that new words cover old ones looks at the place where the words are drawn, also when they are centred or right-aligned.
- Replacing the data of a slide chart now reports numbers, series and workbook links that the edit removed.
- An agent that reads a slide chart is told when figures are rounded, scaled or hidden, and can ask for the exact ones.
- A sum keeps the right number everywhere when one change alters its numbers and then moves it, in a workbook with a formula that can spill, such as `SEQUENCE`. Until now a second server, or the same one after a restart, went on showing the old number. A number that is wrong already gets right when you type its formula again or change one of its numbers.

## 0.2.0

From this release on, versions are plain numbers. It is 0.2.0 because the files of the betas already used 0.1.0 to 0.1.10. It updates 0.1.0-beta.5 to beta.11 in place, as the [guide](docs/guide/run-it.md#update) says.

### Changed

- Agent Access hears which tool an agent used, how that ended, how long it took and the ID of the file. It never hears a title, a name or an input.
- The panel in a chat works when Agent Kit gives its tools a prefix.
- `upload` is refused at once when somebody names a workspace in which they may only look. Until now only the `create` after it was refused.
- `@agent-access/client` is 0.3.0, and `@agent-kit/product` comes with the archives. Take both into the `overrides` of your `package.json`, as the [guide](docs/guide/put-it-in-your-app.md) shows.

### Fixed in the panel in a chat

- An open file goes on working after the chat app signs in again.
- A question about a place can be typed straight away.
- The text of a slide stays at its height while somebody changes it.

### Fixed

- A comment or a source on hidden words in a document stays hidden from people who may not see those words. Until now they could see it once somebody wrote new words in that place, joined the paragraph with a visible one, or sent the file back from Word. People who can edit still see the comment. The source of words that are gone is taken away.
- Comments that came with a Word file, on words that are hidden in it, are no longer shown to people who can only comment.
- When you paste cells with their formats under a table in a spreadsheet, a conditional format that reached further down than the table no longer comes back over the pasted cells.
- After you copy a sheet that has a table with filter buttons from a newer Excel, the file that you download opens again. Until now it was damaged.
- Labels on a chart use the same units as their axis. With an axis in thousands, 96,000 is labelled 96, as in PowerPoint.
- Scatter charts show their horizontal error bars. Those based on standard error or standard deviation are still left out, with a warning.
- A label at the end of a stacked bar stays when the axis cuts off the part of the bar that carries it.
- A date axis with steps of a month or a year puts its marks on calendar dates.
- A chart with a hidden second axis keeps the names under its bars.
- Labels moved away from their point on a line or scatter chart keep the line that joins them to it.
- Chart labels that take their text from a cell show it, also when a single label has its own settings or is the only one that asks for it.
- A chart setting with a value that Office does not allow gives a warning that names it.
- Raised and lowered marks in chart text are drawn smaller and higher or lower, as in PowerPoint. A label of 42 with footnote 2 no longer reads 422.
- Legends of pie and doughnut charts, and of charts with one series in several colours, keep a name unless the file deletes it.
- Scatter charts keep the line between their points when a series has no style of its own, as in decks made with python-pptx. A line that is switched off stays off.
- A share price chart keeps the high and the low of a day when only its opening or closing price is missing. The missing price is left as a gap in every layout and never drawn as zero.
- Share price charts without high-low lines, or without bars from open to close, are drawn instead of a grey box. They still cannot be edited.
- Horizontal bar charts with a scatter chart on top are drawn with their guide lines instead of an empty frame.
- Bars and scatter points that share an axis are drawn on one scale.

### Known fault

In a workbook with a formula that can spill, such as `SEQUENCE`, one change that alters the numbers of a sum and then moves the sum can leave its old number on a second server, or after the server starts again. Send the two as separate changes to avoid it. Typing the formula again repairs the number. The betas have this fault too, and [known-gaps.md](docs/known-gaps.md) tells more.

## 0.1.0-beta.11

The files say `0.1.10`. Agent Kit can open a file by stable ID and distinguish reads, keyed creation and actions that require checking the result. The existing editing engines, permission checks, revision checks and evidence stay in force. The previous beta remains available for rollback.

## 0.1.0-beta.10 (29 December 2026)

The tenth beta, easier for agents. Its files say `0.1.9`. The [release notes](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.11/docs/release-notes.md) have the limits.

### Changed

- Over MCP an agent no longer sends `request`, and sends a `changeId` only with `create`. Office takes the request from `seen`, and the same call with the same `seen` still counts once. Agents that send both can go on doing so. HTTP and the SDK stay as they were.
- Over MCP the `changeId` of `create` counts together with what is asked for. The same ID for another file makes another file. Before, it was refused.
- Refusals about `seen` say which call to make next.

### Fixed

- An agent can edit a folder by the ID that it read, and not only by its path.
- The panel shows the file in chat apps that hand it only the text of an answer.
- A refusal about an empty `seen` no longer complains about a missing `changeId`.
- The `share` tool tells agents who gives access, and where.

## 0.1.0-beta.9 (28 December 2026)

The ninth beta, for Agent Kit. Its files say `0.1.8`. The [release notes](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.11/docs/release-notes.md) have the limits.

### Added

- Office tells [Agent Kit](https://github.com/levanify/agent-kit) which tools to offer and how to open recent files, in `_meta.kit` of its MCP answers. The next version of Kit needs this. Models and other clients do not see it, and tools, inputs and replies stay as they were.

## 0.1.0-beta.8 (28 December 2026)

The eighth beta, with a faster calculation engine for large workbooks. Its files say `0.1.7`. The [release notes](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.11/docs/release-notes.md) have the limits.

### Added

- A calculation engine in Rust. The server uses it for workbooks with 1,000 formulas or more, without a setting. In 91 real financial models opening took 24 seconds in place of 57, and three changes in each of 84 took 20 in place of 58. The largest model we tried takes 2.5 GB in place of 7. If the engine stops in the middle of a change, the usual engine takes over that workbook.
- `OFFICE_RUST_ENGINE=off` brings back the usual engine. In your own program it is `rustEngine: false`. At the start the server says which engine it uses.

### Changed

- Whoever builds the packages or the image from this repository needs Rust.
- The Rust engine also takes `GROUPBY`, named functions that call themselves, and `N`, `TAKE` and `DROP` inside a total. Work that repeats inside one formula is done once. Loops that stand still when a workbook opens stay in the Rust engine. The two hardest models we test with now finish.
- The first change after a workbook opens no longer works out again the lists that opening just worked out. In large models with many lists it takes a small part of the time it took.
- The Rust engine also works out circular formulas behind a list that grows or shrinks. Before, the usual engine did that part.
- Adding an empty sheet to a large model no longer calculates the whole model again. In one model with 220,000 heavy formulas it took 11 seconds, and the server kept everybody else waiting. It now takes 13 ms, and the first change after it 3 seconds instead of 9.
- A new empty file is made at once, also while all file workers read or write large files.
- Over MCP a reply gives each picture once, as a picture. Before, the same picture also came as a long text, which Claude and other clients counted as words.
- Over MCP the cells of a reply are shorter: `{}` is an empty cell, a row ends at its last filled cell, and a cell without a `state` is up to date. In twelve recorded tasks this takes a third off what agents read of cells. Replies over HTTP and in the SDK stay as they were.
- One read of cells ends after about 60,000 letters, and `next` gives the rest. Before, one reply could hold 350,000.

### Fixed

- `SEQUENCE` counts as Excel does when a division falls just short of a whole number: `SEQUENCE((0.03-0.01)/0.0025+1)` gives 9 numbers. Before, it gave 8, and tables of sensitivities lost their last row.
- `=#DIV/0!` can be typed in a formula. Before, it was refused as the name of a sheet.
- `TEXTSPLIT`, `TEXTBEFORE`, `TEXTAFTER` and `SORT` count the blank cells at the end of a range of separators or sort columns, also below the last used row. `TRIMRANGE` and lists made from ranges of different sizes keep their full size there.
- A Word file with a new drawing canvas opens after export. Before, the canvas used a prefix that the file did not declare, and Word cannot read such a file.
- A workbook written by openpyxl stays valid when a sheet is added. Before, the exported file could not be opened, because the new sheet used a prefix that the file declares only on its other sheets. The check of Office files now finds such a prefix.
- A cell from Google Sheets that uses a function Excel does not have, such as `GOOGLEFINANCE`, shows the last answer that its file holds, as in Excel. Before, it and everything behind it stayed without an answer.
- The check of a financial model ties the cash of a yearly summary to the cash flow on the same sheet. Before, it compared years with the months of another sheet and reported a difference that was not there.
- In a Word file, page numbers and headers go to the section you work in after you choose “Same as the section before”. Before, the panel went to section 1 and changed that one.
- A video on a slide gets its first frame as its picture, also on a busy computer. Before, the picture could stay blank for good.
- A sound or a video on a slide stops exactly at the end of its clip. Before, it could stand a few milliseconds behind it.
- `=`, `<` and `>` compare numbers by their first 15 digits, as in Excel. Before, a sum of 100.0000000000004 counted as more than 100, and one of 99.99999999999994 as equal to it. Adding and subtracting still use all digits.
- Protected `.xls` and `.xlsb` files open. The locks, the password check and what stays allowed are kept in the workbook and in its exports. Before, such files were refused.
- `.xls` files open that Excel also opens although something in them is off: a sheet name over 31 characters, a broken number format, a list of texts that ends early, or a number that is none.
- An `.xls` file keeps its look: fonts, colours, borders, fills, alignment, merged cells, frozen panes, tab colours, page settings, comments, links, input rules, conditional formats and text with several fonts. Before, only number formats, row heights and column widths came over.
- Formulas of an `.xls` file stay live when they use hidden names, add-in functions, array formulas, data tables, lists in braces, ranges over several sheets or deleted cells. Before, they became plain values. What still becomes a value, such as a link to another workbook, is named cell by cell in the notes.
- `.xls`, `.xlsb` and `.ods` files can have two million cells. Before, the limit was 200,000.
- `DATEVALUE` and typed dates read `2020-FEB-01`.
- A chart can be made from cells whose number format is empty in the file.
- A group of edits on a heavy workbook in which some use the results of others no longer fails as too large. It is calculated in parts and saved as one change.
- An agent that read a place several times before its own edit can go on editing. It was told that it had seen the place twice with different values.
- A formula that uses a function from the file's own macros stays in the downloaded workbook. Where a copy has to leave a formula out, its notes name the cells.
- A formula that uses a block of cells where Excel wants one value takes the cell in its own row and column, as Excel does.
- Copied cells take their inline trends along, and so do cells that move to another sheet. Before, the trends were lost.
- A new table keeps the spaces at the ends of its headings, as Excel does. Before, making a table changed those cells.
- `checks` no longer calls two formulas that take turns along a row a mistake, and the ID of a table is a place that can be read.

## 0.1.0-beta.7 (27 December 2026)

The seventh beta, faster and lighter with large workbooks. It was prepared as `0.1.6` and never published. Everything below came with the eighth.

### Changed

- The checks of a financial model say once what a whole block of rows has in common, leave text positions and the tolerance of a check alone, and find a number that `IF` gives as an answer.
- The largest workbooks open about twice as fast, and take about half the memory while they are open. A change calculates again only the cells whose inputs really changed. In large financial models most changes take a third to two thirds of the time they took.
- Downloading a large workbook needs up to a third less memory. With the usual settings, workbooks of up to 3.4 million numbers can now be changed. Before, it was 3.1 million.
- While a large workbook opens, the server answers other people. In the largest test model they wait up to 0.3 seconds. Before, it was about 5 seconds.
- `mergeCells` makes one cell when `how` is left out.
- The number format `0.0x` is taken as Excel takes it, and shows 2.6x.

### Fixed

- Rows and columns can be inserted, and sheets renamed, in workbooks where Excel left empty formulas in the cells of a spill. About a quarter of the real financial models we test with have them, and refused these changes.
- Asking what several edits take, with one name that does not exist, gives the others and says which is missing. Before, the server answered with an error.

### Removed

- The guidance for financial models that agents got with the tools. Agents get what the tools can do, and decide themselves how to build a model.

## 0.1.0-beta.6 (25 December 2026)

The sixth beta, for large financial models. It was prepared as `0.1.5` and never published. Everything below came with the eighth.

### Added

- Agents get short guidance for financial models: inputs, signs, open choices, checks and a trial change.
- Eight more Excel functions: `GROUPBY`, `PIVOTBY`, `PERCENTOF`, `TRIMRANGE`, `REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE` and `ISOMITTED`. Ranges such as `A1:.A100` leave out the empty cells at their ends.
- Use the name of a function where Excel takes a `LAMBDA`, such as `BYROW(A1:C9, SUM)`. A `LAMBDA` can have optional inputs in brackets.
- Draw every shape that Excel has, with your own fill, fade, outline, arrows, text style, turn and mirror. Connect any two sides of two shapes with a straight, elbow or curved line. Before, there were four shapes in one colour and straight lines from right to left.
- Data bars in one flat colour, with another colour below zero, an outline, and the line for zero in the middle. A rule can cover several ranges, and can draw lines on single sides of a cell.
- Pivot tables with several row fields, several values with their own aggregate and name, no column field, subtotals, a compact layout, months of the year, and a count of numbers only. A heading that comes twice in the source gets a number, as in Excel.
- Exponential, logarithmic, power, polynomial and moving average trend lines in charts, with a name, color, width and dash of their own. Before, only straight trend lines could be made or were drawn.
- Chart series and single points can fade from one color to another, or stay unpainted.
- Pivot tables that show shares, or that filter a row or column field, can be downloaded as real pivot tables of Excel. Before, only a copy with plain values was possible.
- Trends inside cells can have their own lowest and highest value, a line width, a direction from right to left, and colored first, last, highest and lowest points. Before, such trends in an Excel file were drawn without them.
- A line on a sheet can be exactly upright or level. Before, it was always at least 4 points wide and high, so it came out slanted.
- Text in a shape can run down or up, stay on one line, and have its own margins.
- Color and widen the line of a chart axis, and choose whether labels are spaced by their dates or evenly.
- `OFFICE_WORKER_MEMORY` gives the processes that read and write Office files more memory, so that much larger workbooks can be changed. [Memory and large files](docs/guide/run-it.md#memory-and-large-files) says how much a workbook needs.

- Check a financial model with one call: `fetch` with `what: "checks"`. It balances the balance sheet, ties cash to the cash flow, and lists costs with the wrong sign, typed numbers in formulas, uneven rows, errors and old results.
- Read the macros of a workbook with `fetch` and `what: "macros"`: the modules, the code, and the cells that it uses. Macros are still never run. When an edit moves cells or renames a sheet that a macro uses, the reply names the macro.
- List the formulas of Bloomberg, S&P Capital IQ, FactSet, LSEG and other add-ins with `what: "addIns"`, with their inputs and last values. `confirmResults` takes new `values` for them, and the formulas stay as they are.

### Fixed

- A formula that reads a spilled list no longer shows 0 without a mark when the time for calculating runs out. It says that it is not up to date.
- Undoing "Turn into values" for another workbook no longer marks the numbers that come back as out of date.
- A pivot table shows the usual look of Excel for its headings and its total. Before, it looked like plain cells until Excel opened the file.
- New data for a treemap or sunburst on a sheet is no longer refused after a row was inserted into its cells.
- An edit that leaves a circular formula without a result, or one that does not settle, says so in its reply. Before, it only said that it was done.
- A scatter chart shows its lines when you set their width or dash.
- Icons without a number follow the alignment of their cell. A colour scale can take its limits from an `IF` formula.
- Writing many rows of formulas in one call is two to three times faster in workbooks whose formulas can spill. The limit of 1,000 frozen rows is gone.
- The names in a treemap and other labels inside a chart turn white sooner on dark colors, so that small text is easy to read. Labels of a new chart no longer show long decimals.
- The word "Ready" no longer covers the last sheet tabs when a workbook has many sheets.
- Merging cells on a sheet that has thousands of merged cells is about five times faster.
- Shapes that fade from one colour to another are drawn that way. Before, they were drawn in one colour.
- `DATEVALUE`, `MONTH` and `DAY` read dates such as `1Jan2024`, `Jan1` and `January1`. `TEXTJOIN` skips empty cells when its second input is left out.
- Models that calculate in loops and spill now give the same numbers as Excel. Before, some cells of the spill came in as empty formulas, and the loop started from zero.
- `SCAN` and `REDUCE` without a first value start with the first item. `SEQUENCE` spills when another function gives its size. `SUBTOTAL`, `SUMIF` and similar functions total each range that `OFFSET` gives for a list.
- When a source changes, the reply names the pivot tables that still show the old numbers, and how to refresh them. A formula that becomes part of a circle is named in the reply when loops are on.
- Naming several rows or columns to insert before, such as `3:5`, inserts that many. Before, it inserted one.
- Sheets with more than two million cells that formulas fill open with the right numbers. Before, some of those formulas showed `#SPILL!`.
- Models with named functions that build on each other open and calculate up to five times faster, and need less than half of the memory.
- A file built with a few very large edits is tidied up sooner, so the server no longer refuses further changes because it counted all of them as open.
- Workbooks with a data table over a very large model calculate up to twelve times faster.
- A shape placed further right or down than the size of its cell stays where it was asked to be.
- Adding color rules to a sheet that already has thousands of them is more than ten times faster.
- Asking for the details of several edits gives the ones that exist when one name is wrong.
- Large workbooks take much less memory. The largest models that we tried need up to six times less on the server. By default, workbooks of up to about 3 million numbers or 700,000 formulas can be changed. Before, it was 1.5 million numbers or 240,000 formulas.
- One formula can no longer fill the memory of the server or keep it busy for minutes, such as `SEQUENCE` with millions of cells or `INDIRECT` over a very long list. It is left out, and the reply says so.
- Uploading a large workbook takes less than half as long. Long lookups, `IF` over a list and steps that many formulas repeat calculate faster, so that more large models finish.
- Changes in models with circular formulas are much faster, and more of these models settle on an answer. In a model with a circle of 29,000 cells, the slowest change went from 157 to 5 seconds. A usual circular model needs about a third of the time.
- Buttons, checkboxes, lists and shapes that point to a cell follow it when rows and columns are inserted or deleted. Before, such an edit was refused in files with macro buttons.
- A formula of Bloomberg, Capital IQ, FactSet or LSEG keeps its last value and its formula in every download. When something that it uses has changed, a note on the cell says that the value is old. Before, the formula could be replaced by `#N/A`. Cells say whose saved value they hold or rest on.
- A long task on one workbook no longer gets slower with every edit. After 20,000 changed places, an edit takes about a third of the time.
- A condition such as `">"&A1` in COUNTIFS, SUMIFS and the like no longer counts A1 as greater than itself. Ranks made this way were sometimes one too high.
- A workbook whose saved results differ from ours only in the last digits, or only in how thousands are grouped, no longer has other cells marked as possibly old.
- A circular model now goes round until every entry of a spilled list has settled, and takes in cells that join the circle after an IF changes. Before, such a model could stop early with wrong numbers.
- Downloading a new copy of a workbook with many formulas is faster and needs less memory.

## 0.1.0-beta.5 (25 December 2026)

The fifth beta. It was never published on GitHub, and the sixth beta contains it. Its files would say `0.1.4`.

### Changed

- **Office keeps no accounts any more.** People, organisations, groups and connected agents come from Agent Access, or from the application that Office is part of. For one person an owner key is enough. Set one of the three as [who your people are](docs/guide/run-it.md#who-your-people-are) says. [Set up Agent Access](README.md#set-up-agent-access) has the steps. There is no way to take a database from before along, and the server refuses to start with one.
- An application that shows Office signs its people in with `HOST_APP_SECRET` and `signHostPerson` from `@agent-access/client`, in place of a signing key. The [guide](docs/guide/put-it-in-your-app.md) has the whole example. `alsoFrom` works as before.
- `share` takes the `principal` that the list of people gives, in place of an email address. An organisation as a whole is `organization:<id>`.
- Agents cannot share and cannot take access away. A person does it in the app. An agent that is restricted to one organisation sees nothing of another.
- Files outside every organisation are under "Only me", and cannot be shared.
- Moving an organisation needs no list of people, because both servers know the same ones.
- Plans have no number of people any more.

### Removed

- Accounts with a password, sign-in with a company account through `OFFICE_SIGN_IN_FILE`, sign-up, invitations, the pages for people and teams, API keys, signing keys, `office-signing-key` and the OAuth server. Agent Access has all of it.

## 0.1.0-beta.4 (25 December 2026)

The fourth beta. Its files say `0.1.3`. The [release notes](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.11/docs/release-notes.md) have the limits.

### Added

- PDF editing (preview) works with PDFs from other software. Before, none of the ordinary PDFs that we tried could be displayed. People see the real pages in one scrolling view, search, select and copy text, and follow links and bookmarks.
- PDF editing (preview): rewrite a line or a whole paragraph on the page. The text wraps again, keeps the font of the PDF when that font has the letters, and can get another size, color, alignment and width. Add text boxes. Move, resize, turn, crop, reorder, replace and remove pictures.
- PDF editing (preview): mark, underline and strike text by selecting it, draw, stamp, and take marks away again. Fill in forms on the page. Join and split any PDF with its forms, links, bookmarks and marks.
- Agents can do the same with `editPageText`, `addPageText`, `replacePageText`, `addPagePicture`, `editPagePictures` and `removeAnnotation`. They read lines, paragraphs and pictures with the place `pdf.content`. Invisible text makes a scan searchable.
- The container can turn on PDF editing with `OFFICE_PDF_PAGES=true` in the file `.env`.

## 0.1.0-beta.3 (24 December 2026)

The third beta. Its files say `0.1.2`. The [release notes](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.11/docs/release-notes.md) have the limits.

### Removed

- Boards and Contact tables, which were previews. They are now [Agent Whiteboard SDK](https://github.com/levanify/agent-whiteboard-sdk) and [Agent Tables SDK](https://github.com/levanify/agent-tables-sdk), with their own servers and apps. The packages `@office/board` and `@office/table`, the settings `OFFICE_BOARD_FRAMES` and `OFFICE_CONTACT_TABLES` and the `boardFrames` and `contactTables` options are gone. A board or a contact table in an existing database stays there, but this version cannot open it. Download it with 0.1.0-beta.2 first. Neither new project reads these files.

## 0.1.0-beta.2 (24 December 2026)

The second beta. Its files say `0.1.1`. The [release notes](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.11/docs/release-notes.md) have the limits.

### Security

- A document no longer gives out a series that its author has hidden in a funnel, treemap, sunburst or another newer chart from Office. Before, the clean copy of the document and what viewers and commenters get held its name, labels and numbers. 0.1.0-beta.1 has this fault in documents. Decks and sheets did not have it.

### Added

- Eight more chart kinds in Sheets, Documents and Decks: radar, filled radar, gauge, candlestick, high low close, funnel, treemap and sunburst. Excel, Word and PowerPoint 16.118 for Mac opened and saved files with all eight, and their titles, labels and numbers stayed the same.

### Fixed

- On Linux, a server that had once used much memory itself refused every file, also a small one. Each file worker now looks only at its own memory. 0.1.0-beta.1 has this fault.
- PDF editing (preview): the words that you typed to find and replace stay when a colleague changes the file. A preview from before the change goes away, so that you ask for a new one. 0.1.0-beta.1 emptied the fields.
- Documents: fill in form, template data, merge recipients, publications, choices, the subject index and bookmarks can be saved after a colleague changed another part of the document. Before, you had to start again. If the part that you are using changed, the dialog still asks you to reopen it, and your words stay to copy. 0.1.0-beta.1 has this fault.
- Decks: when a browser cannot write sound into a movie or record a camera, the app says so and names what to use instead. 0.1.0-beta.1 only said that it cannot write movies, or that recording is unavailable.

## 0.1.0-beta.1 (24 December 2026)

The first beta. It is for Sheets, Documents and Decks. Boards, Contact tables, PDF editing and the Office add-ins are previews. The [release notes](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.11/docs/release-notes.md) have the limits.

### Security

- A file that comes back from the bin asks first when somebody who can open it may not see everything in it. Before, such a person could see a value from a file that they may not open. The public source before this version has this fault.
- A page of your own app that names its person with `signIn` never works as somebody else. Before, it could work as another account that was signed in to the Office server in the same browser, and it did not say so. The public source before this version has this fault.

### Fixed

- Clean copies of Word documents with a chart could fail to open in Word when the chart had its own style and colour parts, as Word usually writes them. Full copies were not affected.
- A downloaded workbook with a missing link to another workbook keeps its unrelated formulas. Before, some of them could leave as `#N/A`.
- Formulas that work on every value of a range inside another function, such as `=SUMPRODUCT(IF(A1:A6="x",B1:B6,0))` or `=SUM(ROW(A1:A5))`, now leave in XLSX files with the mark that Excel needs to calculate them the same way. Before, Excel could show another number for them after calculating again. The number shown in this SDK was right. This applies to formulas typed from now on. For a formula typed earlier, open the cell and enter it again. A range that holds such a formula can no longer be sorted.
- A formula with a calculation where Excel needs cells, such as `=RANK(2,C1:C6*1)`, no longer makes Excel repair the downloaded file. The copy holds its value, and a note names the cell.
- The help for `ACCRINTM` and `PROB` no longer calls a value optional that Excel asks for.
- The first start of a new local installation no longer fails with "the database system is starting up". The local database counts as ready only when it answers over the network, and the server waits up to 30 seconds for a database that is still starting. After this update, the next local start makes the database container anew once. Its data stay.
- Words that could not be saved in a document or on a slide now come back whole. Before, the question "That text could not be saved" could leave out letters that the new word shared with the old one, and typing one emoji over another could send half a character. This was an old fault, present since the first public source.
- The next words typed after inserting a number, note, reference, citation, date or equation in a document now stand behind it. Before, they could stand in front. The dialogs for a date and for a number from a spreadsheet stay open until the server has answered.

### Added

- Sheets: a form that runs a report with 1 to 64 inputs and shows the results first, tick boxes in their cells, filters by a typed date, and formulas shown in place of results.
- Documents: a comparison of two separate documents, with the differences as tracked changes in a new document.
- Decks: saving a deck as an MP4 film in the browser.
- Office files with a password: a person can upload them and download locked copies. An agent never handles the password.
- 43 more edits are announced to agents and apps: 13 for spreadsheets, 11 for documents and 19 for decks. The descriptions now list them.
- Expanded editing, inspection, SDK, HTTP and MCP coverage across the six workstreams. The [verification ledger](docs/coverage/verification.md) records which parts still need evidence.
- Regression checks for imported slide drawing IDs, test discovery, retained first failures and verification of prior specifications.

- Initial public source for the spreadsheet, slide deck and document editors, React workspace, server and agent integrations.
- Local setup and embedding guides, contributor workflow, issue forms and private security reporting.
- Automated checks for pull requests and dependency updates.

### Changed

- A workbook that is too large to change can still be downloaded as it was uploaded. A file that uses up the memory of a file worker is tried once more at most and then refused.
- In the replies of `edit`, `fetch`, `merge`, `restore` and `undo`, `checkbox.checked` and `checkbox.unchecked` can now also be a number or true or false. Before, they were always text.
- In the reply of `session`, `screen` can now be missing, or describe something other than a slide, such as a page or a filter view.
- Development, CI, builds and runtime require Bun 1.5.0. Use `bun install --frozen-lockfile` and `bun run check` with full Git history. Use the [operator guide](docs/guide/run-it.md) for the new container and worker layout.
- The full check bounds compiler and test concurrency, checks changed source formatting, and preserves type-aware lint, original test identities and independent compiler comparisons.
- Database migration 044 records revocations in the active transaction. Back up the database and files together before changing versions.

- SDK archives include the MIT license alongside third-party notices. The offline bundle also carries the project license.

The project is in beta. See the [release policy](RELEASING.md) and [known limitations](docs/status.md).
