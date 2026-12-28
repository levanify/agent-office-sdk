# Release notes: the tenth beta

The full lists are in [release-1.md](release-1.md). The notes of the earlier betas stay with [their releases](https://github.com/levanify/agent-office-sdk/releases). The links below name the tag, because this text also stands on GitHub.

---

## Agent Office SDK 0.1.0-beta.10

29 December 2026, tag `v0.1.0-beta.10`. The files say `0.1.9`.

**Agents make fewer mistakes with Office.** We watched Codex and Claude Code work with it, and changed what they stumbled over.

- **Less bookkeeping:** over MCP an agent hands back only what it has seen. Office works out the request, and the ID of a change, by itself. Only `create` still asks for an ID, so that a call sent twice does not make two files.
- **Clearer refusals:** they name what is wrong and the call that puts it right.
- **Folders:** an agent can edit a folder by the ID that it read.
- **Panels:** the file also shows in chat apps that hand the panel only the text of an answer.

The HTTP interface and the SDK stay as they were. Agents that send the request and an ID of their own can go on doing so.

The ninth beta made Office work with [Agent Kit](https://github.com/levanify/agent-kit). Everything below came with the eighth beta, 0.1.0-beta.8, and stays as it was.

**Sheets is faster and lighter with large financial models.** The results still agree with the numbers that Excel saved. The fifth, sixth and seventh betas were never published, so their changes are new here too.

| Tried on real models | Fourth beta | Now |
| --- | --- | --- |
| Memory of a model with 1.4 million formulas | 3.6 GB | below 0.6 GB |
| One change in a model with a circle of 29,000 cells | up to 157 seconds | about 5 seconds |
| A model with long lookups | did not finish in 250 seconds | about 2 minutes |

**Large workbooks have a new calculation engine, written in Rust.** The server uses it for workbooks with 1,000 formulas or more. You do not have to turn it on.

| Tried on real models | Usual engine | Rust engine |
| --- | --- | --- |
| Opening 91 models | 57 seconds | 24 seconds |
| Three changes in each of 84 models | 58 seconds | 20 seconds |
| Memory of the largest model that we tried | 7 GB | 2.5 GB |

- **The same numbers:** we compared 101 models with the numbers that Excel saved in them. The new engine adds no difference that the usual one does not have. In models with loops the last digits can differ between the two.
- **If it stops,** the usual engine takes over that workbook and works it out again.
- **To turn it off,** write `OFFICE_RUST_ENGINE=off` in `.env` and start the server again. Please tell us why.
- **Slower in a few cases:** adding a name took up to a second longer in 3 of 98 models, and inserting rows 0.2 seconds longer in a model with many lists.

Since the sixth beta, other people wait up to 0.3 seconds while the hardest test model opens. Before, it was 5 seconds.

- **Check a model:** an agent can ask whether the balance sheet balances, whether cash ties to the cash flow, and which cells have a wrong sign, a typed number inside a formula or a formula unlike its neighbours.
- **Macros:** a workbook keeps its macros and buttons, which still never run. An agent can read the code, and is told when an edit moves cells that a macro uses.
- **Bloomberg, Capital IQ, FactSet and LSEG:** a formula keeps its last value and is labelled so. New values can be put in, and the formula stays.
- **Old `.xls` files:** a file keeps its look, comments, links, rules and page settings, and nearly all formulas stay live. In 402 real files 94,617 formulas are live, where it was 41,676. Charts and pictures of an `.xls` file are still left out, and the notes of the file say so.
- **Agents read less:** a reply over MCP gives a picture once, and the cells in it take about a third fewer words.
- **Many people at once:** with 40 people and five large models a small edit takes 0.1 seconds, and none was lost. The server used 1.7 GB.
- **Wrong numbers repaired:** a circular model with a spilled list could stop early. A rank made with `COUNTIFS` and `">"&A1` could be one too high.

**Office keeps no accounts any more.** People, organisations, groups and connected agents come from [Agent Access](https://github.com/levanify/agent-access-sdk), a server of its own with one sign-in for all Agent Kit products. They can also come from your own application, or you use Office alone with an owner key.

**Data of the fourth beta and earlier does not come along.** This version refuses to start with a database that has accounts in it, and leaves it as it is. Download the files you need with the old version first, start this one with an empty database, and upload them again. The history, the sharing and anything else that a downloaded file cannot hold are lost.

**Update if you run the first beta.** It can give out chart data that an author has hidden, and on some Linux servers it can refuse every file.

Spreadsheets, documents and slide decks that people and agents edit together. You run the server on your own computer. It opens and saves Office files.

A beta means: use it for real trials, keep the original of every file you upload, and make backups. Interfaces can still change, and the changelog says how to move on.

### What is included

- **Sheets, Documents and Decks:** open, edit and save Excel, Word and PowerPoint files, and export them to PDF.
- **Other formats:** opens XLS, XLSB, ODS, CSV and TSV, DOC and ODT, and PPT. Saves copies as XLS, XLSB, ODS, CSV and TSV, and as DOC, ODT, RTF and HTML. A copy in another format can lose things, and the download says what.
- **New in the second beta:** eight chart kinds in Sheets, Documents and Decks: radar, filled radar, gauge, candlestick, high low close, funnel, treemap and sunburst. Seven dialogs in Documents can be saved after a colleague changed another part of the document.
- **Working together:** several people in one file, comments, history, undo, and drafts that are merged later.
- **Agents:** the same actions over MCP and HTTP. Sharing and deleting wait for a person.
- **Your own app:** ten packages with React editors, and sessions that need no server.
- **Your own server:** a container with backup and restore. People come from Agent Access or your own application, or you use it alone with a key. It needs no internet after installation.

### Preview

PDF editing and the Excel and PowerPoint add-ins are previews. They can change without our compatibility promise, and important files do not belong there.

PDF editing came with the fourth beta:

- **Read:** real pages in one scrolling view, page previews, bookmarks, links, search, and text that you can select and copy.
- **Change the page:** rewrite a line or a whole paragraph, which wraps again. Change font size, color, alignment and width. Add text. Add, move, resize, turn, crop, reorder, replace and remove pictures.
- **Review:** highlight, underline, strike, draw, stamp, reply, and take marks away again.
- **Forms and pages:** fill in forms on the page. Insert, delete, move and turn pages. Join and split files.
- **Agents:** all of this over MCP and HTTP. Invisible text makes a scan searchable. Recognising the letters of a scan is up to the agent.

It is off at first. Write `OFFICE_PDF_PAGES=true` in the file `.env` beside `compose.yaml` and start the server again. In our check of 400 ordinary PDFs, all opened and their first page was displayed, and 48 of 50 trial changes to a line of text worked. Text in Chinese, Thai, Hindi, Hebrew and some other scripts can often not be changed. Changing a signed PDF makes its signature invalid. Watermarks, page numbers, Bates numbers and layers work only in simple PDFs.

### Changed for programs

Since the fourth beta:

- An application that shows Office signs its people in with `HOST_APP_SECRET` and `signHostPerson`, in place of a signing key.
- `share` takes a `principal` in place of an email address. Agents cannot share any more, and cannot take access away. A person does it.
- The addresses for sign-in, invitations, people, teams, keys, signing keys and OAuth are gone, and so are API keys that Office made.
- `fetch` takes three more words in `what` for a workbook: `checks`, `macros` and `addIns`.
- `confirmResults` takes `values` for formulas of data providers.
- `OFFICE_WORKER_MEMORY` gives the processes that read and write Office files more memory.

The [changelog](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.10/CHANGELOG.md) has all of it, and what the earlier betas changed.

### Known limits

- Office has not confirmed most results. Check important numbers and pages in Excel, Word or PowerPoint.
- Some files do not open, and some formulas give another result than Excel. [release-1.md](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.10/docs/release-1.md#known-limits) has the counts.
- We cannot calculate formulas that come from an Excel add-in, such as one for market data. We keep the last result and say whose it is. When one of its inputs changes, the cell and those that depend on it are marked as out of date, also in a download. Nobody has tried this with a file from a licensed Bloomberg, Capital IQ, FactSet or LSEG computer. We made the test files ourselves.
- Macros stay in the file and never run.
- The container is tried on arm64 only. Nobody has tried the amd64 image.
- Not tried: Windows, Safari, Firefox, touch, screen readers and real internet traffic.
- Opening a very large model takes 10 to 30 seconds for the largest ones that we tried. Three of 101 real models do not finish calculating. Their unfinished cells keep the last result and are marked.
- Very large workbooks need memory and make others wait. See [Size and memory](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.10/docs/release-notes.md#size-and-memory).

### Not compared with Office

These 11 features passed our own tests, but we did not compare them with Excel, Word or PowerPoint on this version. Try them with your own files before you rely on them.

- **Pivot tables:** ranks, running totals and shares of the total, slicers that several pivots share, date windows, calculated measures, and charts that follow a pivot.
- **Passwords:** a protected sheet with a password, a workbook that opens with a password, and a Word document that opens with a password. Excel and Word each opened such a file on 23 December and showed the right values. We did not repeat it on this version. The password of a protected sheet was not tried in Excel.
- **Macros and controls:** a workbook that keeps its macros, and a slide deck that keeps its macros and controls.
- **Usage rights:** a slide deck whose reading and editing rights come from a rights service.

### Size and memory

We recommend 4 GB for the server and 2 GB for each of the two processes that read and write Office files, so a computer with 10 GB or more.

- The largest workbook that can be changed has about 3.4 million numbers or 760,000 formulas. We tried this with 4 GB. Of 101 real financial models, 95 fit. Set `OFFICE_WORKER_MEMORY` for larger ones. The largest model that we tried needs 18 GB.
- A larger workbook does not open in the browser. People who may edit it can download it as it was uploaded, and an agent can read it. Somebody who may only view it can read up to about 2 million cells through an agent.
- A larger workbook can be shared or moved only while it is as it was uploaded. A copy or a changed file is refused.
- One change in a very large file can make the other people on that server wait for some seconds. When several large files are in use, a change can take some time to be saved, 25 seconds in our trial. The page keeps what was typed and tries again.
- A program that still uses an older version of our packages can say "not saved" in that case, although the change was saved. Look before you type it again.

[Memory and large files](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.10/docs/guide/run-it.md#memory-and-large-files) has the table.

### Install

The packages, the archives and the images say `0.1.9`, and so does the server when you ask for its version. Only the tag and the name of the release say beta. The next release gets a higher number, so a file with this name never comes with other contents.

Download `office-0.1.9-arm64.tar.gz` and `SHA256SUMS`, compare the checksum, and follow [Start it](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.10/docs/guide/run-it.md#start-it). The packages are not on npm. [Put it in your app](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.10/docs/guide/put-it-in-your-app.md) shows how to install the archives.

GitHub built the files from the tag, and the run "Release a beta" shows how. The tag and the files are not signed. `SHA256SUMS` shows whether a file arrived whole. Put the packages in a folder `archives`, as the guide says, and run `shasum -a 256 --ignore-missing -c SHA256SUMS` beside it.

### Update and go back

**From the eighth beta** you update in place and keep your data. Make a backup first, and follow [Update](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.10/docs/guide/run-it.md#update). You can go back to the eighth beta in the same way.

**From the fourth beta or earlier** you cannot update in place, as said above. Unpack this version into a new folder, and give it empty volumes: set another `COMPOSE_PROJECT_NAME` in its `.env`. The old version keeps its own data, and you can start it again at any time, one at a time on the same port.

If you built the fifth beta from the code yourself: we have not tried to update its data. Make a backup first, and follow [Update](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.10/docs/guide/run-it.md#update).

### Report a fault

Open an issue with the version, what you did, what you expected and what happened. Use a small file that you made up, never a customer's file, a password or a whole log. Report a security problem [privately](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.10/SECURITY.md).
