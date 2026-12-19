# Build plan, unit by unit

Written on 18 December 2026, before the building began, and kept up to date with it. [status.md](status.md) says what exists and how far it is proven. [implementation-plan.md](implementation-plan.md) explains the design. This document says what each unit delivers and how we know it works.

## Rules for every unit

1. A unit starts only when the units it needs have passed.
2. Its spec and tests are written first, from [specs.md](specs.md) and [capabilities.md](capabilities.md). A script confirms that the tests fail against the main branch. If the unit is marked **your review**, you get the spec at that point and can change it. The work does not wait for you.
3. "Passes" means compared with real Office or seen working in a browser. Compiling is not enough.
4. `pnpm check` passes on everything that reaches the main branch. A work branch may fail. The real-file checks pass before anything that touches an engine is merged.
5. **Random tests run in two sizes.** A short one with a fixed starting seed runs on every change. The long one runs before a unit passes, every night, and before each release. Each failure is saved as a small test that always repeats. A fault we can describe, such as a server that freezes, gets its own exact test and is not left to chance.
6. Units marked **your review** change what people see. They wait for you to try them.
7. Speed is measured on the largest test model, on this Mac, and in Chrome where the browser does the work.
8. A unit that builds an editor also builds the control for every edit that people can make there. A script lists edits with no control. The editor also passes [the checks for correctness and speed](front-end.md), from its first day.
9. **A large unit arrives in small pieces.** Two hundred functions or twenty edits are not one change. Each group of related ones is checked and merged on its own, and the unit passes when all of them have.
10. **A test must fail for the right reason first.** [specs.md](specs.md#from-spec-to-code) explains how a script tells "not built yet" from "could not run".
11. **Some lines need several units.** [capabilities.md](capabilities.md#lines-that-take-several-units) lists them, with what each unit proves. A script reads that table and this one. It refuses a unit whose checks need something that no earlier unit builds.
12. **Nothing is released with a hole in it.** [Three releases](#what-is-complete-at-each-release) each have their own list of lines that must be done.

## Order

| Unit | What it delivers | Needs | Your review |
| --- | --- | --- | --- |
| 0.1 | Repository and rules | | |
| 0.2 | Right answers, made by Office | 0.1 | |
| 0.3 | Check: numbers match, nothing is lost | 0.2 | |
| 0.4 | Check: files are valid and open | 0.2 | |
| 0.5 | Check: pages look right | 0.2 | |
| 0.6 | Invented files we may share | 0.2 | |
| 1.1 | Open and save Office files | 0.3, 0.4, 0.6 | |
| 1.2 | Rows, columns, cells, styles | 1.1 | |
| **1.3** | **Calculation. Decision point** | 1.2 | |
| 1.4 | Edits, undo, inserting rows | 1.3 | |
| 1.5 | Server, history, snapshots | 1.4 | |
| 1.6 | Drawing the grid and charts, PDF export | 1.3, 0.5 | Yes |
| 1.7 | Editing in the browser | 1.4, 1.6 | Yes |
| 1.8 | Live editing | 1.5, 1.7 | Yes |
| 1.9 | Sign-in, sharing, roles | 1.8 | Yes |
| 1.10 | Sort, filter, rules, comments, page setup | 1.9 | Yes |
| 1.11 | The other 200 functions | 1.5 | |
| 1.12 | Workspace beside the chat | 1.10 | Yes |
| 1.13 | Sensitivity tables | 1.10 | Yes |
| 1.14 | Software factory: from report to checked fix | 1.9 | Yes |
| 1.15 | Folders and the files panel | 1.12 | Yes |
| **2.1** | **Slide layout. Decision point** | 1.6 | |
| 2.2 | Slide edits, tables, pictures, notes, copying between files | 2.1, 1.9 | |
| 2.3 | Charts | 2.2, 1.10 | Yes |
| 2.4 | Slide editor | 2.3, 1.12 | Yes |
| 2.5 | Links, out-of-date marks, tracing | 2.4 | Yes |
| 3.1 | Document model and edits | 2.3 | |
| 3.2 | Page layout | 3.1 | |
| 3.3 | Document editor | 3.2, 2.5, 1.15 | Yes |
| 4.1 | Drafts, merging, review screen | 3.1, 2.5, 1.15 | Yes |
| 4.2 | Search | 1.15, 3.1 | |
| 4.3 | MCP server, approvals, and the whole action list | 4.1, 4.2, 3.3, 1.15 | |
| 4.4 | Uploads coming back from Office | 4.3 | Yes |
| 4.5 | Permission attack tests, and everything once more | 4.4 | |
| 4.6 | Stable contracts | 4.4 | |
| 5.1 | One package that runs anywhere | 4.5, 4.4, 4.6, 1.11, 1.13, 1.14 | |
| 5.2 | Our hosted service | 5.1, and your accounts | Yes |
| 5.3 | Our own app: trial, plans, payment | 5.2 | Yes |
| 5.4 | Remote server for chat apps | 5.2 | |
| 5.5 | Viewer inside a chat | 5.4 | Yes |
| 5.6 | Plugin, skill, developer guide | 5.5 | Yes |

**What can run at the same time.** These groups touch different folders, so separate agents can work on them in separate branches:

- 0.3, 0.4, 0.5 and 0.6, after 0.2
- 1.4 and 1.6, after 1.3
- 1.5 and 1.7, after 1.4 and 1.6
- 1.8 and 1.11, after 1.5 and 1.7
- 1.10, 1.14 and 2.2, after 1.9 and 2.1
- 1.12, 1.13 and 2.3, after 1.10 and 2.2
- 2.4 and 3.1, after 2.3 and 1.12
- 3.2 and 4.2, after 1.15 and 3.1
- 3.3 and 4.1, after 1.15, 2.5, 3.1 and 3.2
- 4.5 and 4.6, after 4.4
- 5.3 and 5.4, after 5.2

## What is complete at each release

| Release | Every line in [capabilities.md](capabilities.md) that belongs to |
| --- | --- |
| People try our hosted app, after 5.3 | Units 0.1 to 5.3 |
| It works inside Claude and other chat apps, after 5.5 | Units 0.1 to 5.5 |
| Customers build on our service or run it themselves, after 5.6 | All of them. A developer needs the guide, and the guide is the last unit |

The same script checks all three, and refuses the release if one line is still planned. Unit 5.1 runs it as well, as a rehearsal. **Leaving something out is your decision.** If a kind of chart keeps failing, for example, an agent cannot quietly make it display only. You change the list first, and what customers are told changes with it.

## Step 0: checks

### 0.1 Repository and rules

- **Where:** the root, plus an empty entry point for each package.
- **Builds:** the nine packages, strict TypeScript, formatting, lint, import rules, unused-code check, tests, and `AGENTS.md`. [All the settings that make TypeScript strict](codebase.md#strict-types), [our twenty lint rules](codebase.md#our-own-lint-rules), the [standard React rules](front-end.md#the-rules-and-who-checks-each-one) and React Compiler, the [map of places](codebase.md#the-path-says-what-a-file-is) that they read, the report of functions that look copied, the list of exceptions with end dates, the [protected list](factory.md#what-an-agent-may-do-alone) and the record of mistakes. Also the scripts that hold spec, tests and code together: every finished item in [specs.md](specs.md) has code and cases, and new cases fail against the main branch. And the script that [compares contracts](contracts.md#what-blocks-a-release), so replies are open and inputs closed from the first action.
- **Starts from:** the types in [experiments/core-types](../experiments/core-types/README.md) with their 109 mistakes, the rules in [experiments/agent-rules](../experiments/agent-rules/README.md) with their 270 examples, the settings in [experiments/typescript](../experiments/typescript/README.md) with their 24 wrong programs, and the script in [experiments/contracts](../experiments/contracts/README.md). Their comments are removed on the way in. Everything already ran with TypeScript 7.1.2. Oxlint has not run yet, so this unit tries it on all the examples first. Our rules ran in our own small script, which reads TypeScript's own tree. Oxlint uses another one, and its plug-ins are still an early version. So this unit writes them again for oxlint, runs the same examples, and keeps whichever is more reliable. [The script that reads the database's tables](../experiments/database/README.md) joins in 1.5.
- **Checks:** for each rule in [codebase.md](codebase.md), one file that breaks it on purpose, and one right file that looks similar. The contract has the [`seen`](implementation-plan.md#the-one-conflict-rule) that every edit sends back. Every folder named in this document has a place in the map. **Each example that [known-gaps.md](known-gaps.md) lists for this unit is refused or accepted as it says there.** They are the ways past our checks that the last review found, and this unit starts with them. A test with no real assertion, one that crashes and one whose file is missing are each refused as proof. A new case runs against a main branch that does not have the edit yet, and the runner says "not built yet", not "crashed". A type that customers would see compiles with TypeScript 5.9, 6.0 and 7.1.
- **Done when:** every one of those files fails with a message that says what to do, and `pnpm check` finishes in under a minute. All items in the specs are still "planned", so their absence is not a failure.

### 0.2 Right answers, made by Office

- **Where:** `checks/reference/`.
- **Builds:** a script that controls Excel on this Mac. It saves a PDF of chosen sheets from each model. It also calculates a workbook of test cases for all 235 functions, and one that shows values in each number format the models use.
- **Privacy:** anything made from your models stays out of version control. The function workbook has no client content and is kept.
- **Checks:** running it twice gives the same values, except for functions that are meant to change, such as `NOW` and `RAND`. Those are checked by rule, as [formula-coverage.md](formula-coverage.md#how-we-prove-each-function) describes.
- **Bonds and dates need more.** For functions such as `PRICE`, `YIELD` and `YEARFRAC`, the cases cover each of the five ways of counting days, leap years, and short and long first periods. `XIRR` and `RATE` get inputs where the search has trouble.
- **Done when:** every model has a PDF, and every function that takes inputs and gives a fixed result has at least 12 answers from Excel. Bond and date functions have at least 60.

### 0.3 Check: numbers match, nothing is lost

- **Where:** `checks/numbers/`, `checks/lossless/`.
- **Builds:** a comparison with Excel's saved results, in three groups: identical, the same to 14 digits with the same text in the cell, and different. Also a comparison of every part inside a file before and after saving.
- **Checks:** change one number, drop one part, and alter one byte. Each must be caught. Give every add-in a wrong saved result, and confirm that only cells relying on one change (the throwaway calculator stands in until 1.3). Remove the tool that a check uses, and confirm that the check fails. Leave a file out, and confirm that it says so.
- **Done when:** all of them are caught and named, and the report says which cell or part.

### 0.4 Check: files are valid and open

- **Where:** `checks/valid/`.
- **Builds:** three levels.

| Level | What it does | When it runs |
| --- | --- | --- |
| 1. Our own check | Elements in the right order, every reference has a target, every ID is unique where it has to be, content types are declared, and facts stored twice agree. The kind of a cell fits its value, no cell points past the end of a shared list, and the stated size of a sheet is right. Faults that were already in the original are allowed, each by its kind and place | On every save, including in production |
| 2. Microsoft's validator | The Open XML SDK in a container. A file we made must have no errors. An uploaded file must gain none | Before every commit that touches an engine. It reads every step of the fixed chains, and a sample of the steps in random ones |
| 3. Real Office | A script opens the file in Excel, PowerPoint or Word and looks for a repair | Before each unit passes. Before each release, the whole [fixed collection](implementation-plan.md#14-how-we-test), on a Mac and on Windows |

- **Starts from:** the official schemas, the 948 rules in Microsoft's SDK, and the changes Office itself makes to the standard. The official schema alone rejects 36 of the 43 charts that Excel saved in your models.
- **Public files:** Apache POI's collection includes files that are broken on purpose. Each is marked as "Office opens it" or "must be refused", so neither kind is skipped. 23 of its spreadsheets cannot be read as zip files with a normal list of contents.
- **Finding the parts:** the check follows each file's own list of parts and links, never their names. It fails if it finds no part where it expects one, or cannot read one.
- **Checks:** at least 20 files, each broken in one known way, including the seven in [experiments/chart-rules](../experiments/chart-rules/README.md). Real Office opens each one, so we learn which faults it repairs.
- **Done when:** level 1 catches every fault that Office repairs, and passes every file that Office saved.
- **Not yet proven:** whether a script can reliably detect a repair on a Mac. That is the first thing this unit tests. If it cannot, a person checks a short list before each release.

### 0.5 Check: pages look right

- **Where:** `checks/pictures/`.
- **Builds:** a score for each page against Office's PDF, at 150 dots an inch. It has three parts: picture similarity, the position of each piece of text, and whether each line breaks at the same word.
- **Some things are not scored, they must be right:** every number and label is present, complete, not cut off and beside the correct bar, row or heading. A page that looks 99% similar with a missing minus sign fails. LibreOffice's pages are scored the same way.
- **Checks:** move one shape by three pixels, change one digit, remove one minus sign, swap two chart labels, and move one word to the next line. Each must be caught.
- **Done when:** all are caught, and LibreOffice has a score for every reference page.

### 0.6 Invented files we may share

- **Where:** `checks/samples/`.
- **Builds:** models, decks and reports with invented companies and numbers, made by script in real Office. We add the public test files from Apache POI and Microsoft's SDK, which hold about 1,400 Office files.
- **Why:** your models may never be sent to a model provider, so the agent and search tests need files that can be.
- **Checks:** the script that makes them has no access to `test-files/`, so nothing can be copied by accident.
- **Done when:** there are 10 linked sets of a model, a deck and a report, and a script can make 10,000 small files for the search test.

## Step 1: spreadsheets

### 1.1 Open and save Office files

- **Where:** `ooxml/`.
- **Builds:** reading the zip file with limits on size, number of parts and how far they expand. An XML reader that remembers where each element sits in the file. We first test existing readers, and write our own only if none is fast, safe and exact enough. Saving copies untouched parts byte for byte, and rewrites only the elements that changed. The allowed order of elements comes from the published schemas, by script, so the writer cannot put one in the wrong place.
- **Checks:**
  - All 12 models save with every part identical.
  - After an edit, we work out which elements are allowed to change, such as the cell. Those must be right, and everything else must be identical, byte for byte. Results that depend on the cell join this check in 1.3, and charts in 2.3. Excel's own list of calculation order may be dropped, with the two places that mention it.
  - After 1,000 random edits, every sheet nobody touched still shows the same text and styles.
  - Truncated, oversized and deliberately hostile files are refused cleanly.
- **Speed:** the largest model is read in under 1 second. The test took between 0.16 and 0.34.
- **Done when:** the checks pass, and a saved copy of every model opens in Excel.

### 1.2 Rows, columns, cells, styles

- **Where:** `sheet/model/`, `sheet/file/`.
- **Builds:** permanent row and column IDs, compact storage for cells, styles, merged cells, and number formats.
- **Checks:** every cell reads the same as in the file. Displayed text matches Excel for each number format used in the models.
- **Speed:** the largest model uses less than 500 MB of memory.
- **Done when:** both comparisons have no differences.

### 1.3 Calculation (decision point)

- **Where:** `sheet/calculator/`, `sheet/formulas/`.
- **Builds:** reading formulas, the dependency graph, the first 35 functions, errors, circular loops, saved results for add-ins, and the four Excel rules we found.
- **Checks:**
  - Every result in the test models is identical, or the same to 14 digits with the same text in the cell. A person has read the list of the rest.
  - A set of public workbooks that nobody looked at while building gives the same quality. This shows whether we learned Excel's rules or only these files.
  - A workbook made in Excel covers what the models do not: nearest-value lookups, text and wildcard conditions, dates typed as text, whole columns and whole arrays.
  - After each of 10,000 random changes per model, recalculating only what changed gives the same answer as recalculating everything. The changes include formulas, named ranges, inputs that make `OFFSET` and `INDEX` read other cells, and inputs inside loops. Both sides get the same clock, random numbers, settings and starting values.
  - A formula that names a sheet, a name or a table that does not exist yet starts to work when it is added. `INDIRECT`, which builds such names itself, joins in 1.11.
  - A value typed far to the right or far below, outside every range that a formula reads, changes no other result. Two arrays of different sizes give Excel's answer. Reviewers found both faults in the throwaway calculator.
  - We never calculate with an old number. If an add-in's price sits in a branch that is not used, the result does not depend on it. If it is used, the result says so.
  - A file that was saved without calculating is recognised, and its saved results are marked "may be old".
  - Loops match when started from saved values.
  - A result we cannot recalculate becomes "out of date" when its input changes, and so does everything after it. Every saved add-in result is replaced by nonsense, and nothing that we call correct moves.
  - Excel opens our saved files and recalculates them to the same numbers.
  - [The one rule for what a result becomes](implementation-plan.md#where-a-state-must-not-get-lost) is tried in real Excel, with and without the add-in. We open the file, change inputs, recalculate, save and read it back. **A missing or unconfirmed result never turns into a number,** also not through `IFERROR`, `COUNT`, a lookup, a branch or a total, or several of them one after the other. Random formulas are built around a missing price to look for a way out. Each last number stands in a note of ours, or in the list if the cell already had a note. That note is still there, unchanged, and Excel repairs nothing.
  - Chrome, Safari and Firefox give identical results.
  - Breaking any function on purpose makes the check fail.
- **Speed:** a full recalculation in 0.2 seconds, and one edit in 0.1.
- **Decision:** the throwaway test suggests that we can match Excel, on a narrow set of files. This unit has to confirm it on other files, and show whether recalculating only what changed is exact and fast.

### 1.4 Edits, undo, inserting rows

- **Where:** `sheet/edits/`, `sheet/file/`.
- **Builds:** one file per edit: set and clear cells, styles, insert and delete rows, columns and cells, resize, hide, group, merge, sheets, named ranges, tables, protection and frozen panes. Each kind of file content that mentions a position says how it shifts.
- **Checks:**
  - Every edit's example applies, undoes, saves and reopens.
  - 10,000 random chains of 1 to 50 edits undo back to the exact starting state. Each result passes level 1 of the validity check.
  - After each insert, delete or move, every total that covers the changed rows is right, even when none of its old cells changed. A formula typed into the new rows still means what its author saw.
  - Inserting a row is refused, with the part named, when a workbook holds content that may contain positions we cannot read.
  - A row that does not exist, or that is named twice, is refused, and nothing changes.
  - Delete rows that a name, a chart, a conditional format and a dropdown use, then undo. All of them are as before.
  - Renaming or deleting a sheet that a pivot table reads is refused, and so is typing inside the table.
  - Cells are merged with one value outside the first cell, with several, and over a pivot table. Nothing is lost that the person did not confirm.
  - Every edit that rewrites a cell follows [the rules for writing](specs.md#what-may-be-written-where), also one that is about something else, such as `setTable` with a formula in its first row.
  - A missing result never becomes a number, whichever edit freezes it, and an old one only with a person's yes.
  - The situations K22 to K25 in [known-gaps.md](known-gaps.md): what a deleted row, a new heading or a renamed row changes for the cells around it, and what a formula in a new row uses.
  - **Excel makes the same edit.** We insert a row in the largest model in both, then compare every formula and every result.
- **Done when:** the comparison with Excel has no unexplained differences, for inserting and deleting both rows and columns.

### 1.5 Server, history, snapshots

- **Where:** `server/store/`, `server/actions/`, `server/http/`.
- **Builds:** the database tables, [with each organisation kept apart](implementation-plan.md#organisations-are-kept-apart-by-the-database), the path every change takes, one server per open file, snapshots, restore and undo. Also the list of actions, with the HTTP API and the TypeScript client made from it, because the editors use them from here on.
- **Starts from:** [experiments/database](../experiments/database/README.md).
- **Checks:**
  - The script reads the tables and finds one that we left unprotected on purpose. A query that forgets to say which organisation sees nothing.
  - Two files with the same cell addresses and other numbers are edited at the same moment, 10,000 times. Neither ever shows a number of the other. The same with one edit in each, in turn.
  - Stop the server by force at each step of saving a change. Nothing that was confirmed is lost, and nothing is saved twice.
  - Two servers try to save the same revision. One wins and the other is refused.
  - A server freezes until it loses a file, then wakes up and tries to save before the new owner has saved anything. It is refused.
  - A restore is refused when the file has changed since the person looked at it. Undoing an old edit is refused after its author typed over it.
  - A result that was out of date or missing is still marked so after closing and reopening.
  - Circular loops use the server's recorded values in every browser and in every replay.
  - Sending the same change again returns the first reply.
  - Typing twice in one cell before the server replies works, and so does pressing undo twice.
  - Delete a row, save, reload, then undo. The row and every formula that used it come back.
  - A new engine version opens old history as it was then. We change a function and what `OFFSET` reads, on purpose. The numbers and the sources stay the same. Unit 1.10 repeats it with another order for sorting.
  - Two people who happen to use the same `changeId`, or the same name for a request, never get each other's reply, and never undo each other's work.
  - Replaying the history from any snapshot gives the same file, including circular loops.
  - An agent reads a total, someone changes a cell far away that moves it, and the agent's edit is refused. The same when a row is added to a range it read.
  - An agent reads a number in one file and writes it into another, while the first one changes. The edit is refused, also when the agent said nothing about what it read.
  - A repeated request does nothing twice, after a restart and after a year. The same ID with other content is refused.
  - One undo takes back a request that changed several files, also when the request changed one cell more than once. The server is stopped at each step, also after the save and before the others are told. All of it is undone, or none. An edit of that request that arrives late is refused.
  - [Every order of events](../experiments/database/README.md) with three files on their own servers is tried with the real ones, also with a third file that joins late and messages that come twice.
  - Two files whose cells have the same names are open at once, with different content. Nothing that one keeps in memory ever answers for the other. The lint rules stop most ways to write this mistake, and this test is for the rest.
  - [A session comes only from the row that the person confirmed](implementation-plan.md#organisations-are-kept-apart-by-the-database). Someone who works for two organisations has a session in each. A wrong route that names the other organisation gets nothing. Each key opens its own organisation and never the other. The account that answers people and agents cannot start a session or take a job. A key that has run out, one that was ended, and a proof that was kept from an earlier transaction open nothing. No function takes a person or an organisation as an input.
  - Every query is read by the database itself, and uses only the tables that its file may use.
  - A background job keeps files right after its author has left. A job that somebody asked for has the rights of the session that asked, no more, and is dropped when that session ends. A long one, such as a large PDF, cannot keep one transaction open. So a worker shows its claim again before it saves, and the database asks again whether the session and the person's access still hold. So an export that an agent asked for stops when the person disconnects the agent.
  - **An edit is judged by what its author had seen when they wrote it.** It arrives after a second read of the same request has seen the new number. It is refused. The same when it is sent again after a lost reply, and when an agent has several calls on the way at once. It reads the total and something else at the same time, and gets only the second reply. Then it writes about the old total, and names only that reply. Refused, K34 in [known-gaps.md](known-gaps.md). An agent that names everything it was given is never refused for what nobody changed. An edit without its `seen` is refused.
  - The hold on a file, for an undo of several, belongs to one undo, one ownership number and one revision, and all three are checked again when it saves. Two undos of one request start at once. An old "yes, you may hold it" arrives after the hold has ended, and opens nothing.
  - An undo names one request or a list of changes, in two fields of their own, and never a mixture.
  - Answers that overtake each other are drawn right, K26 in [known-gaps.md](known-gaps.md).
  - A number that comes late never replaces a newer one, and a gap in the stream is noticed and filled.
  - `TODAY` moves in a step of its own before the first edit of a new day. `NOW` joins in 1.11.
- **Speed:** a one-cell edit is confirmed in under 50 milliseconds, for 95 of every 100 edits, with the database on the same machine.
- **Done when:** all of them pass, each fault having its own exact test, and an hour of random faults finds nothing new.

### 1.6 Drawing the grid and charts (your review)

- **Where:** `draw/`, `sheet/layout/`.
- **Builds:** fonts and text measuring, the grid, borders, number display, frozen panes, hidden and grouped rows, bar and line charts, page setup, and the three painters. The PDF painter gives us PDF export. Charts in spreadsheets are shown here, and become editable in 2.3.
- **Checks:** the page check on chosen sheets from each model, for the PDF, the PNG and a picture of the real page in Chrome, each on its own. Anything drawn approximately is listed by name. Conditional formats join in 1.10.
- **Speed:** no frame is missed in 300 while scrolling the largest sheet in Chrome, at full speed and with the processor slowed four times. Each gap between two frames counts by itself, K30 and K31 in [known-gaps.md](known-gaps.md). The [throwaway test](front-end.md#how-a-frame-is-made) did this with plain cells. Styles and charts are new here. The first sheet shows within 5 seconds.
- **Done when:** every displayed value matches Excel's, and our picture score is at least LibreOffice's on each chosen sheet.

### 1.7 Editing in the browser (your review)

- **Where:** `sheet/editor/`, `draw/editor/hooks/`, `react/`.
- **Starts from:** the ways of checking in [experiments/front-end](../experiments/front-end/README.md).
- **Builds:** selection, typing, the formula bar, copy and paste to and from Excel, paste special, fill, formatting, find and replace, keyboard shortcuts, and the hidden copy for screen readers. Also `pnpm drive` and the first [list of what the product can do](codebase.md#seeing-it-work), which every later editor adds to, and all the [checks for correctness and speed](front-end.md#how-we-know-it-is-correct).
- **The text field is a real one,** so the ledger grows: insert, delete, replace, select, compose, paste, shortcut and cancel are each an intention of their own, with planted mistakes.
- **Checks:** browser tests of 30 common tasks, by mouse and by keyboard. Typing in Chinese and Japanese. Copying a block into real Excel and back. Every state of the editor is tried. After each of 10,000 random steps, the simple model, the picture and the copy for screen readers agree. Each kind of mistake that we planted in the throwaway test is planted again and noticed. So are K26 to K32 in [known-gaps.md](known-gaps.md): a digit covered in the formula bar or in a question, a late frame that is caught up, a part that is drawn again one frame later.
- **Speed:** a typed character appears within 50 milliseconds. All the [other limits](front-end.md#performance-checks-in-every-build) hold, and the comparison with the main branch runs from here on.
- **Done when:** the tests pass, and you have finished a small model without help.

### 1.8 Live editing (your review)

- **Where:** `server/live/`, `react/`.
- **Builds:** the live connection, who is where, locks, reconnecting, and putting every browser in the server's order.
- **Checks:**
  - Five simulated browsers make 10,000 random edits with delays, lost messages and reconnections. All five end up identical.
  - The same test includes two people inserting rows at one place, and one deleting a row the other is using.
  - Someone who disconnects loses their locks within 10 seconds. Someone who pauses to think keeps theirs.
  - Two servers never both accept edits to one file, even when one is stopped by force.
  - Two people typing in the same cell never overwrite each other silently.
  - Two people add the same row inside one total, before either sees the other's. The second is asked. Two empty rows are both accepted.
  - One person changes a column to thousands while another types a number in millions. The number is refused, and the text is kept. The same for a filled row that goes in between two others, for a formula, and when words are taken out of a label.
  - All [51 situations](../experiments/core-types/conflicts.mjs) run with the real edits.
  - A typed text keeps its lock until the server has accepted it, also when the person has moved on.
  - A lock that arrives for an attempt that the person gave up is given back, and does not count for the next one, K27 in [known-gaps.md](known-gaps.md). The situations K22 to K25 run live, in both orders.
  - Two servers both hold a live lock on one cell while the file changes hands. Only the new owner's counts.
  - An open file with a live connection, and nobody doing anything, uses no more than the limit for resting.
  - **Every order is tried** for a few people, a few edits, one lost message and one change of server, with the real code. Random tests cannot promise that.
  - A file changes servers while two people hold locks. Each keeps the text they typed, and only one gets each lock.
- **Done when:** the simulation passes with 100 different random seeds.

### 1.9 Sign-in, sharing, roles (your review)

- **Where:** `server/access/`, `react/`.
- **Builds:** everything in [section 12](implementation-plan.md#12-organisations-sign-in-sharing-and-search) except search, copying and sharing between organisations. The last is [a future plan](implementation-plan.md#later-sharing-between-organisations). Supabase runs on this Mac in Docker until you have an account.
- **Checks:** a table of every action, role and kind of sharing, built from the list of actions. Every way to widen access is tried by someone who may edit but not share. A viewer's live connection is recorded and searched for text that only editors may see. Someone who belongs to two organisations never sees one while working in the other. The function that answers [may everybody here see this there?](implementation-plan.md#copying) is built here, because sharing and moving need it. It is tried with invented parts, for each role in one file with each role in another. Real notes, numbers and charts join in the units that build them. An agent is connected for reading only, and a call that would change something is refused. A download link that was handed out stops working when access ends. Someone who lost access repeats an old request, or tries to undo one, and gets "not allowed".
- **Done when:** every refused case is refused, and removing someone closes their open editor within 1 second.

### 1.10 Sort, filter, rules, comments, page setup (your review)

- **Where:** `sheet/edits/`, `sheet/editor/`.
- **Builds:** each feature as its own small change, in that order. Conditional formats are calculated and drawn here. Goal seek and links to other workbooks come last.
- **Checks:** all the checks for each feature. For sorting, Excel makes the same sort and we compare, and the edit records where each cell went. Old history with a sort in it opens as it was, with an engine whose order for sorting we have changed on purpose. A numbers-only copy and a CSV show every old number with its mark, or wait.
- **Done when:** each feature passes before the next begins.

### 1.11 The other 200 functions

- **Where:** `sheet/formulas/`, one file for each function, and `sheet/calculator/`.
- **Builds:** group 2 of [formula-coverage.md](formula-coverage.md), in groups of related functions. **First a piece of the calculator:** names that live inside a formula, for `LET` and `LAMBDA`, and results that spill into neighbouring cells. Six functions need it, and it passes its own checks before them.
- **Checks:** every function's cases match Excel. Then 10,000 random formulas, nested up to 64 levels, match Excel too. Functions that change by themselves are checked by rule. With `INDIRECT`, the 10,000 random changes from 1.3 run again, and a sheet, name or table that it points to is added and renamed. The [four ways of writing into or beside a spilled result](specs.md#what-may-be-written-where) match Excel, and so does merging cells across one. `NOW` and random numbers move together with `TODAY`. Each function says whether it passes every error on, and [what we write into a download](implementation-plan.md#formulas) is tried in Excel for each that says so.
- **Done when:** all 235 pass. Nothing ships before this passes. If one cannot be made to match, you decide whether to drop it from the list. An agent cannot.
- **After the first version:** [formula-coverage.md](formula-coverage.md#group-3-everything-else) is the list of what Excel has and we do not. We add functions from it in the order customers need them.

### 1.12 Workspace beside the chat (your review)

- **Where:** `react/`, `app/`.
- **Builds:** [section 11](implementation-plan.md#11-front-end-sdk): the workspace with tabs, and panels for history and comments, the file card for chat messages, `useOffice()`, theming, and a sample chat application. The sample uses a scripted agent until the real tools arrive in 4.3. Only spreadsheets open here at first. Slides join in 2.4, tracing in 2.5, documents in 3.3 and the review panel in 4.1, each with its own tests. So 2.4 is the unit that shows that a second editor loads only when it is needed.
- **Checks:**
  - Browser tests of the whole loop: ask in the chat, see the file open and change, edit a cell by hand at the same time, undo the agent's work, and ask about a selected range.
  - Typing in the chat never changes a file, and shortcuts in a file never reach the chat.
  - 40 files are opened and closed. Nothing is left behind in the page, and the memory goes back to where it was.
  - The workspace is placed in three sample pages with very different styles. Neither side changes the other's appearance.
- **Speed:** a page with only a chat downloads less than 30 KB of our code. Each editor loads when its first file opens. No request waits for another, apart from a short list, and nothing on the page jumps while it loads.
- **Done when:** you have edited a model beside a chat, and a new sample application needs fewer than 20 lines to add the workspace.

### 1.13 Sensitivity tables (your review)

- **Where:** `sheet/edits/`, `sheet/formulas/`.
- **Builds:** calculating, creating and changing them. This waits for a model that has one, and nothing except the release waits for it.
- **Checks:** all the checks for an edit, and Excel's results for one input, two inputs and a table that depends on a loop.
- **And:** sorting, filling, pasting and replacing text across such a table are each refused, or move it whole. Making it smaller, or taking it away and keeping its last numbers, follows the same rule as [every other result that becomes a number](implementation-plan.md#formulas).
- **Done when:** your file's tables match Excel after changes to each input.

### 1.14 Software factory: from report to checked fix (your review)

- **Where:** `checks/factory/`, and the settings of the repository.
- **Builds:** [factory.md](factory.md): the form for a report, the steps an agent follows, the checks that a fix must pass, the record of mistakes, and the nightly run. The nightly run also lets a tool called Bombadil use the real editors at random, and compares the main branch with the last release. It starts once there is an editor, a server and roles to repair.
- **Checks:** a drill. A script plants 20 known faults in finished code, and each is reported in plain words, as a customer would. Ten more reports must be refused: wishes, things Excel does too, faults that cannot be repeated, hidden orders, and requests to change an expected answer. The same kind of mistake is reported twice, and the second fix is not merged until something prevents a third. Code that comes out of a report runs without secrets and without a network.
- **Done when:** at least 16 of the 20 are found and fixed at the cause without help, every serious one is fixed or stopped, none of the 10 changes any code, nothing that passed before fails, and you have read the fixes. The drill is repeated whenever the model or the instructions change.

### 1.15 Folders and the files panel (your review)

- **Where:** `core/folders/`, `server/actions/`, `react/files/`.
- **Builds:** [folders](implementation-plan.md#folders) as rows in the database, "My files", folders in `create`, `search`, `fetch` and `delete`, the [files panel](implementation-plan.md#the-files-panel), and the bin with its button to bring things back.
- **Starts from:** the tables and the one function in [experiments/database](../experiments/database/README.md).
- **Checks:**
  - 10,000 random edits by several people at once. No folder is ever inside itself and no file is ever lost. An undo of any earlier change puts everything back, or is refused and changes nothing.
  - A person who cannot open a file never learns that it exists from a folder: not from a count, a refused removal, a deletion, the history or an undo. The numbers of the changes [can show that something happened](implementation-plan.md#folders), and nothing more.
  - Someone tries to undo a change to a file that they cannot see. The refusal is the same as for one that does not exist. If a change moved several files and the person can no longer see one of them, nothing moves, K33 in [known-gaps.md](known-gaps.md). A hidden file moves back only with the folder it was deleted with.
  - A folder is approved for deletion, and then one of its files is edited, renamed or moved, or the person loses their role while they wait. Nothing is deleted.
  - **Not from the time a reply takes, when reading.** For opening, listing, searching and "not found", the query does the same work whether or not a hidden file is there, and a test confirms that from the database's own plan. Then 2,000 replies of each kind are timed. The test has to show that the typical difference is under 1 millisecond. Not finding a difference is no proof, because a test that is too small finds none either.
  - **Deleting a folder is different,** because moving hidden files takes work. With a few, the difference disappears in the rest of the work. A thousand could be felt. We accept that and say so here: it would tell someone who may delete the folder that it held more than they saw.
  - Every way of moving a file is tried by someone who may edit but not share. Who can open it never changes.
  - The whole panel works with the keyboard alone.
- **Speed:** a workspace with 50,000 files opens in under 1 second, and a folder in under 0.1 seconds.
- **Done when:** a person sorts five files into a folder for each client in the panel, a program does the same through the client, and one undo puts each back. An agent does it in 4.3.

## Step 2: decks

### 2.1 Slide layout (decision point)

- **Where:** `draw/`, `deck/model/`, `deck/layout/`.
- **Builds:** text layout with bullets, spacing, columns and shrink-to-fit. Themes, master slides and layouts. Shapes, lines, pictures, groups and tables, for display.
- **Starts from:** the standard's drawing instructions for 187 preset shapes.
- **Checks:** the page check on every slide of your decks, and on a fixed set of at least 60 public decks that cover text that shrinks, Chinese and Japanese, rotated text and tables. Two or three decks from one template would prove little. Chart areas are left out of the score until 2.3.
- **Done when:**
  - At least 98% of lines break at the same word as in PowerPoint.
  - Our average picture score is above LibreOffice's, and no slide is worse than LibreOffice's without a listed reason.
- **Decision:** if we miss this, hosted PDFs and agent pictures use LibreOffice in a separate container until we pass. The rest of step 2 can continue.

### 2.2 Slide edits, tables, pictures, notes

- **Where:** `deck/edits/`, `deck/file/`.
- **Builds:** one file per edit: add a slide from a layout, duplicate, delete, move, hide, text, shapes, position, style, pictures, tables, notes, group and align.
- **Also builds:** the [one function that carries content from one file to another](implementation-plan.md#copying), because slides are the first thing that people copy between files.
- **Checks:** random chains of 1 to 50 edits undo exactly and pass levels 1 and 2 of the validity check, each step saved and opened again. Someone who may only view a file copies from it, and the copy holds nothing more than they could see. Copying a slide also copies its pictures, so editing the copy never changes the original. Its charts come along as they are, and changing or cleaning them follows in 2.3. Its notes go along only if [everybody who will see them may see them in the source](implementation-plan.md#copying). Ana edits both decks, Ben only views the first. He never finds its notes in the second, and the reply told Ana that they stayed behind.
- **Done when:** 100 edited decks open in PowerPoint without repair, and untouched slides are identical to the original.

### 2.3 Charts (your review)

- **Where:** `draw/charts/`, `deck/edits/`, `sheet/edits/`.
- **Builds:** the chart model, the one writer for chart files, the six finance charts, and column, bar, line, pie and scatter. Also the panel where people edit a chart, which all three editors share. [Section 6](implementation-plan.md#6-decks-and-charts) explains the design.
- **Checks:**
  - **Long chains of chart edits.** At least half start from charts that Office made, including 43 in your models and 40 we have found in public test files. More come from the decks and reports in 0.6. Each chain makes 1 to 30 random edits: add a chart, change its data, add, remove and reorder series, change type, add a second axis, change titles and labels, copy the slide, undo. **After every edit the file is saved, opened again and checked at level 1,** because someone may download it at that moment. Level 2 runs at the end of each chain and on one step in five before it. In the fixed chains it runs on every step. We run 200 chains on every change to chart code and 10,000 before this unit passes.
  - When a chain fails, the test finds the shortest version that still fails and keeps it as a permanent test.
  - The chart, its embedded workbook and its saved numbers always agree.
  - Everything that was not edited is unchanged, including trend lines, error bars and the workbook's other sheets.
  - A chart whose error bars read their sizes from cells: change its data, order and type. Each edit either moves the error bars correctly or is refused.
  - The page check runs again on every slide, now with charts included.
  - Sort, insert, delete and move cells under a chart with one red point. The red point stays with its company.
  - A scatter chart of two companies with different dates keeps each point's own x and y.
  - Removing a series leaves the other colours and legend entries as PowerPoint would. The number of a removed series is never used again, also after undo and reopening, K01 and K02 in [known-gaps.md](known-gaps.md).
  - A slide with a chart is copied, and the copy is changed. The original stays as it was. A viewer copies one, and no workbook comes along that they could not have opened.
  - Shapes on a sheet stay in place when rows are inserted, and a link on them still works.
- **Done when:** all 10,000 chains pass, every file in the [fixed collection](implementation-plan.md#14-how-we-test) opens in PowerPoint and Excel without repair, every chart label is correct and beside its own bar, and Edit Data shows the right numbers in each of the six finance charts.

### 2.4 Slide editor (your review)

- **Where:** `deck/editor/`.
- **Builds:** select, move, resize, align and type on the slide, tables, pictures, charts, a list of slides, notes, and locks on shapes.
- **Checks:** browser tests of 30 common tasks. The live editing simulation from 1.8, run on a deck. All the [checks for correctness and speed](front-end.md#how-we-know-it-is-correct), with the deck's own states and limits.
- **Done when:** you have built a five-slide deck from a template, in the workspace beside the chat.

### 2.5 Links, out-of-date marks, tracing (your review)

- **Where:** `core/links/`, `server/`, `react/`.
- **Builds:** pasting a linked number, table or chart. Marking it when its source changes or goes out of date, updating it, uploading a filing, showing it and citing a page in it, the trace panel, and the source report.
- **Checks:** links survive inserting rows, sorting and renaming sheets. A trace from an old version shows the source as it was then. A trace stops at a file the reader may not open, and does not reveal its name. A linked number that has changed is not updated until a person agrees, if some readers of the deck cannot open the model. The same for an agent is proven in 4.3, where approvals are built. An unrelated edit marks nothing. A formula replaced by the same number does. A missing number cannot be linked, and a link to one that goes missing shows no number. Removing such a link is refused until somebody types a real number. The third question of copying is asked for links and linked charts, and again when the deck gets new readers.
- **Done when:** a number on a slide traces to its input cell in one of your models, and from there to a page in a PDF. The source report lists every other typed number in that model and deck, with who typed it. Reports join in 3.3.

## Step 3: documents

### 3.1 Document model and edits

- **Where:** `doc/`.
- **Builds:** paragraphs, styles, lists, tables, pictures, charts, headers, footers, footnotes, captions, references, web links and comments.
- **Checks:** the same checks as 2.2, on your reports.
- **Done when:** edited reports open in Word without repair, and **`core` did not need to change**. That proves a new artifact type can be added cleanly.

### 3.2 Page layout

- **Where:** `doc/layout/`.
- **Builds:** lines, pages, tables across pages, footnotes, page numbers and the table of contents.
- **Checks:** changing a heading on page 30 updates the table of contents on page 2. The page check, plus the number of pages and the first and last line of each page, against Word.
- **Done when:** at least 80% of your reports have the same number of pages as in Word, every difference is listed, and no number or label is missing or cut off on any page. BetterOffice reports 87%, and LibreOffice 76%, on BetterOffice's own files.

### 3.3 Document editor (your review)

- **Where:** `doc/editor/`.
- **Builds:** typing across pages, styles, lists, tables, headers and footers, footnotes, comments, linked numbers, accepting and rejecting tracked changes, and locks on paragraphs.
- **Checks:** browser tests of 30 common tasks, the live editing simulation, and the [checks for correctness and speed](front-end.md#how-we-know-it-is-correct). A spreadsheet, a deck and a document are moved between folders together.
- **Done when:** you have finished a two-page report with a linked number in it, with the model open in another tab. The source report covers it.

## Step 4: agents

### 4.1 Drafts, merging, review screen (your review)

- **Where:** `core/merge/`, `server/`, `react/`.
- **Builds:** [section 9](implementation-plan.md#9-drafts-merging-and-conflicts).
- **Checks:** random edits on both sides. Merging them in either order gives the same result, or the same list of conflicts. One thing may differ: if both sides insert rows in one gap, the server's order decides which come first, so there the test compares the rows and not their order. That alone is not enough, because a wrong merge can be wrong both ways round. So 200 pairs also have an answer written beforehand. Two different numbers for one cell always reach a person, unless that person handed the choice to the agent. Both orders get the same clock, random numbers and starting values. Seven exact cases are tested by name:
  - A draft converts a model to thousands, and one input is in conflict. Nothing goes in until it is decided.
  - Main sets a cell to zero and the draft divides by it. The person sees the new error before the merge.
  - Main moves on while the person is reviewing, or the draft does. The check runs again.
  - Both sides add the same row inside one total. A person sees it before it is counted twice.
  - The draft wrote a sentence about a total that main has since changed. A person sees it.
  - Main changes the heading from millions to thousands, as plain text, and the draft adds a line in millions. A person sees it.
  - Main raises a price and the draft raises a volume. The person sees the revenue that nobody has seen yet.
- **A draft of several files** runs through [every order of events](../experiments/core-types/publish.mjs) with the real code: a model and its deck, somebody who works beside them, a circle of files, and two reviewers who may each edit only one of them. An undo that does not fit becomes such a draft.
- **A draft keeps what each edit was written from.** The author reads the model again after it changed. The sentence about the old total is still a clash.
- **Nobody sees a draft too early.** Ben may edit the deck and may not open the model. He looks for a new number in every way he has: before the draft is sent, while somebody is asked to confirm it, after the value changed during the review, and after the draft was rejected. He finds it only if it was confirmed for the readers of the deck. **The model itself changes while the draft is under review,** so its number in the deck would change as well. Nobody who waits for the review sees the new one. The draft goes back to its author first. The same when the deck is shared with more people, or somebody joins a team that can open it. Where a team or the whole organisation can open the deck, the page that asks says so in those words, and does not list only the people who are in it today. The same for speaker notes, comments and everything else that an edit carried over, and for every mixture of roles.
- **Done when:** no merge in 10,000 random cases goes in halfway, or changes a number that neither side changed, apart from formulas that depend on a change.

### 4.2 Search

- **Where:** `server/search/`.
- **Builds:** keyword and meaning search with permissions inside the query. Each entry has the least role that may see it, so a viewer never finds a speaker note or a comment.
- **Checks:** 100 finance questions about the invented files, written before the search is built, each with the place it should find.
- **Deleted text:** remove a paragraph or replace its text, share the file at once and search for the old text, with the background job delayed and then run out of order. It is never found.
- **Drafts** may be built at the same time, in 4.1. Unit 4.3 needs both, and tests there that search never finds a draft.
- **Speed:** results within 0.5 seconds across 10,000 files, for 95 of every 100 searches.
- **Done when:** the right place is in the first five results for at least 90 questions.

### 4.3 MCP server, approvals, and the whole action list

- **Where:** `core/actions/`, `server/actions/`.
- **Builds:** [section 10](implementation-plan.md#10-one-list-of-actions-mcp-server-and-api). The list itself, the HTTP API and the client exist since 1.5, and each unit has added its own actions. This unit adds the MCP server, the approval page, large uploads and looking up edits, and proves that nothing is missing. It runs on this Mac at this point.
- **Checks:**
  - 50 written tasks on the invented files, such as "add next year to this model, then update the deck" and "put these files into a folder for each client". Each is run by an agent that sees only the tools, and scored by the checks above, not by a model's opinion.
  - The same 50 tasks' calls, replayed through the API, give the same files and replies.
  - The tasks are in `packages/checks/src/server/tasks-in-models.ts`, `tasks-in-decks.ts`, `tasks-in-documents.ts` and `tasks-between-files.ts`: what is given, what the person asks, one script that does it, and what is true of the files at the end. `finance-tasks.test.ts` runs every script over MCP and over HTTP. A real agent gets `given` and `asked` only, and is judged by the same list at the end. That run is still to be done.
  - The sample chat from 1.12 now uses a real agent, and its browser tests still pass.
  - The person disconnects the agent while an export that it asked for waits in the queue. Nothing is exported. An agent in Gil's session for Acme never reaches Bolt, whatever it names.
  - An agent has several calls on their way at once, and they arrive in every order. No sentence about an old number is saved after the number has changed.
  - Every button and menu item in the editors is matched to an action or an edit. Controls that change only the screen, such as opening a panel, are on a short list. Anything else fails the check.
  - An approval is used for another file, for another list of files, used twice, used late, after the person lost their right, and after the file changed. Each is refused.
  - An agent updates a linked number that would show people something new, and repeats an upload whose address has ended. The first waits for a person, and the second is refused.
  - A file that tells the agent to share or delete something changes nothing without a person's approval.
  - One edit that changes 50,000 results gets a short reply, and the agent can page through the rest. Losing that reply and sending the edit again changes nothing twice.
- **Done when:** at least 45 of 50 pass, all the added checks pass, and no failed task leaves a damaged or half-edited file.

### 4.4 Uploads coming back from Office (your review)

- **Where:** `core/`, `ooxml/`, `server/`.
- **Builds:** the hidden property that says which artifact and revision a download came from, matching rows, shapes and paragraphs to the old ones, and opening the upload as a draft.
- **Checks:** Excel, PowerPoint and Word each edit a downloaded file while someone else edits the live one. Nothing from either side is lost without a conflict being shown. A row is renamed, gets a new number and moves down, and its link still finds it or is flagged. A pivot table changed in Excel is taken over, or shown as a conflict if it changed here too. Two identical rows, where one was changed in Excel and one online, become a conflict and not a guess. Links survive a download and upload.
- **Old numbers:** the `#N/A` and the notes that we wrote are recognised, and are not taken for somebody's work. If Excel has calculated the cell in the meantime, its result is taken over. A cell that went out as a fixed `#N/A` gets its formula back, unless somebody typed something there.
- **Done when:** links survive in every test file, or are flagged. None point to the wrong place.

### 4.5 Permission attack tests, and everything once more

- **Where:** `checks/access/`.
- **Builds:** a restricted file holding unique marker words, and an agent that tries to find them through every route: search, traces, links, history, exports, pictures, error messages and response times. Downloads are unzipped and every part is read, including the workbooks inside charts. A viewer's agent also tries every way to carry content away: copying the file, a chart or a shape, making a file from it, updating links, restoring, merging, exporting, and reading drafts of others. Response times are compared as in 1.15.
- **Also runs again,** now that uploads can come back from Office: the comparison of the editors, the tools, the API and the client from 4.3, with its 50 tasks.
- **Done when:** no marker appears anywhere, and a missing file and a forbidden file give the same reply.

### 4.6 Stable contracts

- **Where:** `server/contract/`, `checks/contracts/`.
- **Builds:** [contracts.md](contracts.md): saving the contract of each release, dates as versions for the HTTP API, converters at the edge, the headers that announce an end, the record of which customer still uses what, and the replay of recorded requests. Recorded requests hold invented data only. The same comparison covers the live messages, the React components and the shape of recorded changes. The client learns to ask an older server what it supports.
- **Starts from:** the script from 0.1, which has compared every change since then.
- **Checks:**
  - 40 changes are made on purpose, half of them breaking. Each breaking one stops the build, and the message says which customers it would hurt and how to add it safely.
  - An old client and an old MCP connection run the 50 tasks from 4.3 against a newer server, and get the same files.
  - Two contract versions are released in a test, with a converter between them. The old one answers as before. Then the converter is broken, and the check fails.
  - The official MCP tests pass for each protocol version we serve.
  - Something new is announced and used, and the release goes back. The old server still offers it, carries it out, shows it and undoes it, because the [list of what was announced](contracts.md#what-blocks-a-release) is kept outside the program. Unit 5.2 proves that it also survives a restore. A release that takes something off that list is refused.
  - A browser page from the last release keeps working against the new server, with a lock held. Histories from each earlier release open with the numbers they had.
  - This month's client talks to a server from an earlier release, as at a company that runs its own.
- **Done when:** all seven pass. The promise applies from unit 5.3, with the first outside customer.

## Step 5: shipping and the Claude plugin

[hosting.md](hosting.md) explains how it runs in each place, and how people buy it.

### 5.1 One package that runs anywhere

- **Where:** `server/`, `app/`.
- **Builds:** one container that runs the service, a file that starts it with everything it needs, the licence key, published packages, keys and documentation for the public API. One bundle holds everything for a first start without internet. Limits on how much one person or agent may ask for. All of it on this Mac.
- **Checks:** on a clean computer, a person follows the guide and has the service running with their own sign-in. The same tests pass with a plain Postgres and another file store in place of Supabase. One organisation can never reach another's data, also when both use the same server at once. A licence that ended months ago still allows reading and export, and deletes nothing. Every bundled library allows paid redistribution.
- **Nothing is left over:** the script for [releases](#what-is-complete-at-each-release) runs here for the first time, for every line up to this unit. The complete tests for access, for the same answer in every way in, and for contracts run once more, because 1.11 and 1.13 may have joined after 4.5 and 4.6.
- **The licence** ends while the server is running. The computer's clock is [set back and far ahead](hosting.md#stage-3-run-by-the-customer), with a restart in between, and is put right again. An edit that was [received and written down](hosting.md#stage-3-run-by-the-customer) before the end is finished. The server is stopped just before and just after that moment. Before it, the text stays in the browser. Taking away access and exporting still work.
- **Done when:** all three ways pass the same tests here.

### 5.2 Our hosted service (your review)

- **Where:** `server/deploy/`.
- **Needs from you:** the accounts in [hosting.md](hosting.md#stage-2-our-hosted-service). Nothing goes online before that, or without your yes.
- **Builds:** the same container on Cloudflare, with Supabase in Singapore, and the [small piece that finds the right server](hosting.md#stage-2-our-hosted-service) there. A copy for testing and a live one, both made from files in the repository. Backups, the [second record](hosting.md#stage-2-our-hosted-service) of what must never come undone, and the script that applies it after a restore. Alerts, and releases that reach a few customers first and go back by themselves if errors rise.
- **Checks:**
  - A container is stopped in the middle of 100 edits. Nothing that was confirmed is lost, and browsers reconnect by themselves.
  - Database and stored files are restored into an empty project. Every file, old version, attachment and source is compared, including deleted and restricted ones.
  - After the backup, someone leaves, an approval is used and a file is deleted for good. Then the backup is restored. None of the three comes back when the doors open. The server is stopped between writing to the second record and to the database, and the check after a restore shows that entry. An entry is taken out of the middle of the record, and then only the last one. Each time the service stays closed. The same backup is restored twice, and the two get different generations. A restore from before an announcement still offers what was announced.
  - After a restore, every old session, link, page of a reply, approval and revision number is refused.
  - Both named servers are asked which version they run, and the answers are different during a release and the same after it.
  - Each line of the table [what is in Singapore](hosting.md#stage-2-our-hosted-service) is checked against the live service.
  - A bad version is released on purpose to the test copy. Files are edited with it. It goes back without anyone acting, and the old version opens those files, edits them and shows every revision.
  - Someone with an address outside our own team signs up, and the email arrives.
  - The time for a save is measured from Singapore, with the container wherever Cloudflare puts it.
- **Done when:** all the tests from 5.1 that are about behaviour pass against the test copy. Those about starting on an empty computer or without internet belong to 5.1 alone. And 95 of 100 saves take under 0.3 seconds. If they do not, the same container moves to a company with a Singapore region.

### 5.3 Our own app: trial, plans, payment (your review)

- **Where:** `app/`, `server/plans/`.
- **Builds:** sign-up, the trial, plans with their limits, a limit on requests for each person, app and organisation, payment on pages hosted by a payment company, and moving a customer between hosted and self-hosted. The sample chat from 1.12 becomes the chat in our app, with a real agent.
- **Checks:** every limit is reached by two requests at the same moment, and exactly one passes. An agent stuck in a loop sends 1,000 requests in a minute. It is told `too_many_requests` and when to try again, and nobody else gets slower. Messages about payment arrive late, twice and in the wrong order, and the plan is still right. A trial ends while someone is typing. What was written down before the end is saved, and the rest stays on the screen. The server is stopped on both sides of that moment. A customer moves from hosted to a fresh installation while people are working. Nobody can edit once the final copy starts, every file, revision, folder and role is compared, and at no moment do both accept edits. Old keys do not work on the new one. **They do not work on the old one either:** after the move, every session, key, agent and download link there is dead, and somebody who is removed on the new server finds nothing on the old. An organisation whose time is up is not deleted while the payment company does not answer. Somebody pays in the second after our last look, and everything comes back. The archive without its key opens nothing, and the app shows the administrator no restricted file. Two messages about one customer's payment are handled at the same moment, and the newer plan wins. Payment runs in the payment company's test mode only.
- **Done when:** someone who has never seen it signs up, gets an agent to build a small model, and downloads it, without help.

### 5.4 Remote server for chat apps

- **Where:** `server/`.
- **Builds:** the MCP server from 4.3 over the internet, with sign-in and a page where the person approves the connection. For companies that run the SDK themselves, the guide to connecting their own OAuth 2.1 sign-in.
- **Checks:** tokens for another service, expired tokens and removed users are refused. A person in two organisations connects an agent to one of them, and the page shows which. The address is changed on the way to name the other. The agent never reaches it. Disconnecting it also drops what it had waiting.
- **Done when:** Claude connects and sees only what the user may see.

### 5.5 Viewer inside a chat (your review)

- **Where:** `react/`, `plugin/`.
- **Builds:** a small viewer with light editing, and a link to the full editor. It uses the same actions as everything else.
- **Standard:** it follows MCP Apps, the official way to show an interface in a chat. Its test host and examples are part of our checks. In a chat app without it, the same action answers with text and a link.
- **Checks:** run in Claude, in one other chat app, and in one that does not support MCP Apps. Where live updates do not work, the viewer asks for changes with `fetch` and `since`. The same tests run with the network blocked.
- **Done when:** a value edited in the chat appears in the full editor, with the right person in the history.

### 5.6 Plugin, skill, developer guide (your review)

- **Where:** `plugin/`, `docs/`.
- **Builds:** the plugin, a skill that teaches an agent good habits, and a guide for developers.
- **Checks:** an agent with no knowledge of the project follows the guide in an empty folder.
- **Done when:** it shows a working spreadsheet in its own app without extra help.

## Stopping rules

| If this happens | We do this |
| --- | --- |
| Partial recalculation cannot be made exact | Recalculate everything on each edit. The test suggests that takes 0.03 to 0.05 seconds on the largest model |
| An editor cannot hold 60 frames with real styles and charts | Find what limits it, and change the design of the drawing. The limit stays |
| Inserting rows cannot match Excel | Stop, and review the model of rows and columns before building the editor |
| Slides score below LibreOffice | Use LibreOffice for PDFs and agent pictures while we improve |
| A chart type keeps failing the long chains | Stop and tell you. Only you can decide to make it display only, and then the list of what we promise changes first |
| A unit needs more than three attempts at the same fix | Stop and question the design, because the assumption behind the fixes is probably wrong |
