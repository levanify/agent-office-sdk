# What exists, and how far it is proven

Built on 18 and 19 December 2026, on one computer. Nothing is online, published or pushed.

**In one sentence:** the first version runs here, with every one of its 241 listed capabilities tested, and it has not been tried in real Excel, PowerPoint or Word, by outside users, or under the load of a hosted service.

## What you can do with it today

| Part | What works |
| --- | --- |
| Spreadsheets, decks and documents | Open, edit, comment, undo, compare versions, work in drafts and merge them. Save as Office files, PDF and pictures |
| Many people at once | Everybody sees changes while they are made. A place is held while somebody types in it. If two people change the same number, a person decides. An agent can suggest, and decides if a person asks it to |
| Agents | 13 tools over MCP, and the same 13 over HTTP. An agent reads, edits, searches, traces and downloads. Sharing and deleting wait for a person |
| Linked numbers | A number in a deck, document or other spreadsheet knows its source cell, and follows it when rows are inserted, sorted or moved. A changed or missing source is shown |
| Access | Each file has its own access. Organisations are kept apart by the database itself |
| Your own application | React parts for the editors beside a chat, or the whole page in a frame. See [the guide](guide/put-it-in-your-app.md) |
| Running it | On one computer, or as a container with a backup. See [how to run it](guide/run-it.md) |
| Trial, plans, deleting, moving out | Built and tested without a payment or email service |
| The factory | Turns a bug report into a checked fix. See [factory.md](factory.md). Its drill with real agents has not been done |

## What was tested

<!-- results -->

## Where it does not reach its own limits

<!-- limits -->

## What is not built

- A connection to a payment company, and the sending of letters.
- Storing files in a service such as S3. They lie in a folder.
- Sites, and sharing between organisations. Both are planned for later.
- Adding a picture to a spreadsheet. Pictures that a file brings along are kept and drawn.
- Structural edits in workbooks with macros. Other edits work.
- Files with a password. They are refused with a message.
- Writing tracked changes into documents. Those in a file are kept and shown.
- Editing text inside a text box of an uploaded document.
- A font for Chinese, Japanese and Korean. Such text is kept, and drawn only if the computer has a font.
- Sheets that run from right to left are drawn from left to right.
- Changes to tools are not announced to connected agents before they take effect.

The known limits of each part are listed where the part is described: [spreadsheets for viewers, decks, charts, documents and the server](implementation-plan.md), [hosting](hosting.md#what-is-not-built), [the factory](factory.md#what-is-not-built), [agents](guide/agents.md#limits).

## What is not proven

1. **Real Office.** Files were checked with Microsoft's own validator, with LibreOffice and against what Excel had saved. Nobody has opened them in Excel, PowerPoint or Word yet. 71 lines of [capabilities.md](capabilities.md) need that.
2. **Functions.** 235 are calculated. For 138 of them we have fewer answers from Excel than we ask for, and for 20 of those none. A workbook with 14,611 calls is ready. It has to be opened and saved once in Excel, and then the answers are compared by a script.
3. **How pages look.** Pictures were compared with LibreOffice only, and no minimum score is set.
4. **Real agents.** The plan asks for 50 tasks done by agents. That costs money and has not been done. One trial with an agent found a list of problems, which are fixed. After that only scripts have played the agent.
5. **Other surroundings.** Windows, Safari, Firefox, touch, screen readers, real keyboards for Asian languages, real sign-in providers, Claude itself or another chat application, and the container on Intel processors.
6. **A hosted service.** Its speed over the internet, and many organisations at once.
7. **A full night.** The random runs passed in short form. Runs of 10,000 steps have not been done.

## What the owner decides

| Question | Why it waits |
| --- | --- |
| May the licensed test models be used to develop a commercial product? | They are licensed research. They never left this computer and are in no commit |
| May the checks look inside the packages? | Our rule says nobody reaches into another package. The checks folder does so in many places, because it plays the part of Excel or damages a file on purpose. Either the rule gets an exception for that folder, or each place gets its own |
| Are the ten exceptions in the product acceptable? | [exceptions.json](../exceptions.json) lists them with a reason each |
| Should lint and types run before every commit? | It changes the settings of the repository and makes each commit slower. See [factory.md](factory.md#a-check-before-each-commit) |
| Should the nightly run have a schedule, and may the drill with agents run? | The drill is 30 runs of an agent and costs money |
| Who compares the files in real Office? | See the first point above |
