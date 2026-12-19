# Agent Office SDK: architecture plan

Written on 18 December 2026, before the building began, and kept up to date with it. [status.md](status.md) says what exists and how far it is proven. Evidence is in [research/](research/). How we will build it is in [implementation-plan.md](implementation-plan.md).

## What it is

An SDK that gives a chat application documents, spreadsheets, slide decks and sites that people and agents edit together. Every artifact has history, permissions, search and a trail back to its sources.

**What makes it different:** click a number on a slide and see the chart, the cells, the formula, the inputs and the source document behind it. I found no product that a developer can embed that does this across spreadsheets, decks and sites.

## Principle

Own every layer that decides what an artifact is and how it changes. Use managed services underneath, and standard libraries for solved problems.

| We build | We use |
| --- | --- |
| The spreadsheet, deck and document engines and editors | Standard libraries for fonts, text shaping, zip and XML |
| Artifact model, history, drafts and merging | Postgres, managed |
| Permissions, search, links and tracing | Cloudflare for running sites |
| Finance charts and number checks | The developer's own sign-in |
| Front-end SDK, agent tools, plugin | |

## How it ships

Decided 18 December 2026: all three of these.

| Way | Who runs it | What the customer gets |
| --- | --- | --- |
| Hosted | Us | Sign up, try it, and use it. Paying customers also build it into their own application |
| Licensed SDK | The customer, in their own cloud | The same service and components under a paid licence |
| API | Us or the customer | Individual features called from an existing application, without our editors |

**People try the hosted app first** (decided 18 December 2026). Then they either build on our service, or buy the SDK and run it themselves. Until the accounts for hosting exist, everything runs on one computer. [hosting.md](hosting.md) has the details.

These are one product, not three. We build a single artifact service. Everything it can do is available through one MCP server and the same public API, apart from [three things that only exist while someone is connected live](implementation-plan.md#what-only-the-live-connection-has). Hosted means we run it, licensed means they run it, and our own editors use that API too.

What this requires from the start:

- Every record belongs to one organisation, and the database keeps them apart. Each has its own people and files. Sharing between organisations [comes later](implementation-plan.md#later-sharing-between-organisations).
- Every part we ship must allow paid redistribution.
- The core must run without any service that only we have an account for. Sites use the customer's own Cloudflare account, or are switched off.

Licence keys, billing and usage limits come last, in units 5.1 and 5.3.

## The design

```
 Your chat app          Claude, ChatGPT, Codex, Gemini
      |                              |
 Front-end SDK                 MCP server (12 tools)
      |                              |
      +--------------+---------------+
                     |
              Artifact service            one Node service
     check access > apply > record > notify
                     |
      +--------------+---------------+
      |              |               |
   Postgres     File storage     Cloudflare
   all records  saved versions   sites and their databases
                     |
               Artifact types
          doc | sheet | deck | site
```

There is one path for every edit. A person typing, an agent calling a tool and a merge all go through the same four steps: check access, apply, record, notify.

### Five concepts

| Concept | Meaning |
| --- | --- |
| **Artifact** | One document, sheet, deck or site. It has a type, an owner and a current revision |
| **Change** | One recorded edit: who, from where, based on which revision, and what changed. Never rewritten |
| **Draft** | A private copy taken at a revision, which can be checked and merged back |
| **Grant** | A person or team's role on a workspace or a single artifact, within one organisation |
| **Link** | A recorded connection between two exact places, such as a chart and a cell range, with the revision of each |

Versions, undo, audit and "who changed this" all come from changes. Tracing comes from links.

### One interface per artifact type

Each type says how to open, save, read, check, search and draw its files, and lists the edits it supports. Each edit is defined once, in one file. The exact interface is in [implementation-plan.md](implementation-plan.md#2-the-core).

A new type, such as a whiteboard, implements this and gets history, permissions, search, tracing and agent tools with no other changes.

### What a developer writes

This is the target, not working code.

```tsx
const office = createOffice({ database, files, auth, types: { doc, sheet, deck, site } })

const tools = office.agentTools(user)   // give these to your agent
<OfficeProvider server="/api/office" getToken={getToken}>
  <YourChat />
  <Workspace />                         // files beside the chat, with full editors
</OfficeProvider>
```

## How each requirement is met

**Multiplayer and locking.** People edit live and see each other. Starting to edit a cell, block or shape locks it until the person finishes or disconnects. The server enforces it.

**Smooth and correct.** The editors use no React effects and reach 60 frames a second. Every build checks what they show, how much they draw and how long they take. See [front-end.md](front-end.md).

**Working beside a chat.** The front-end SDK puts the person's files next to the chat in the developer's own application. People edit by hand with the full editors while an agent works. The chat can open a file at an exact place, and the person's selection can go with their next message.

**Agents.** Small edits state the revision they read, and are refused if the target, or anything the agent read for this request, has changed since. Larger work happens in a draft, is checked, and is then merged.

**Conflicts.** In this order:

1. Edits to different places merge automatically, unless together they could be wrong: the same row added twice, or a number typed in the old unit.
2. Rules for each type settle simple overlaps.
3. An LLM may propose a merge for wording.
4. The merged file is built on the side, recalculated and checked for new errors. Every number that moved is listed.
5. If two edits disagree on a number, a person decides in a review, as with a pull request.

**How a number conflict is reviewed** (decided 18 December 2026):

- The review shows both values, who or what made each one, and where each came from.
- The agent suggests which is correct and says why. The suggestion changes nothing by itself.
- The person picks a value, or presses "Let the agent decide" to hand over what is open in this review. They can take it back at any time, and change what the agent decided until the merge.
- The agent then picks one of the two values and gives its reason, or says that it cannot tell. Then that one stays with the person. It never makes up a third value.
- Until every conflict is decided, nothing from the draft goes in, as with a pull request. A half-merged model can be wrong without showing an error.
- History records who decided. If the agent did, it also records who handed it over, and the choice can be undone.

Handing over covers one merge, not all future ones, and nothing that waits for a person's yes. Only a person who can edit every file of the draft can do it, so an agent cannot give itself permission. If the numbers in the file change, every conflict is decided again, and the handover stays. If somebody changes the draft itself, the handover is over, because an agent could otherwise write a third value into it.

The agent does not decide numbers unless asked, because of how models perform today. In the studies I found, the best models resolved under 60% of real code conflicts correctly. I found no measurements for financial documents.

**History.** Every change can be listed and compared. Restoring an old version adds a new change, so nothing is lost. Undoing one older change works if nobody else has changed the same place since. Otherwise it is treated as a conflict.

**Folders.** People and agents can make folders and subfolders for any type of file. Folders are only for organising and never change who can open something, so an agent can tidy up without risk.

**Permissions.** Artifacts inherit from their workspace unless restricted. The service checks access on every call, including each step of a trace. Placing or updating a restricted number in a widely shared deck triggers a warning, and needs a person if an agent does it. A copy holds only what its maker may see.

**Search.** Each save updates the searchable entries: document sections, a card for each table, slides, and site tables. One query combines keyword and meaning search, and filters by permission inside the query. Search finds the place. The agent then reads the actual cells to get the number.

**Tracing.** Numbers placed on a slide are links to cells, not typed text. The deck can then show which numbers are out of date. Cell-to-cell dependencies come from the spreadsheet engine. No Neo4j: these links are exact and recorded, so a Postgres table is enough.

**Sites.** An agent writes the site's files, and each site gets its own small database. Code and data roll back separately, because restoring data would discard what visitors entered since. Data edits go through our service so they are recorded too.

**Keeping the code healthy.** Agents write and maintain the code. Its structure, types and our own lint rules stop known mistakes, and tests against real Office show whether the result is right. A bug report becomes a failing case, then a fix, and a second mistake of one kind must become impossible. See [factory.md](factory.md).

**Claude and other agents.** One MCP server covers everything: searching, reading, downloading, creating, editing, restoring, merging, sharing and deleting. The same actions are available as an HTTP API. Both come from one definition, so they cannot drift apart. Once customers build on them, updates never break that: we add, and do not change. See [contracts.md](contracts.md). Widening access, deleting and choosing between two numbers wait for a person's approval. The Claude plugin packages that server with a skill. Inside a chat app people get a viewer with light editing. Full editing opens in our own page, because live connections work unevenly across chat apps.

## The engine

Decided 18 December 2026: we build our own engine, and study Univer's architecture rather than use Univer. The reasoning is in [adr/0001](adr/0001-build-our-own-engine.md).

### What we take from Univer's design

| Idea | Why it works |
| --- | --- |
| Separate the user's request, the saved change and the unsaved screen state | Only saved changes need history, syncing and undo |
| Every saved change can produce its own undo | Restore and history come almost for free |
| The engine has no user interface in it | The same code runs in the browser, on the server and for agents |
| Formulas are their own module with a dependency graph | Recalculation can run in the background, and tracing reads the same graph |
| One text model shared by cells and documents | Text editing is written once |

### What we do differently

| Univer | Ours | Why |
| --- | --- | --- |
| Finds a cell by its row and column number | Rows, columns and shapes have permanent IDs | A link from a slide to a cell must survive someone inserting a row |
| Converts Office files into its own format | Keeps the original file and changes only what was edited | Its PowerPoint export drops speaker notes, transitions and animations |
| Many plugins and services wired together | A small core, with one module per artifact type | It has to stay simple enough to change quickly |

### What we can and cannot study

- **Univer's open source code (Apache 2.0)** covers spreadsheets and documents. We read it to learn, and copy nothing from it.
- **It has no slides, charts, Office import and export, or live collaboration.** Those are in the paid edition. Its agreement bans reverse engineering, so we do not download it. Public documentation is fine.
- **BetterOffice (Apache 2.0)** fills that gap as a reference. It has open code for slides, Office files and rendering.

You decided that both are references only. So every engine is our own code, including all 235 spreadsheet functions. Where we learn a habit of Excel from them, we write a case for it and let Excel confirm it.

### What it covers

We do not copy all of Word, Excel and PowerPoint. Features are edited, shown or kept, and nothing is dropped. The full list is in [first-version.md](first-version.md).

### How we know it works

Your 12 unique Excel models are in `test-files/`, with decks and reports to follow. We save a PDF of each from Office to compare against. Every function is specified in [specs.md](specs.md), and its tests are written before its code. We run these checks on every change:

1. **Numbers match.** Excel saves its results inside the file, so we recalculate and compare every cell. A throwaway test worked out about a million results in your models. All but 754 are identical, and those agree to at least 10 digits.
2. **Nothing is lost.** Open and save a file, and the parts we did not touch are identical.
3. **It is valid and opens.** Every file passes our own check and Microsoft's validator, and Office opens it without a repair message.
4. **It looks right.** Compare our picture of each page with the one Office draws. LibreOffice is the score to beat.

### Why Office output looks poor, and what we do

- The OOXML files store inputs, not how PowerPoint lays them out. Implementing the whole spec would still not match Office.
- Many libraries rebuild a file from their own model and lose what they do not understand. We keep the original file and change only the parts we edit.
- Most tools never look at the result. We render each page and show it to the agent before it finishes.
- Start with six native, editable charts: bridge, football field, combo, stacked with totals, line with growth arrow, and scatter.

## Managed services

Decided 18 December 2026: the hosted version keeps its data in Singapore. Licensed customers choose their own cloud and region.

| Need | Choice | Why |
| --- | --- | --- |
| Database, files, sign-in | Supabase in Singapore | One vendor. Standard Postgres, so it can move |
| Artifact service | Cloudflare Containers, in Asia-Pacific | The owner's choice. It is an ordinary container, so it can move, and a customer can run it themselves |
| Sites | Cloudflare Workers for Platforms and D1 | $25 a month covers 1,000 sites, before usage. Licensed customers would use their own account |

Two departures from the research reports:

- They suggested building live editing on Cloudflare's own storage. I prefer a plain Node service in a container, because a customer can run the same one in their own cloud and region.
- They suggested Neon for its built-in keyword search. That feature is labelled version 0.1, so I would start with standard Postgres search and measure it.

Three things can still leave Singapore:

- **An open file, while the server works on it.** Cloudflare keeps the container in Asia-Pacific, and cannot promise one country. What is saved stays in Singapore.
- **AI requests.** Suggestions and search send text to a model provider. We start with OpenAI. It can store data in Singapore for approved customers, but its documentation lists no processing there, so the text is read elsewhere ([OpenAI](https://developers.openai.com/api/docs/guides/data-residency)). Each customer can choose another provider, so one with strict rules can pick a model that runs in its own region.
- **Sites, when we add them.** Cloudflare does not guarantee that site data stays in Asia-Pacific.

### Where the AI model is used

| Use | Step |
| --- | --- |
| Suggest which number is right in a conflict, and propose merges for wording | 4 |
| Find passages by meaning in search | 4 |
| Test that agents can use our tools | 4 |

Opening files, calculating, drawing, history and tracing never call a model. The key lives in `.env` on the server and is never sent to the browser. The licensed test models are not sent to OpenAI.

## Order of work

Decided 18 December 2026: the first version covers spreadsheets, decks and documents. Sites follow. Each unit starts when the units it needs have passed, so some steps overlap.

| Step | What | Passes when |
| --- | --- | --- |
| 0 | Add your test files and build the four checks | The checks run on every file, and catch a file we break on purpose |
| 1 | Core and spreadsheets | All 12 test models recalculate to Excel's saved results, with every difference explained. They save without damage, and two people can insert rows safely |
| 2 | Decks, linked numbers and finance charts | Changing a cell marks the slide as out of date, and the trace reaches the source |
| 3 | Documents | Numbers in a report trace back too, and the type needs no change to the core |
| 4 | Agent tools, drafts, merging and search | An agent updates a model, its deck and its report, and a restricted user cannot find hidden text |
| 5 | Shipping, Claude plugin and in-chat viewer | A customer can install it, and the same workspace works from Claude and one other chat app |
| | **First version complete** | |
| 6 | Sites with databases | Code and data roll back separately |

Spreadsheets come first because most traced numbers start in one. Documents come after decks because they reuse the same text and chart code.

## Not in the first version

Sites, offline editing, a graph database, a separate permissions or search service, custom slide master design, animations and macros. Files that already have custom masters, animations or macros keep them, but they cannot be edited here.

## What could sink this

- **Matching Office takes longer than writing the editor.** The Univer packages I measured hold about 495,000 lines, with no slides, charts or Office files. We limit this by supporting what the test files use first, and showing clearly what is not supported.
- **Univer adds search and tracing.** They already have most of the rest. Finance charts and tracing are where we would need to stay ahead.
- **The engine delays the part that is different.** Tracing to a slide only works after two engines exist. If step 1 drags on, narrow the functions and file features it covers.
- **The name.** `agent-office` is taken on PyPI by a similar product.
