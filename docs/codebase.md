# How the codebase is organised

Written on 18 December 2026, before the building began, and kept up to date with it. [status.md](status.md) says what exists and how far it is proven. It follows the advice of Lauren Tan, known as poteto. [What we took from her, and where we differ](research/poteto-lessons.md) is recorded separately. [factory.md](factory.md) describes how the code repairs itself after release.

## Who we design for

**Agents will write and maintain this code, not people.** So it is arranged for a reader that starts fresh each time. We assume every contributor:

- sees only the files it opened
- copies the nearest example
- takes the shortest path that compiles
- forgets what the last one learned

So a change that looks right in one file must be right for the whole repository. We prevent each kind of mistake at the highest level that works:

| Level | How it prevents the mistake |
| --- | --- |
| 1. Layout | There is one way to do it, so there is nothing to get wrong |
| 2. Types | The wrong code does not compile |
| 3. Lint or script | The build fails, and the message names the fix |
| 4. Test | The behaviour is checked |
| 5. Written rule | Last resort, for judgement only. Nothing fails when an agent skips it |

**What each level is good for.** Layout, types and lint keep the code in a shape that is safe to change quickly. They say little about whether the result is right. A formula can be perfectly typed and still give the wrong number. Only tests against real Office catch that. So we need both, and neither replaces the other. [We measured this](#what-lint-can-and-cannot-do).

## Layout

We compared two layouts:

| | By layer | By artifact type |
| --- | --- | --- |
| Example | Separate packages for parsing, editing, calculating and drawing each format | One `sheet` package holding all of those |
| Packages | BetterOffice has about 60 | Nine |
| Adding one spreadsheet feature | Touches several packages | Stays inside one |

We chose **by artifact type**. Related code sits together, so an agent needs to open fewer files.

```
packages/
  core      artifacts, changes, IDs, the rules for applying a change
  ooxml     open and save Office files
  draw      fonts, text layout, shapes, charts, painters
  sheet     spreadsheets
  deck      slides
  doc       documents
  server    API, live editing, database, permissions, search, agent tools
  react     the front-end SDK: the workspace beside the chat, and its pieces
  checks    tests against real files
app/        our own web app
plugin/     the Claude plugin
experiments/  throwaway tests that answered a question. Nothing imports them
```

`draw`, `sheet`, `deck` and `doc` have the same folders inside. Learn one and you know all four:

```
sheet/
  README.md              what this package owns, and how to add an edit
  src/
    public.ts            what others may use. Nothing else can be imported
    model/               rows, columns, cells, styles
    edits/rows/          one file per edit, under its subject, with its cases beside it
    calculator/          reads formulas, and works them out in the right order (sheet only)
    formulas/finance/    one file per function, under its subject (sheet only)
    file/                one file per part of an Excel file
    layout/              turns the model into drawing instructions
    editor/              the React editor. Nothing else here may import React
    editor/states/       what the editor can be doing. Plain functions, without React
```

### The path says what a file is

An agent sees a path before it opens a file. A lint rule sees the path too. So each path answers three questions: what is in it, where it runs, and what it may use. **One map holds every kind of place, and the rules read it:**

| A file here | Holds | Runs | May use, in its own package |
| --- | --- | --- | --- |
| `sheet/src/model/rows.ts` | What is in a file, in memory | Anywhere | Nothing |
| `sheet/src/edits/rows/insert-rows.ts` | Exactly one edit, with that name | Anywhere | `model`, `calculator`, `charts` |
| `sheet/src/edits/rows/insert-rows.cases.ts` | Its cases | Tests | Anything |
| `sheet/src/formulas/finance/irr.ts` | Exactly one function | Anywhere | `model`. Maths comes from `core` |
| `sheet/src/calculator/order.ts` | Reading formulas, and working them out in the right order | Anywhere | `model`, `formulas` |
| `sheet/src/file/cells.ts` | One part of an Excel file | Anywhere | `model`, `calculator`, `charts` |
| `sheet/src/layout/cells.hot.ts` | Code that runs for every cell or frame, so it creates no objects | Anywhere | `model` |
| `sheet/src/editor/grid.tsx` | One React component of the editor | Browser | `model`, `edits`, `layout` |
| `sheet/src/editor/states/typing.ts` | Everything the editor can be doing, and what each event does to it | Anywhere | `model` |
| `draw/src/editor/hooks/use-size.ts` | The only kind of file that may touch the page itself. Not even this one may use a React effect | Browser | `model`, `layout` |
| `server/src/store/grant.ts` | The only code that reads and writes the table `grant`. Its queries stand in one list, `defineTable` | Server | `store/db`, the only place that holds the connection and imports the database library |
| `server/src/store/together/bin-folder.ts` | One change that needs several tables at once, in one transaction. Its queries stand in `defineTogether`, with the tables named | Server | `store`, `store/db` |
| `server/src/actions/share.ts` | Carries out one action | Server | `store`, `access`, `search`, `live`, `jobs`, `plans` |
| `server/src/contract/2027-06-01.ts` | Turns old requests into new ones | Server | Nothing |

- **A file that fits no place is refused.** So is a name that says nothing, such as `utils`, `helpers`, `common` or `types`. Those files fill up with unrelated code, because anything fits.
- **A new kind of file needs a new line in the map,** which you approve. So the shape of the codebase never changes by accident.
- **Stray notes are refused too.** Agents like to leave a `NOTES.md` or a `SUMMARY.md` behind. The next agent takes it for a rule.

The whole map has 41 places and is [written and tested](../experiments/agent-rules/README.md). It starts with one list of packages, and the rules read the layers and the folders from it. So a new artifact type needs one word there, and no change to a rule. A test also goes through [build-units.md](build-units.md) and fails if a folder it names has no place.

### What may import what

```
app, plugin  >  react, server  >  sheet, deck, doc  >  draw  >  ooxml  >  core
```

A package may import only from groups to its right. Artifact types cannot import each other, and neither can `react` and `server`. The messages between browser and server are defined in `core`. `checks` may import anything. Types count as well, because a borrowed type ties two packages together just as firmly.

**Shared code moves down, never sideways.** When a second artifact type needs something, it moves to `draw`, and not before. Charts, text, tables and shapes live there from the start, because all three types use them. This rule stops `draw` from becoming a place for leftovers. With many more types, some of them will share something that the rest do not need, such as a timeline. Then it gets a package of its own between `draw` and the types. So `draw` holds only what nearly all types use.

Each type has two entry points. `@office/sheet` is the engine, which runs anywhere. `@office/sheet/editor` is the React editor. The server imports only the first. What all three editors share, such as the hidden text field, selection and locks, lives in `@office/draw/editor`. `@office` is a placeholder until the product has a name.

## Adding things

Growth should mean new files, not changes to old ones:

| To add | You write | You never touch |
| --- | --- | --- |
| An edit | One file in `edits/`, under its subject, with its cases beside it | History, undo, locks, conflicts, the agent tools, the API |
| An Excel function | One file in `formulas/`, under its subject, and its cases | The calculator |
| A part of an Office file | One file in `file/`, which must say how it shifts when rows move | The rest of the reader and writer |
| An action | Its contract in `core/actions/` and its code in `server/actions/` | The MCP server, the API, its documentation, the client |
| **An artifact type** | One package with the folders above. Then one line where the server is set up, and one where the front end is | `core`, `draw`, `server`, `react` and every other type |

A new artifact type gets history, undo, live editing, permissions, search, tracing, agent tools and a read-only view. Its editor is the only part that people will notice is missing until someone writes it.

**We tried this.** In [experiments/core-types](../experiments/core-types/README.md) we added a small whiteboard type in one file. It reused the shared text edit, and the typed client accepted its edits at once. Nothing in the core changed. Unit 3.1 proves it at full size, because adding documents must not change `core`.

**Folders are not an artifact type.** We first made them one, because it fitted so neatly. [It was wrong](implementation-plan.md#folders): they are facts about files, and those belong in the database.

**It stays fast as it grows.** The compiler checks each package alone, against the finished types of the others. We generated code to measure it on this Mac, with TypeScript 7.1.2. The finished types are the ones the compiler really writes:

| What was checked | Time | Memory |
| --- | --- | --- |
| One package with 100 edits | 0.2 seconds | 87 MB |
| An app using 30 finished packages with 100 edits each | 0.1 seconds | 104 MB |
| An app using 100 finished packages with 100 edits each | 0.2 seconds | 223 MB |
| 10 packages with 30 edits each, all in one go | 0.4 seconds | 318 MB |
| 30 packages with 100 edits each, all in one go | About 4 seconds | 2,440 MB |

So even everything in one go is bearable at our size, and separate packages keep it quick far beyond that. Generated code is simpler than real code, and this app does only a few things with each package. Unit 0.1 repeats the measurement with real ones: writing the finished types, one small change, and an app that sends large batches. A check that prints an error now fails, which the earlier version of this test did not.

**Measuring it found a mistake.** An earlier test used types that we had written by hand, and looked much faster. With the compiler's own output, our core types could not be published at all. They have been repaired, and the test now builds real packages each time.

## One edit, one file

An **edit** is one action, such as inserting rows. A **change** is the recorded batch of edits that one author submits.

This is the most important pattern in the codebase. Everything about an edit lives in one place:

```ts
export const insertRows = defineEdit<SheetReader, SheetWriter>()({
  name: 'insertRows',
  version: 1,
  role: 'editor',
  input: record({ before: RowAddress, values: CellGrid }),
  stored: record({ before: RowId, rows: nonEmpty(RowId), cells: ResolvedCells }),
  refuses: ['unsupported'],
  resolve: (sheet, input, { ids }) => {
    const before = sheet.rowAt(input.before)
    if (before === undefined) return refuse('invalid', `There is no row ${input.before}`)
    const rows = ids.rows(input.values)
    return { before, rows, cells: resolveFormulas(sheet, input.values, rows) }
  },
  check: (sheet, edit) => cannotShift(sheet) ?? missingRow(sheet, edit.before),
  touches: (sheet, edit) => [
    { opens: [sheet.rowBefore(edit.before), placeOf(edit.before)] },
    ...cellsUsedBy(edit.cells),              // { uses, what: 'existence' } for each cell a formula names
    ...totalsJoinedBy(sheet, edit),          // { joins } for each total that now adds up one number more
    ...meaningsUsedBy(sheet, edit),          // { uses, what: 'meaning' } for the new cells, the rows beside the gap, and every range a formula reads
  ],
  apply: (sheet, edit) => {
    sheet.insertRows(edit.before, edit.rows)
    sheet.fill(edit.rows, edit.cells)
    return undoWith(deleteRows, { rows: edit.rows })
  },
  example: { before: 'Revenue!14', values: [['Services', 120]] },
})
```

| Part | Its job |
| --- | --- |
| `resolve` | Turns what was asked into permanent IDs. It can read, and cannot change anything |
| `check` | Every reason to say no, for a new edit and for an undo alike |
| `touches` | What it changes and what it depends on: here the gap, the cells its formulas name, the totals it joins, and what numbers mean in the rows on both sides of the gap. The new rows do not exist yet, so only their neighbours can say which unit holds there |
| `apply` | The only place that can change the file. It cannot refuse, and it gives back its undo |

Four things come from that one file, so they cannot disagree:

- the check on incoming data
- the instructions an agent sees for the `edit` tool
- who may make it, and its lock and conflict behaviour
- the tests that apply the example, undo it, save it and reopen it

The last three lines of `touches` are shared functions, and one rule in `core` decides [which touches collide](implementation-plan.md#the-one-conflict-rule).

Note `resolveFormulas`. An agent may fill a new row with `=B10`, and by the time it arrives someone may have added a row above. So formulas are turned into permanent references as well, not only the place to insert.

Formula functions work the same way. Each file holds its name, its inputs and its calculation. Excel's answers are kept in separate files, so nobody can change code and answer together.

**Nobody keeps lists by hand.** The lists of edits, functions and file parts are built from the folders before each check, and are not committed. So two agents adding two functions never edit the same file.

## One action, one definition

Reading, searching, downloading and everything else the service does is an **action**. `core/actions/` holds each one's name, input, reply and needed role. `server/actions/` holds the code that carries it out. The compiler refuses a build in which an action has no code, or code has no action.

The MCP tools, the HTTP API, its documentation and the TypeScript client are all generated from that list. Nobody writes an MCP tool or an API route by hand.

**What an action may do follows from its kind.** An action that says it reads is given a file that it can only read. So the labels an agent sees on each tool are always true.

**Access is something you hold, not something you remember to check.** The server opens the file with the action's own role before the action's code starts. The code receives an open file that allows exactly that role, and has no way to open another. An action that needs a person receives only the approved request, with one thing it can do: run it.

Our first version handed out a proof of access instead. Both reviewers wrote code that passed our rules and still saved with a viewer's access, or used one file's proof on another file. An open file leaves nothing to mix up.

**Copying takes an ID, not an open file.** Someone could hold one file opened for an editor and a place opened for somebody else. So the copy function opens the source itself, for the person who asks. [Three questions](implementation-plan.md#copying) are asked each time.

**Nobody can say who is asking.** Once a session exists, no function takes the person or organisation on whose behalf it works. A function may take somebody as its **target**, such as the person a file is shared with, and that has a type of its own. Both come from the [session](implementation-plan.md#organisations-are-kept-apart-by-the-database) that the request arrived with.

**Content is cut down before it can be sent.** What the store returns is marked with the role it was prepared for. And nobody can send it to the wrong person, because sending takes no recipient. The store delivers changes to whoever opened the file, as their own role sees it. A reviewer had found a way to pass an editor's content to a viewer's connection, and that function no longer exists.

## Strict types

TypeScript 7.1.2, the latest stable version. [research/typescript.md](research/typescript.md) has the sources, the tests and the reasons.

### Compiler settings

One file holds them, and every package uses it. No package may switch one off.

```jsonc
{
  "strict": true,                               // the default since TypeScript 6, written out so nobody has to know
  "noUncheckedIndexedAccess": true,             // the first item of a list that may be empty
  "exactOptionalPropertyTypes": true,           // "not given" is not "given as nothing"
  "noPropertyAccessFromIndexSignature": true,   // a misspelled name in a list of names
  "noImplicitOverride": true,
  "noImplicitReturns": true,                    // one path that forgets to answer
  "noFallthroughCasesInSwitch": true,
  "noUnusedLocals": true,                       // a result that nobody uses is probably the right one
  "noUnusedParameters": true,
  "allowUnreachableCode": false,
  "allowUnusedLabels": false,
  "noUncheckedSideEffectImports": true,
  "erasableSyntaxOnly": true,                   // no enums or other syntax that makes code of its own
  "verbatimModuleSyntax": true,
  "isolatedModules": true,
  "moduleDetection": "force",
  "types": [],                                  // an engine cannot name Node, or the browser
  "lib": ["es2025"]
}
```

We tested them: each mistake compiles without its option, and is refused with it. Where two options belong together, they were tested together.

### How we write types

- **Every ID, position, amount and piece of user text has its own type.** A row ID cannot be used as a column ID.
- **Outside data is `unknown` until a schema has read it.** That covers files, requests, database rows, settings and replies from a model.
- **A type is written once.** The type of an edit or an action comes from its schema. A function that a package exports has its result written out, so a change inside cannot change it silently.
- **Everything is readonly.** Every field of every type says so. Only a private `#` field may change, and only its own class can reach it.
- **A right is a class with a `#` field.** An open file, an approval or a checked chart can then not be copied, imitated or changed.
- **Different situations are different shapes.** An out-of-date result has no `value` field, so nobody can use it by accident.
- **Every case is handled.** Adding a new kind of cell shows every place that must deal with it.
- **Zero, empty text and "missing" are three things.** A number or a text is never used as a yes or no. `if (amount)` would treat a zero as missing.
- **A refusal is an ordinary result.** Exceptions mean a bug, and nothing else.

### No way around them

Types help only if nobody can switch them off. These are errors everywhere: `any`, `as`, `!` after a value, and the comments that silence the compiler. A few files need one, such as the file that makes our ID types. Every exception to any rule is in one file, `exceptions.json`, with its reason and an end date. After that date the build fails, so nothing temporary stays by accident. Only you can approve a new one. They are kept away from the code, because an agent copies what it sees beside it.

**Where the database is asked, the text of the query is fixed.** Raw SQL may stand only in those two lists, and nothing puts a query together while the program runs. Inputs go in by name.

This is a real difference. Counted roughly, BetterOffice uses `!` about 3,300 times and `as unknown as` about 560 times. Univer uses `!` about 1,650 times and `any` about 290 times.

**The compiler alone is not enough.** We wrote 24 small programs that pass every option above and still give a wrong answer. Lint rules are there for 20 of them: ours stop 9, which we have shown, and 11 are left to Oxlint, which has not run yet. The way we write types stops 2. [The last two](research/typescript.md#what-passes-every-option-and-is-still-wrong) are known and rare.

### Tools

| Tool | Does |
| --- | --- |
| **TypeScript 7.1.2** | Compiles and checks. 300 edits in 10 packages take under half a second |
| **Oxlint, with types** | Every rule in [typescript-eslint's strict set](https://typescript-eslint.io/users/configs/), and also `strict-boolean-expressions`, `switch-exhaustiveness-check`, `prefer-nullish-coalescing`, `require-array-sort-compare`, `strict-void-return`, `no-unsafe-type-assertion` and `explicit-module-boundary-types` |
| **Our own rules** | What no tool offers. They use TypeScript's own interface for tools, which version 7.1 brought |

Oxlint offers [60 of the 62 rules that use types](https://oxc.rs/docs/guide/usage/linter/type-aware.html). The more common tool, `typescript-eslint`, [does not support TypeScript 7](https://www.npmjs.com/package/typescript-eslint) yet.

**A new version of TypeScript is a change of its own.** The version is exact, and every check runs on the new one before we move. Each release is also compiled as a customer would, with TypeScript 5.9, 6.0 and 7.1, so an older project can still use us. We have done this with our draft types.

## No comments

**Agents may not write comments. A lint rule refuses them, in code and in tests.** Three things go wrong with them:

- They excuse a quick fix instead of removing its cause. [poteto's team](research/poteto-lessons.md) watched one timer, with a comment that justified it, become 183 timers in five weeks.
- They go out of date, and nothing fails when they do.
- They look like rules to the next agent, and nothing enforces them.

Everything a comment might say has a better place:

| What it would say | Where it goes |
| --- | --- |
| What the code does | A better name |
| "Excel does this differently" | A case that shows it, with Excel's answer. If the code stops doing it, the case fails |
| "Do not change this" | A type, a lint rule or a case |
| Why we chose this design | [A decision record](adr/0001-build-our-own-engine.md) |
| "Fix this later" | A line in the record of work. Code that is not finished is not merged |
| Old code, switched off | Nowhere. The history has it |

**There is no exception.** Customers do need one sentence about each thing we offer, because their editor shows it as they type. That text is part of the product, so it is data and not a comment: each package has a `public.docs.ts` with one sentence for each name. The compiler refuses the build if one is missing, or describes something that is gone. The build then writes the sentences into the type files that customers receive. Licences that must be shown go into a file of their own.

The throwaway tests in `experiments/` came before this rule and have comments, and some examples in these documents carry notes for you as the reader. The real code starts without.

## Our own lint rules

Twenty-three rules that no standard tool has, because they know how this codebase works. Each message names the fix, since an agent will follow it literally.

| Rule | What it stops |
| --- | --- |
| `known-place` | Files whose path does not say what they are, vague names, and stray notes |
| `import-map` | Packages reaching sideways or upwards, or into the inside of another, even for a type |
| `folder-order` | Folders inside a package reaching the wrong way, such as the editor reading files |
| `one-thing-one-file` | Edits, actions and functions that are hard to find. The name of the file and the name inside must match |
| `no-comments` | Excuses and instructions that nothing enforces |
| `no-type-escape` | Switching the types off with `any`, `as`, `!`, a hand-written type guard, or a note to the compiler |
| `sound-types` | Types that compile and promise too much: a field that is not readonly, a method that takes less than it says, a list in which any name exists, a class that can be imitated, or that builds on another |
| `repeatable-engine` | Results that differ between computers or replays: the clock, random numbers, the computer's language, `Math.pow`, `**` and similar, under any name |
| `no-shared-state` | One open file leaking into another. Nothing at the top of a file may change, also not a list inside a readonly map. Only a short list of our own functions may make something there, and what is handed to them is looked at as well. `globalThis` and other ways around a name are refused too |
| `no-long-spread` | A long list of a customer that overflows the stack. In the spreadsheet, `Math.max(...list)` and `push(...list)` are refused, unless the list is written out or has a fixed length |
| `one-door` | Reaching the database, the network or a hosting company from anywhere but its own folder, a query outside the two lists, and a library that nobody registered |
| `use-lifetime` | Timers and listeners that keep running after a file closes, and waiting "a moment" to hide a cause |
| `no-effects` | React effects, also when they are passed on under another name. There is no folder where they are allowed |
| `page-in-hooks` | Components that touch the page themselves |
| `fresh-view` | A panel that goes on showing and changing what was chosen before. The compiled page remembers a question to the view, or to its deck, book or document, for ever, because they stay the same objects after an edit. Ask inside `usePart` or `useRead`, or ask when the person clicks |
| `one-owner-of-state` | A copy of a value, which then goes out of date |
| `no-hand-memo` | Memory that someone must keep right by hand |
| `plain-conditions` | A stray 0 on the screen |
| `one-file-choice` | The grey file box of the browser inside an editor. Our own button, drop area or menu entry asks for the file |
| `dressed-control` | Lists and text boxes in the look of the browser instead of ours |
| `hot-code` | Creating objects in files marked `.hot`. A file gets the mark when a measurement shows that it runs for every cell or frame, and not before |
| `no-swallowed-error` | Failures that nobody hears about |
| `honest-tests` | Tests that are skipped, check nothing, replace our own code with a fake, or do not say which line of the spec they prove |
| `file-size` | Files too long for an agent to read whole: over 400 lines, apart from tables of data, whose names end in `.data.ts` |

They are [written and tested already](../experiments/agent-rules/README.md): 184 wrong examples are refused, and 86 right ones are accepted. They also judge the example edits of the core types on every run, because a reviewer noticed that an earlier version refused every real edit. Many came from reviewers who wrote code to get around the earlier version. The [small editor](../experiments/front-end/README.md) passes as well, and it was not written to please the rules. Oxlint covers the general rules, such as calls that nobody waits for. Ours run as [oxlint plugins](https://oxc.rs/docs/guide/usage/linter/js-plugins.html), which are still in alpha, or as the small script that runs them today. Unit 0.1 picks one.

**Three rules are gone.** A forgotten case is found by a standard rule that reads the types. Ours that guessed the tables from the text of a query was avoided twice, so now [the database is asked](#the-build-fails). And ours against waiting in a row refused correct code: saving a file and then its record must happen in that order. The front end now counts the requests that wait for another instead. [front-end.md](front-end.md#the-rules-and-who-checks-each-one) lists the standard rules for React.

**Copied functions.** An agent that does not see an existing function writes it again. A separate script finds functions with the same shape in different files, whatever their variables are called. In BetterOffice it finds 244, such as one that splits messages, written out in four packages. In Univer it finds 55. **It reports them and does not fail the build.** Two functions can look alike and mean different things, and forcing them together would be worse. The weekly review reads the report.

**Adding a rule** takes one entry: the mistake, the message, a wrong example and a right one. A rule without both examples does not load. [The factory](factory.md#how-a-mistake-becomes-impossible) adds one when the same kind of mistake happens twice.

### What lint can and cannot do

We ran five of the rules over 715 past fixes in Univer, a similar product. They objected to a line that the fix removed in 20% of them. That sounds useful, until you run them over 457 ordinary changes, where it was 28%. Reading by eye, only three fixes had a cause that a rule names exactly. Univer already uses a linter, so such mistakes rarely reach its history.

**So lint will not find most bugs, and this plan does not count on it to.** It keeps the code consistent, so that the next agent can read it, copy from it and change it safely. Being right comes from the tests.

## Rules for tests

| Rule | Enforced by |
| --- | --- |
| A test says which line of the spec it proves | `honest-tests` |
| It checks what a user of the code can see, not how the code works inside | Cases have one form: a starting file, an edit, a result. There is no place to write anything else |
| Office gives the expected answer wherever it can | Answers made by Office are stored apart, and nobody can type one by hand |
| A new case fails before the code exists, and for the right reason | It is run against the main branch by a runner we protect. A crash or a missing file does not count |
| A test notices when the code is wrong | Every night a script damages finished code in small ways. If no test fails, that is reported as a gap |
| Nothing of ours is replaced by a fake | `honest-tests`. Outside services have one stand-in each, in `checks/`, and it passes the same tests as the real one |
| It checks the reason code of a refusal, not its wording | `honest-tests` |
| No test is sometimes right and sometimes wrong | Random tests print their seed, and a failure is saved as a fixed case. One that passes on a second try counts as a fault |

## Rules, and what enforces them

The last reviews still found 26 ways around the rules on this page, or past a rule that refuses right code. They are listed in [known-gaps.md](known-gaps.md), each with the code that showed it, and unit 0.1 is not finished before all of them are closed. Most have one cause: a rule that looks at how code is written, where it should ask the compiler what it means. **Where the compiler, the database or a run can answer, we ask those, and do not make a text rule cleverer.**

Each rule is broken on purpose once, to prove that its check works. The first group has already been tested in [experiments/core-types](../experiments/core-types/README.md).

### The code does not compile

| Rule | How |
| --- | --- |
| A row ID cannot be used as a column ID, or a revision as a count | A separate type for each |
| What only an undo may do cannot be asked for | It is a separate kind, and requests accept only public edits |
| A recorded edit holds IDs and content, never a position such as `C14` | The recorded type accepts only permanent IDs, user text and amounts. Positions, patterns, dates and plain numbers are refused |
| Only an edit can change a file | Everything else is given a reader |
| An edit cannot stop halfway | `apply` has no way to refuse |
| An edit cannot forget its undo, its role or what it touches | Required, with no default. The list of what it touches cannot be empty |
| An undo fits the file and carries what it needs | Checked against the edit that will do the undoing. An edit taken from a list no longer says what it records, so it cannot be used for this |
| A spreadsheet edit is never sent to a deck | A file opened as a spreadsheet accepts only spreadsheet edits |
| An edit refuses only for reasons in its spec | The reasons are part of its type |
| A type lists only edits that work on it | The edit says what it needs, and the type must have it |
| Nobody reads or saves a file without an access check | An open file is the only way in, and opening it is the check |
| Nobody skips the checks on an edit | Saving takes the request as it arrived. An edit can only be run in the form that its own checks hand out, and running it checks again |
| A viewer is never sent what only editors may see | The store sends to whoever opened the file. No other code can choose a recipient |
| A copy holds only what its maker may see | Copying takes the ID, and opens the source for the person who asks |
| One action can need several roles | Each part of `fetch` has its own role, its own answer and its own code. Nobody can answer for a part without its role |
| Nobody makes a right out of nothing | An open file, an approval and a checked chart have private constructors |
| A viewer cannot open an old version | That function does not exist for viewers |
| Sharing and deleting need a person | The code receives only an approved request, for one file, once |
| An action that says it reads cannot write | It is given a file that can only be read |
| Every action has code, and all code has an action | One type built from the list |
| Nobody writes chart XML by hand | A file part is built from elements, never from text |
| A chart has at least one series, with points, and no two share a number | The chart numbers them itself, and keeps its own copy of the data. It is frozen, so it cannot become wrong after it was checked |
| An out-of-date number is never used as a current one | It has no `value` |
| Engines never use files, the network, settings or the page | Those names do not exist in an engine |
| Every part of an Excel file that mentions a row or column says how it shifts | A required field on the type for file parts |

### The build fails

| Rule | Enforced by |
| --- | --- |
| Packages import only what the map allows | Package entry points, and a lint error that names the right import |
| The mistakes in [our own lint rules](#our-own-lint-rules) | Lint, with a message that names the fix |
| Only file and chart folders build parts of an Office file | Lint error on the import |
| Nothing is started and forgotten | Lint on calls that are not waited for |
| `app/` uses only what `react` publishes, like any customer | Package entry points |
| React appears only in `editor/`, `react/` and `app/` | Lint error |
| Every table keeps organisations apart | [A script](../experiments/database/README.md) reads the finished database |
| A query uses only the tables that its file may use | The same script asks the database how it would carry out each query, and reads the tables from the answer |
| The editor can never lose typed text, get stuck or show the wrong thing | [Three checks](front-end.md#how-we-know-it-is-correct) |
| Keyboard shortcuts are registered only through the shared focus handler | Lint error on listeners attached to the whole page |
| A released edit never changes its recorded shape without a new version | A script compares it with the released one |
| Nothing on [the protected list](factory.md#what-an-agent-may-do-alone) changes without your approval, or together with the code it judges | The repository's own settings, and a script |
| Every edit, action and function is in the spec, and every finished line has code | A script compares the lists in both directions |
| Every reason to refuse and every awkward case has an example | The same script |
| A new case tests something new | It runs against the main branch, and must fail there |
| Finished work cannot fail or disappear later | The list of finished lines, compared whenever something reaches the main branch |
| The number of exceptions never grows on its own | A script compares `exceptions.json` with the main branch |
| Only the files for sign-in and deployment name a hosting company, so we can leave it | Lint error |
| No unused code | Knip |
| A released contract never changes, only grows | [A script](contracts.md#what-blocks-a-release) compares it with every release |
| Nothing gets slower, larger or hungrier unnoticed | [Budgets](#what-nobody-measures-gets-worse) |

The 400-line limit exists because an agent should read a whole file before changing it. One reviewer would make it advice only. We keep it, because advice is what agents skip.

### A test fails

| Rule | Enforced by |
| --- | --- |
| Every edit can be undone, saved and reopened | One shared test that runs every example |
| Anything kept for speed equals the same thing worked out from scratch | Random tests compare the two after each change. Anything kept must be registered in one place, so none is missed |
| Elements in an Office file are in the right order | The writer takes the order from the published schemas, and the file check confirms it |
| Two places overlap the same way round | A shared test for every artifact type |
| Live editing works in whatever order things arrive | The engines give the same result every time, so a script can try [every order](build-units.md#18-live-editing-your-review) of a few people, a lost message and a change of server against the real code |
| Nothing can be changed through a value that was only read | A shared test freezes everything a reader returns. TypeScript does not fully prevent this |

## What nobody measures gets worse

poteto's team made most of their app much faster. The [same slide](https://ai.engineer/talks/O_zcc6Xl12g-all-code-is-slop-except-mine) shows what had no one watching it: the code loaded at startup went from 2.0 to 7.7 MB, and resizing a window took more than twice as long. So each of these has a limit, and a build that passes it fails:

| What | Limit |
| --- | --- |
| Opening, calculating and saving | The [speed targets](implementation-plan.md#speed-targets) |
| Everything in the browser: frames, keys, layouts, memory, work while idle, downloads, requests | [The front end's limits](front-end.md#performance-checks-in-every-build). Most have been tried already |
| A slow decline that stays inside every limit | Compared with the main branch on each change, and with the last release every night |
| Memory with the largest model open, resizing the window | Set when unit 1.7 passes |
| Time for `bun run check` | One minute |

A limit can be lowered by anyone. Only you can raise one.

## Seeing it work

Agents need to use the product as a person does, or "it works" means only "it compiles".

- **One command drives the app.** `bun run drive` starts it with sample files on a free port, and then clicks, types, takes a picture or prints what is on the screen. An agent never writes its own script for this.
- **A map of every feature.** Each thing a person can do has a short file: how to reach it, the steps to try it, and what shows that it worked. The steps are run by a script every night. So the map cannot go out of date without a failure.
- **Proof comes with each change:** the case that failed before and passes now, and a picture or recording if something on the screen changed.
- **Random use.** Every night [Bombadil](https://github.com/antithesishq/bombadil), an open source tool, clicks and types at random in the real editors. It looks for broken promises: typed text is never lost, what is on the screen is what is saved, undo always goes back, and the keyboard never ends up nowhere.

## Mistakes others keep making

We have no history of our own yet, so we studied someone else's. Of Univer's last 1,200 changes, about 700 are fixes. [research/repeated-mistakes.md](research/repeated-mistakes.md) groups the ones that repeat, and says what stops each one here. The largest groups are results that go stale, focus landing in the wrong place, differences from Excel, and permission checks added to one command at a time.

**When a mistake happens twice here,** the second fix must also make it impossible, at the highest level that works. The old mistake is then tried again, and must fail. [factory.md](factory.md#how-a-mistake-becomes-impossible) has the steps.

## What we leave out

- **No dependency injection, plugin framework or base classes.** Functions take what they need as arguments. A reader can see where a value comes from without learning a framework.
- **No wrapper with one caller,** and no adapter until there is a second implementation.
- **No old versions kept alongside new ones.** We change every caller and delete the old code in the same commit. An agent that finds two ways will copy the wrong one. Two things outlive a release, and both are kept at the edge as converters: [what customers rely on](contracts.md), and recorded edits, because history must open.
- **No code generators for new files.** Each folder holds one good example to copy.

## Commands

| Command | Does | When |
| --- | --- | --- |
| `bun run check` | The standard, formatting, types, lint, and every test file that is quick, in the catalogue or changed | Before you are done. GitHub runs the same |
| `bun run check:all` | The same with every test | Each night on GitHub |
| `bun run check:files` | The four checks against the real Office files | Before anything that touches an engine reaches the main branch |
| `bun run drive` | Starts the app with sample files, and uses it | To see a change working |
| `bun run speed` | Runs the front end's checks beside the main branch, and names what got slower | When something in an editor, the layout or the calculator changes |
| `bun run contract` | Says what a change does to customers | When an action, an edit, a live message or a component changes |

Errors say what to do next, for example: `sheet cannot import from deck. Move the shared code to draw, or pass it in.`

## How agents work in it

1. **One unit at a time.** A unit is one change with its own check. The next starts when the last one passes.
2. **Spec, then failing test, then code.** The steps are in [specs.md](specs.md#from-spec-to-code). For a bug, the case that shows it comes first. The main branch always passes.
3. **Real proof.** "It compiles" is not done. The result is compared with Excel, or seen working in the browser.
4. **Separate work stays separate.** Agents working at the same time use their own branches and different packages. Changes reach the main branch one at a time, each checked again on top of the last.
5. **A second agent reviews.** It sees the request and the change, not the first agent's reasoning, and tries to prove it wrong.

**What an agent needs is next to the code.** Each package's `README.md` says what it owns, and names one good example to copy. Why something is unusual is shown by a case.

`AGENTS.md` at the root stays under 100 lines: the package map, the commands, how to add things, and where the rules are. `CLAUDE.md` only points to it. Every sentence there is a judgement that no check can make. When a check takes one over, the sentence goes.

## Principles behind this

| Principle | What it decided |
| --- | --- |
| Encode Lessons in Structure | The five levels, and the rules tables. Each rule has a check, not only a sentence |
| Type System Discipline | Reader and writer types, files opened with one role, recorded edits that cannot hold a position |
| Model the Domain | One definition per edit, in place of matching `switch` statements in several files |
| Boundary Discipline | Outside data is unknown until read by a schema. Engines without files, network, clock or page |
| Minimize Reader Load | Layout by artifact type, identical folders, no injection framework |
| Separate Before Serializing Shared State | One file per edit and function, with the list built from the folder |
| Subtract Before You Add | A draft merges whole, so there is no logic for half-merged models |
| Guard the Context Window | The 400-line limit, paths that say what a file is, and a short `AGENTS.md` |
| Laziness Protocol | Nine packages and no generators |
| Explain the Number | A slowdown is traced to its cause before anything is changed |
| Migrate Callers Then Delete Legacy APIs | One version inside. Old contracts live only in converters at the edge |
| Fix Root Causes | A second mistake of one kind cannot be closed with another patch |
| Build the Lever | Our own lint rules, the command that drives the app, and the drill that tests the factory |
| Prove It Works | New tests must fail on the old code, so each one is known to test something |
| Test Behavior, Not Implementation | Tests compare with Excel's answers, not with our internal steps |
| Sequence Work into Verifiable Units | The build order, with a check at the end of each unit |
