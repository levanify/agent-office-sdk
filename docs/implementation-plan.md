# How we will build it

Written on 18 December 2026, before the building began, and kept up to date with it. [status.md](status.md) says what exists and how far it is proven. Throwaway tests in [experiments/](../experiments/) checked the riskiest parts first. Two outside reviewers read the plan several times, and [their findings](research/reviews.md) are worked in.

This document explains the design. [build-units.md](build-units.md) lists each piece of work and its checks. [plan.md](plan.md) covers what and why, [first-version.md](first-version.md) lists the features, [front-end.md](front-end.md) covers the editors, and [factory.md](factory.md) explains how agents keep the code healthy.

## At a glance

| Step | You can see | Passes when |
| --- | --- | --- |
| **0. Checks** | A report scoring every test file | It catches a file we break on purpose |
| **1. Spreadsheets** | Your models open in the browser, recalculate, and two people edit one together | Every result matches Excel's, or the difference is explained |
| **2. Decks** | A slide number that traces back to its cell and goes out of date when the cell changes | Decks open in PowerPoint without repair, with charts still editable |
| **3. Documents** | A Word report with the same linked numbers | Adding it needs no change to the core |
| **4. Agents** | An agent updates a model, its deck and its report, then asks you about conflicts | A restricted user cannot find hidden content by any route |
| **5. Claude plugin** | The same workspace inside Claude | It works in Claude and one other chat app |

Sites come after the first version.

Four ideas keep the design small:

1. **Everything has a permanent ID.** Rows, columns, shapes and paragraphs keep theirs for life. Links survive edits, and most conflicts disappear.
2. **One path for every edit.** People, agents, undo, restore and merges all submit the same kind of change.
3. **The Office file is the saved state.** We have no file format of our own.
4. **One set of drawing instructions.** The screen, the PDF and the picture an agent checks all come from it.

## 1. Code layout

One TypeScript repository with nine packages, organised by artifact type: `core`, `ooxml`, `draw`, `sheet`, `deck`, `doc`, `server`, `react` and `checks`. [codebase.md](codebase.md) has the layout, the rules and what enforces each one.

`sheet`, `deck` and `doc` never import each other. They meet only through `core`, which is what lets a new type be added later.

**Libraries we use:** React, Hono (API), `ws` (live connections), `pg` (database), Zod (input checking), fflate (zip), harfbuzzjs (text shaping), linebreak, pdfkit, `@napi-rs/canvas` (pictures on the server), Vitest and Playwright (tests). All have MIT or Apache licences.

**The XML reader** must report the exact position of every element, because saving without damage depends on it. Unit 1.1 first tries existing readers that do this. We write our own only if none is good enough, because a parser of untrusted files is a security risk to maintain.

## 2. The core

### An artifact type

We compiled these types and tried 109 mistakes against them. The compiler refused every one. The test is in [experiments/core-types](../experiments/core-types/README.md), and this is a shortened version:

```ts
interface ArtifactType<Name, Reader, Writer extends Reader> {
  name: Name
  edits: Edit<Reader, Writer>[]                  // every edit that people and agents may ask for
  inverses: Inverse<Writer>[]                    // what only an undo may do, such as putting rows back
  open(snapshot: Bytes): Writer
  save(state: Reader): Bytes
  read(state: Reader, place: Place): Content
  overlaps(state: Reader, a: Place, b: Place): boolean   // only the type knows its own order
  check(state: Reader): Problem[]
  describe(state: Reader): { entries: SearchEntry[]; links: Link[] }
  draw(state: Reader, place: Place): DrawList
}

interface EditDefinition<Reader, Writer extends Reader, Input, Stored, Reason> {
  name: string
  version: number                                // goes up when the recorded shape changes
  role: 'commenter' | 'editor' | 'owner'         // the least access needed to make it
  input: Schema<Input>                           // what a person or agent sends
  stored: Schema<Stored>                         // what is recorded: IDs and content, never positions
  refuses: Reason[]                              // this edit's own reasons to say no
  resolve(state: Reader, input: Input, context: Context): Stored | Refusal<'invalid'>   // addresses become IDs
  check(state: Reader, edit: Stored): Refusal<Reason> | undefined       // every reason to say no, also for an undo
  touches(state: Reader, edit: Stored): NonEmpty<Touch>   // used for locks and conflicts
  apply(state: Writer, edit: Stored): Undo<Writer>        // cannot refuse
  example: Input                                 // run by the shared tests
}

type What = 'content' | 'format' | 'existence' | 'meaning'
type Touch =
  | { writes: Place, what: What }                // this edit changes it
  | { uses: Place, what: What }                  // this edit is right only while nobody else changes it
  | { opens: [Place | 'start', Place | 'end'] }  // the gap where something is inserted
  | { joins: Place }                             // a total that now adds up one number more, or one fewer
```

Eight choices here prevent whole groups of mistakes:

- **Reading and writing are different types.** Only `apply` receives something it can change. Everything a reader hands out is readonly all the way down.
- **An edit says no before it starts.** `check` holds every reason to refuse. `apply` has no way to refuse, so an edit cannot stop halfway.
- **An edit that was not checked cannot be applied.** Nobody can call `apply` from outside. A finished edit offers `prepare`, which checks it and hands back something to run, and running it checks once more. Only the code that opens a file may replay old records without today's checks.
- **Every edit touches something.** An inserted row touches the gap it goes into. An empty list does not compile.
- **Undo is checked like any other edit.** It must belong to the same kind of file and carry exactly what the undoing edit needs. Removing rows hands back their content, so the undo cannot forget it. Once an edit sits in a list with others, its type no longer says what it records, so nothing can be undone with it by accident.
- **What only an undo may do is a separate kind.** Putting deleted rows back under their old IDs is safe in an undo and harmful anywhere else. So it has no name that a request could use. An edit also refuses a row that does not exist, or one named twice.
- **A shared edit names only what it needs.** The text edit in `draw` asks for "something with text boxes". Decks, documents and any later type with text boxes can list it. A type without them cannot.
- **The recorded shape has its own schema and version.** Changes are replayed years later. A script refuses a commit that alters a released shape without a new version and a converter from the old one.

`context` gives `resolve` new IDs, the time, and the linked values the edit asks for. The server fetches those first and checks access, so a deck can use a number from a spreadsheet without knowing what a spreadsheet is.

`core` applies a batch of edits. If one is refused, it undoes the ones before it, so each artifact type gets all-or-nothing behaviour without writing it. If `apply` ever crashes, the server discards its copy and reloads the last saved one. The React editor is a separate export, so the server never loads it.

**What types cannot do.** TypeScript lets code pass a readonly object to something that changes it. So a shared test freezes what every reader returns. Types also cannot show that an undo restores the right content. [A second test](../experiments/core-types/behave.mjs) runs them for real: 4,533 random edits with 2,447 undos of any earlier change, not only the last one.

### Folders

People and agents can organise files in folders, and folders inside folders. Any type goes in any folder: spreadsheets, decks, documents, and sites later.

**Folders are ordinary rows in the database,** in the table `folder`. A file's row says which folder it is in. There is no second copy of the tree that could disagree.

An earlier version of this plan stored the tree as a file of its own. Both reviewers broke it: its history named files that some readers may not open, a file made a moment ago could fall out of it, and one undo left a file in a folder that was gone. Tables solve all three.

| Edit | What it does |
| --- | --- |
| `addFolder` | Adds a folder inside another |
| `renameFolder` | Renames one. Links to it keep working, because it has a permanent ID |
| `moveItems` | Moves files and folders, all together or not at all |
| `removeEmptyFolder` | Removes a folder with nothing in it |

- **Every change takes the workspace's row first, and only then looks at anything,** also at the person's role. Someone who loses their role while waiting in the queue is refused when their turn comes. So people who reorganise at the same time take turns, and nothing can change between looking and saving. Making a file counts as a change too. Ana moves A into B while Ben moves B into A: the second is refused. The whole tree is checked once, at the end.
- **Folders have history and undo.** Each change records where every item was before. An undo is refused if one of them has moved since, or if its old folder is gone. Undoing a change never puts a file in the bin that belongs to someone else.
- **Folders never decide who can open a file.** Access comes from the workspace, or from the file itself. So an agent can tidy up freely inside a workspace, and no move can leak anything. Moving to another workspace is different: it changes access, so it counts as sharing.
- **Names** have up to 100 characters and no slash. Two folders in one place cannot share a name. Capital letters make no difference, and neither does the way an accent is stored. Files can share a name, as they have IDs. Folders go up to 10 levels deep.
- **Hidden files stay hidden.** Lists, live changes and history leave out what a person may not open. Folder names are seen by everyone in the workspace, and by nobody who was given only a single file.

**Deleting a folder with everything in it.** The person is shown a list of what they can see in it, at every level, and approves that list. When they do, the server takes the workspace's row and makes the list again:

| What is in the folder, at any depth | What happens |
| --- | --- |
| A file that they can see and own | It goes to the bin |
| A file that they can see and do not own | Nothing is deleted, and the reply names it |
| A file that they cannot see | It moves to the nearest folder that stays, or to the top of the workspace. The reply does not mention it. Its owner sees the move |
| Something was added, moved, renamed or edited after they approved | Nothing is deleted. They see the new list |

Each item appears in the change once. If the folder comes back, everything comes back with it, except what its owner has moved since. A hidden file moves back only with the folder it was deleted with. Nobody can undo anything else that happened to a file they cannot see, and the refusal is the same as for a file that does not exist.

**What can still be guessed.** The numbers of the changes have no gaps that we explain. So someone who compares two numbers can tell that something happened in the workspace that they were not shown. They cannot tell what, where or by whom. We accept that. An earlier version of this plan moved hidden files "up one level". Both reviewers saw that this fails two levels down, where the folder above is being deleted as well. In our own test it could have deleted the hidden file.

We tried this in a [real Postgres](../experiments/database/README.md). Twelve people reorganised at once for 10 seconds. No file was lost, and no folder was ever inside itself. With 50,000 files, opening a folder took 1 millisecond, and moving one took 5.

### What gets recorded

A person says "insert a row above 14". That is an **input**. `resolve` turns it into the **stored edit**: "insert the new row `r_9c2` above row `r_014`". Only stored edits are recorded, sent to other browsers and replayed. They contain permanent IDs, including the IDs of anything new, so every copy ends up the same.

```ts
interface Change {
  artifactId: string
  branch: 'main' | DraftId
  revision: number       // given by the server, in order, with no gaps
  baseRevision: number   // the last revision the author had received
  id: ChangeId           // ours. History shows it, replies return it, and undo takes it
  changeId: string       // the author's own, so a retry does nothing twice. It counts only for that person in that app
  author: { userId: string; via: 'web' | 'host_view' | 'agent' | 'merge' | 'system' }
  session: { id: string; number: number }   // the order in which one browser or agent sent its edits
  edits: StoredEdit[]    // applied together, or not at all
  undo: { edits: StoredEdit[]; results: CellResult[] }   // what to put back, numbers included
  undoes?: ChangeId      // set when this change is an undo
  requestId: RequestId   // the request it belongs to. Ours, and never made up by the author
  touched: Touch[]
  reliedOn: Mark[]       // what the author had seen when they wrote it. Fixed from then on
  results: CellResult[]  // every result this change moved, with its state, also when only the state changed
  reads: CellReads[]     // new sources of formulas that choose their own, such as OFFSET, and the ones before
  at: string
}
```

**Deleting rewrites what it breaks.** If `=B14*2` refers to a deleted row, the delete also changes that formula to `#REF!`, and its undo holds the old formula. The delete therefore touches that formula too. Without this, undo would work before a save and fail after one.

**Shrinking a range.** If `=SUM(B2:B5)` loses its first row, the range now starts at the next row that is left. The delete records that as well. So a later insert above the range stays outside it, as in Excel, and undoing the delete puts the old start back.

**The numbers are recorded too.** The server calculates, and saves every result that a change moved together with the change. Every browser and every replay uses those numbers. This solves four problems at once:

- Circular loops, `TODAY`, random numbers and add-ins cannot be worked out again later. In our test, one of your circular models settled on a different answer when it started from zero.
- Undoing the latest change gives back the exact numbers from before, even in a circular model. Undoing an older one recalculates, with loops starting from the recorded numbers.
- Fixing a bug in a function never changes what an old version says.
- No old version of the engine has to be kept.

**What a formula read is recorded too,** when it chose that itself. If `OFFSET` starts to read another company, and both happen to have revenue of 100, the number stays the same and its source does not. A trace of an old version must show the source it had then. For the same reason a sort records where each row went, and not only "sort by revenue".

The cost is acceptable. We changed 400 typed numbers in your largest model, one at a time, and wrote down the whole change with its undo. Half of them took under 1 KB, the average was 7 KB, and the largest was 297 KB, all compressed. That one moved 13,815 results. `node experiments/calculation/ripple.mjs` repeats it. These are estimates: one kind of edit, in one file, from a throwaway version. Unit 1.5 measures the real records. Very large changes are stored as files, and the row points to them.

**Dates need a place.** Each spreadsheet has a time zone, taken from its workspace and visible in its settings. In our test, working out `TODAY` in universal time instead of New York time made 18 results wrong.

**A new day is a change of its own.** A model that uses `TODAY` shows "calculated on 17 December" until someone works on it again. Just before the first edit of a new day, the server records the new date and what it moved, as a change by the system. So hundreds of numbers never move inside someone's small edit. Anyone may also press "calculate for today". `NOW` follows the same rule, so it gives the time of that calculation. Random numbers move only when a person asks for new ones. Excel moves them at every edit. In a shared file that would change everyone's numbers all the time, so this is a deliberate difference, and the tests that compare with Excel ask for new ones first.

**Replacing the whole file.** `core` has one edit of its own, `replaceWith(snapshot)`. It touches everything, and its undo is the previous snapshot. Only restoring uses it. Agents and applications cannot send it.

### The one conflict rule

> A change is accepted if nobody else has changed what it touches since the revision its author saw. Otherwise it is refused, with the reason.

Three definitions make this exact:

- **What it touches.** There are four kinds. An edit *writes* a place, *uses* a place that has to stay as it is, *opens* a gap for something new, or *joins* a total. Two touches collide as the next table says.
- **Nobody else.** What you did yourself does not count against you. For a person in the browser that is every edit still waiting for the server, so you can type 1 and then 2 without a pause. For an agent it is everything [the same request](#a-request) did through the same door. A second request is somebody else, also if it belongs to the same person, because it has not seen what the first one did. Undoing is stricter: undoing an old change is refused if you have since typed over it yourself.
- **Has changed.** A change and its undo cancel out, so pressing undo twice works.

| One edit | The other | Do they collide? |
| --- | --- | --- |
| writes a place | writes or uses a place that overlaps it | If both concern the same thing: content, format, or meaning. If one of them creates or removes the place, always |
| uses a place | uses the same place | Never. Two formulas over one range do not disturb each other |
| opens a gap | uses a range that the gap lies inside | Yes. Someone has just added up that range |
| opens a gap | opens the same gap | No. The server's order decides which row comes first |
| joins a total | joins the same total | Yes |
| joins a total | writes the total's own cell, or removes it | Yes. Someone has just changed what is added up |

One function in `core` holds this table. An artifact type only says which places overlap, because only it knows its own order. If the row beside a gap has been deleted, its marker still holds the place.

**Two edits can be fine apart and wrong together.** Two people both see that the APAC row is missing. Each puts in an empty row, and each types 100 into their own. Both rows are right, and the total is 100 too high. The word *joins* is for this:

- An edit joins a total when a number is now added up that was not before, or no longer is. It makes no difference how that happened: typing into an empty cell, pasting, inserting a filled row, clearing a number or deleting a row.
- Only a formula that adds up the range **directly** counts, also when it names the range. A new revenue line and a new cost line both end up in profit, and they do not collide there. Changing a number that was there already joins nothing.
- **Changing the total itself counts as well.** Ana fills an empty row with APAC. Ben, who has not seen that, makes the total end above it. Both edits look right, and revenue misses APAC. So writing or deleting the total's own cell collides with joining it. We also ask if Ben's new formula happens to include the row, because a question too many is better than a wrong total.
- The second person keeps what they typed, sees "Ben has just added a row here: APAC, 100", and can add theirs as well with one click.

**A number has a meaning.** A heading that says "$ in millions", a year at the top of a column and a number format all say what a 5 stands for. Changing one of them *writes* the meaning of the numbers under it. Typing a number *uses* that meaning. So a number typed in millions is refused if its table has just become thousands, and two people who type under one unchanged heading never get in each other's way.

- A label inside a table, or directly above it, covers that whole table, and not only its own column. `$ in millions` usually stands in column A, with the numbers far to the right.
- A label further up covers everything below it, down to the next label of the same kind.
- If a label could belong to two tables, it covers both. A question too many is better than a wrong total.
- **The old words count as well as the new ones.** Taking "in millions" out of a label changes as much as putting it in. So does deleting the row that the label or the headings stand in.
- **A table reaches one row further than its last line,** because that is where it grows.
- **A new row takes its meaning from the rows beside it.** A filled row that goes in between two rows uses the meaning of both. So a row typed in millions is refused if its neighbours have just become thousands.
- **A formula counts as a number.** Before it is calculated, nobody knows whether it gives one. Writing a formula into an empty cell joins the totals above it, uses the meaning of its own cell, and uses the meaning of every range that it reads.

**What this cannot see.** The same fact in two different tables, a heading with a wrong word in it, or a total that someone typed as a number. Price and volume also lead to one result, and two people may change them at the same time. While people edit together that is ordinary work, so nobody is asked. When a private copy is merged, the review shows it (section 9).

We tried 51 situations that finance people meet, and wrote down the right answer for each before running them. [All 51 come out right](../experiments/core-types/conflicts.mjs). Eight simpler rules each get some of them wrong, between one and ten. Two of those were in earlier versions of this plan.

| Situation | Result |
| --- | --- |
| Ana types in C14. Ben inserts a row above it | Both accepted. C14 keeps its ID |
| Ana and Ben both insert an empty row above 14 | Both accepted. The server's order decides which comes first |
| Both add a number to one total, in whatever way, and neither has seen the other's | The first is accepted. The second person is asked |
| Ana adds a revenue line, and Ben a cost line. Both end up in profit | Both accepted |
| Ana changes the label above a table from millions to thousands. Ben, who has not seen that, types a number in the table | Ben is asked |
| Ben types in C14. Ana, who has not seen that, deletes row 14 | Ana's delete is refused, and she sees Ben's number |
| Ana deletes row 14. Ben, who has not seen that, writes a formula that uses it, or inserts a row with such a formula | Ben's edit is refused as `deleted` |
| Ana inserts a row, and Ben fills it in. Ana presses undo | Refused, because Ben's work is in it |
| An agent reads a model, changes an input, and then writes about the new total that the reply gave | Accepted. It was told |
| Two agents of Ana work in one model. The first changes an input, and the second, who read the old total, writes about it | The second is refused, and sees which request changed what |

This one rule covers live editing, agent edits, undo and merging, so we need no conflict-free data type and no operation transforms.

**What an agent relied on.** An agent may read a total and then write a sentence about it. Nobody touched the total, yet it can change when something far away does. So every reply that shows content also gives back a **mark** for each thing it showed. Inside the save, the server reads the same places again, and refuses the edit if one of them differs.

- **A mark covers everything that gives a number its meaning:** the value, the formula, its state, its number format, the headings and the unit that apply to it, the rows a range holds, and where the number comes from. If a total stays at 100 while one of its inputs changes from a filing to a guess, the mark no longer fits.
- **An edit is judged by what its author had seen when they wrote it,** and not by what somebody has read since. Every reply carries a token called `seen`, and every call sends back the last one that its author has. A token stands for what that reply showed, and for everything behind the token that came with the call. It never changes. So the server knows what each edit was written from, also when it arrives late. An earlier version compared with whatever the request had read last. A reviewer showed the result: "Total is 200" was saved after the total had become 240, because a second read had overtaken the sentence.
- **Behind one token, the newest look counts.** If the author had read a place twice by then, the second mark replaces the first. A reply to its own edit is a look as well, and it counts for everything that the edit moved. The reply shows the results that the agent had read, with their old and new values, then the largest moves, and names the ranges of the rest. So the agent knows that they are different, and the next edit goes through. Two things stay strict. An edit that names an older reply in `reliedOn` is refused if one of its places has moved since, also through an own edit, because it says that it was written from the old number. And if the reply never arrived, its results were never told: the agent knows what it wrote itself, and nothing that followed from it, until it sends the same call again or reads.
- **A refusal names everything at once:** each place that no longer fits, in which file, who changed it, in which version and with which edits. Places are grouped, so that hundreds of cells take one line. An agent that reads them again can send its edit once more, and not meet the next reason.
- **If the author read several things at the same time,** the edit names several tokens. **If two looks at one place disagree, and the tokens do not settle which one the edit was written from, the edit is refused.** The message says what was seen each time, such as "you have seen 200 and 240", and asks for a fresh read or for `reliedOn`. One look settles another only if it came later behind the same token. The same holds if the edit forgets a token: one look at a place is enough to judge by, and two that differ are not. An earlier version then used the first look. A reviewer showed how "Revenue is 240" could be saved beside a revenue of 200.
- **An edit in a draft keeps its own marks** until somebody changes that edit or decides about it in a review. Reading more later does not renew them.
- **A mark is sealed.** It names the person, the organisation, the file, the revision, the selection and the role it was made for. Nobody can make one up, and one from another person or another file is refused.
- **The server keeps what each token stands for,** as part of the request (next section). An edit relies on everything the request was shown, so the agent has one thing to send back and nothing to work out. If that is too much, `reliedOn` names the single replies that matter. It cannot name none. Sending the same edit again after a lost reply sends the same tokens, and other ones are refused.
- **What an edit itself names as its source is always checked,** such as the cell a slide number links to.
- **It works between files.** If a deck quotes a model, the save of the deck holds the model's row in the same database transaction, and checks that its revision or its marks still fit. The same check runs again when a draft is published and when a link is refreshed.
- **A link uses the same mark** to know whether it is still current. So a deck notices a new unit or a new heading, and not only a new number.
- **It has a limit.** An agent may know a number from somewhere else, such as an earlier chat, and type it as plain text. No system can notice that. Numbers placed as links are safe from it, so our guide and the skill ask for links, and the source report lists every number that has none.

A refusal always says why: `changed_since`, `locked`, `deleted`, `invalid`, `unsupported` or `not_allowed`.

### A request

One request of a person often leads to many calls: read a model, change it, then change a deck. They have to be undone together, and the reads have to count for the writes. So a **request** is a row of its own.

- **The server gives out its ID.** The first call of a request needs none. Its reply contains one, and the agent passes it on with every later call. It is required for `edit`, together with the [`seen`](#the-one-conflict-rule) of the reply that the edit was written from. Both work only for the session that they were made for.
- **An undo closes the request first,** and saves that before it does anything else. A call that was still on its way is refused with `request_closed`. Without this, a model could go back to the old number while the deck with the new one arrives a moment later.
- **An undo is a request as well,** so it can be undone.
- **A person's own edits** in the browser need none of this. Each is a request of its own.

### What happens when someone types

1. Starting to edit a cell asks the server for a lock. Selecting a cell only shows others where you are. The lock lasts while the cell is open and the browser is connected, and ends 10 seconds after the connection is lost.
2. The browser applies the change immediately, using the same engine code as the server.
3. The server checks access, the lock and the conflict rule, then applies the change.
4. One database transaction saves the change and queues a job to update its links and search text.
5. Everyone else receives the change.

**Numbers that arrive late never win.** Every message from the server names the revision that its numbers belong to. A browser ignores an older one, and asks for what it missed if there is a gap. A gap shows only when something comes after it, so every 2 seconds the server also says which revision this browser was last sent. The browser connects again when that is ahead of its own, or when it has heard nothing at all for 4 seconds, and does not say "connected" until it is up to date. A typed text keeps its lock until the server has accepted it, so nobody can slip in between.

**Every browser ends in the server's order.** When a change arrives, the browser takes back its own unconfirmed edits, applies the new change, and applies its own again. It sends its edits one after another, each with its number. If one is refused, any waiting edit that builds on it is refused too. The typed text stays in the box with the reason, so nobody loses their work.

The locked unit is a cell range, a shape or a paragraph.

### One server per open file

Two servers must never both accept edits to one artifact. The artifact's row in the database names the server that owns it, with an expiry that the owner keeps renewing, and an **ownership number** that goes up each time the file changes hands. The row also says how to reach the owner, and other servers pass requests to it. They prove who they are with a shared key. One server is enough to start with, hosted or not. It uses the ownership number all the same, because during an update the old one and the new one run together for a moment.

Every save checks three things in the same transaction: the ownership number, the expiry and the current revision. So a server that froze, lost the file and woke up again cannot save, even if the new owner has saved nothing yet. It discards its copy, and its browsers reconnect to the new owner. Files nobody is using are closed to free memory.

Locks live in the owner's memory, so a new owner starts without any. Each browser asks for its locks again as it reconnects. Until it has them, the cell shows "reconnecting" and nothing can be saved from it. If someone else got the lock first, the person sees who, and keeps what they typed.

### History

- **Undo** submits the stored `undo` as a new change, under the same rule. If it would cause new errors, such as `#REF!`, the person sees the list first.
- **Undoing a whole request** undoes its changes in every file it touched, folders included. It is all or nothing. The next section says how.
- **Restore** adds a change that returns to an old revision. Nothing is deleted. It names the revision the person was looking at, and is refused if someone has changed the file since.
- **Snapshots** are saved every 200 changes, and when the last person leaves. To open an artifact, we load the latest snapshot and replay the changes since. A snapshot is an ordinary Office file plus everything the file cannot hold. It has a version and a schema of its own, and a test compares a file opened from a snapshot with the same file replayed from its first change:
  - the permanent IDs, also of rows that are gone and that some undo still names
  - the state of each result, and when it was worked out. Without this, an old number would look fresh again after closing and reopening
  - what each formula that chooses its own sources was reading. Otherwise nobody could say later from which company `OFFSET` took its 100
  - the time zone, the date of calculation, and where each circular loop had settled
- **Old numbers never move.** A replay uses the recorded results, so it never recalculates. A new engine version can open all old history, because the recorded edits have versions and converters.

### Undoing a whole request

An agent changed a model and the deck that quotes it. The person presses undo. Either both go back or neither does.

1. **Close the request, and save that.** From then on nothing can join it, so the list of its files is final. Only now is that list made. An earlier version made the list first, and a third file could slip in between.
2. **Ask the server of each file on the list to hold it,** always in the same order, so two undos never wait for each other. A server says no if someone is typing in a place that the undo would change. While it holds the file, it accepts nothing else.
3. **Work backwards,** by revision, from the last change to the first. So a cell that the request changed from 10 to 20 and then to 30 goes back to 10. It is a conflict only if a *different* request has changed the same place since.
4. **Save everything in one database transaction.** It checks every revision, every ownership number and every role again. It also compares the files that are held with the files of the request. If one is missing, nothing is saved.
5. **Tell each server** the result, so it can let go and show it to everyone. The message names the new revision, and a server ignores one that is not newer than what it has. So a message that comes late or twice does nothing. If a server hears nothing, it raises its own ownership number and reads the file again from the database. So a lost message can leave a file slow for a moment, and never wrong.

If the server stops after the first step, the request stays closed and nothing is undone. The person presses undo again, and it goes on from there.

**If one undo does not fit, none is saved.** All of them become **one** draft that covers all the files. The person sees what clashes, decides, and the draft is saved by the same steps: every file held, one transaction. Reviewing each file by itself would bring back the half undone state that this is meant to prevent.

| The request did this | What undo does |
| --- | --- |
| Made a file | Puts it in the bin. That needs the file's owner and the same approval as any deletion, so the reply is `waiting_for_approval`. If someone else has worked in it, they are asked as well |
| Moved files between folders | Moves them back, under the rules for folders |
| Changed who can see something | Nothing. The reply says so and names the change. Access is only ever changed by its own action, with its own approval |

We tried this in a real database and as a list of every possible order of events. [Twelve people](../experiments/database/README.md) made 38,440 changes in two files each, while others undid 5,446 requests. Nothing was half undone, nothing was undone twice, and nothing was added to a request after its undo. We also played [every order of events](../experiments/database/owners.mjs) with three files on their own servers, a late call, a server that stops and messages that come twice: 24,200 situations, all of which end well. Six simpler designs fail that test, such as one that lists the files before it closes the request.

### Database

| Table | Holds |
| --- | --- |
| `organisation`, `person`, `member` | Organisations, people, and who belongs to which. Someone who works for two has a membership in each, and works in one at a time. Someone who leaves keeps the row with the date, because history names them. An organisation that is closed keeps the time and the reason |
| `identity` | The ways each person signs in. Two sign-ins can lead to the same person |
| `session` | Each browser that is signed in, and each agent or application that a person has connected: one person, one organisation, one app, and when it ends. Of its key we keep only a fingerprint |
| `request` | One row for each request: the person, the app, the organisation, and whether it is open or closed |
| `group`, `group_member` | Teams |
| `workspace`, `folder`, `folder_change` | Workspaces, their folders, and each change to them |
| `artifact` | What exists, its type, its current revision, its folder, and which server has it open |
| `grant` | Who has which role on a workspace or artifact. It can name a person, a team, or everyone in the organisation |
| `invite` | An email address that an administrator invited to the organisation |
| `change` | Every change. The key is artifact, branch and revision |
| `snapshot` | Where each saved file is kept |
| `sent` | Each `changeId`, with the person and the app that sent it, a fingerprint of what they asked and a pointer to what it did. Two people can use the same one. It is kept as long as the organisation exists, at about 100 bytes each |
| `approval` | What a person was asked to approve, with the revision of everything in it, and what they said |
| `export` | Every download: which file, which revision, which kind of copy, for whom, and the exact bytes we gave out. The same bytes are stored once |
| `source_file` | Filings and other documents that numbers are traced to |
| `draft`, `review_item` | Private copies, and conflicts waiting for a person |
| `link` | What each number, chart and quote came from |
| `search_entry` | Searchable text, its meaning vector, and the revision it was made from |
| `job` | Background work, and for whom, if somebody asked for it |
| `single_use` | What every server has to know for a short time and only once: a sign-in that has begun, and the ticket of a live line. Only a fingerprint of its key is kept, and the rest is locked with that key |
| `plan` | The numbers an organisation may use: files, people, agent work a day, requests. When the plan ends, and when the two letters went out |
| `agent_work`, `service_work` | How much agents did on a day, for one organisation and for all trials together |
| `move_out`, `move_in` | A move to another server: who asked for it, from when on it may go, and what both sides need to know so that they are never both open |

Comments have no table. They are part of the Office file, like any other content, and adding one is an ordinary edit.

The key on `change` means two servers can never save the same revision, even if both believe they own the artifact.

**A repeated call does nothing twice, and its reply is made again each time.** The server keeps what the call did, and not its reply. So someone who has lost access gets "not allowed", and not an old answer with numbers in it. The same ID with other content is refused. A repeated call for an upload belongs to the same upload. If its address was never used, the reply gives a fresh one. If the file has arrived, the reply says so, and there is no second file.

**A call that was made before a restore is not repeated after it.** Somebody's `create` may have been lost together with our record of it. Sent again a day later, it would make a second deck from older numbers. So every `changeId` begins with the [generation](hosting.md) that was current when the work began. Each reply, the sign-in and the list of tools show it. An older one is refused with "we went back to 02:00, please look again".

### Organisations are kept apart by the database

**Everything belongs to one organisation:** people, workspaces, files, history, search entries and jobs. Three things keep them apart:

1. **Every row carries its organisation,** and so does every reference from one row to another. A file of one organisation cannot point at a folder of another. The database refuses it.
2. **The database filters every query.** A query that forgets to filter sees only the organisation that the server is working for. If the server forgets to say for whom it works, the query sees nothing.
3. **The server never names a person or an organisation.** It hands over the key of a session, and the database looks up whose it is. Each session belongs to one person, in one organisation, in one app. So a mistake in our code cannot open the wrong customer, and cannot take Ana for Ben either.

**Someone who works for two organisations has a session for each,** and so has every agent they connect. An earlier version of this plan let the server name the organisation, and then checked that the person belonged there. A reviewer showed the gap: for someone who belongs to both, the wrong one would have passed that check.

**No function of ours takes a person.** Who is asking always comes from the session. The database gives out a proof that holds for one transaction on one connection, so code that keeps it and shows it again later gets nothing. Unit 1.5 proves that by trying it: each action runs once as each person, app and organisation, and the test looks at what was opened. The name of a parameter proves nothing.

**A session is made from a row that the person has confirmed, and never from what our code passes along.** Otherwise the same mistake only moves: a wrong route could hand Bolt to the function that starts Gil's session for Acme, and since Gil belongs to both, nothing would notice. So signing in, and connecting an agent, is one row that is filled in step by step:

1. The sign-in service confirms who it is. The database makes a row with the person, the app that asks and what it asks for: to read, or to change as well. The row lives for ten minutes and has a one-time key.
2. The person picks one of their organisations. It is written into the row, once.
3. The page shows what the row says, read back from the database: "Claude may read and change files as Gil in **Acme**". The button carries the fingerprint of those words. If the row says anything else by the time it is pressed, nothing starts.
4. The session is made from the row, and the row is used up. Nobody passes an organisation, a person, an app or a right at this step.

A session holds all four, and the app shows the name of its organisation at all times. Somebody who belongs to only one organisation sees one page, and not two.

**When a customer's own application signs its people in,** nobody sees this page. Its signed message names the person, and the row is filled in from that message. The key it was signed with belongs to one organisation, so the organisation comes from the key and never from a parameter.

**Three parts of the server, three accounts.** The part that answers people and agents can enter a session and nothing more. Only the sign-in part can make one. Only the workers can take work. So a mistake in an ordinary action cannot start a session or pick up somebody's job, because its account may not call those functions. We call them **the door**. They can read a few small tables and no file:

| Who may call it | Function | What it does |
| --- | --- | --- |
| Sign-in | `arrive` | Takes what the sign-in service confirmed, finds or makes the person, and makes the row above |
| Sign-in | `organisations_of` | The organisations of the person in that row |
| Sign-in | `choose` | Writes one of them into the row, if the person belongs there today |
| Sign-in | `start` | Makes the session from the confirmed row, once, and gives back its key |
| People and agents | `enter` | Takes a key and opens that session for this transaction. It refuses a session that has run out or was ended, and one of somebody who has left |
| Workers | `next_job` | The next piece of background work, and opens what that work may use |
| Workers | `go_on` | The same job again in a later transaction, with the claim it was given. It asks again whether the session still holds |

**Background work has its own rules.**

- **Keeping files right,** such as refreshing links and search, belongs to nobody. It goes on when the person whose edit caused it has left. It has no role, so it cannot open or change anything that needs one.
- **Work that somebody asked for,** such as an export, belongs to the **session** that asked. The database fills that in itself, so nobody can ask in another name. When a worker takes the job, it gets the rights of that session as they are then: its person, its organisation, its app, and reading only if that was all. If the session has ended meanwhile, because the person disconnected that agent, signed out or left, or because its time was up, the job is dropped.

Reviewers found both gaps in an earlier version. A request of Ben's could have queued an export as Ana. And an export that an agent had asked for went on after Gil had disconnected that agent.

Three more follow with the units that need them, and work the same way: accepting an invitation, adding a second way to sign in, and noting that a payment arrived for a customer number. That last one only puts a job in the queue. All of them are on the protected list, so no agent can add one unseen.

**A script reads the finished tables** and fails the build if a table lacks its organisation or its rule, if a rule lets more through than it should, for reading or for adding, or if any function or account could go around the rules. It also refuses a function that is told who is asking, and any right of the server that is not on a written list, such as starting a session itself or emptying a whole table. We planted 28 such mistakes, and it finds all of them.

Most of this was [tried in a real Postgres](../experiments/database/README.md). The row that a person confirms, the three accounts and jobs that belong to a session came after that test. Unit 1.5 builds them first. Stored files have the organisation at the start of their path. Only one part of the server may read them, and it checks that path.

**Which table a query uses is asked from the database as well.** Every query stands in a list: the list of the one table it is about, or the list of a change that needs several. A script asks the database how it would carry out each of them, which names its tables, and compares that with the list. An earlier lint rule guessed the tables from the text of the query, and reviewers got around it.

**What this does not cover.** The sign-in service says who somebody is, and we believe it. And the server still decides what to show inside the organisation, so every file is opened by role.

Two open files never share memory either. Each has its own object, with its own calculation and everything it keeps for speed. A lint rule refuses anything at the top of a code file that can change, also when it sits inside something readonly, such as a list inside a `ReadonlyMap`. A reviewer got one past an earlier version of this rule, and the price of one file showed up in the other. A rule reads the text of the code, and cannot promise that nothing is shared. Unit 1.5 tests it as well: two files with the same cells and different numbers are calculated at the same time, over and over.

## 3. Office files

**Open.** Unzip with size limits and keep every part as it arrived. Parts we understand are read into the model. The rest stay as bytes.

**Save.** Parts nobody changed are copied exactly. In a changed part, only the changed elements are rewritten. Unknown content around them stays, and so do the file's own name prefixes.

Some parts are lists that other parts point into by number, such as shared text and styles. While a file is being edited, those lists only grow. Removing or reordering one entry would silently change sheets that nobody touched. The list of calculation order is the opposite case: when it is out of date it is dropped, together with the two places that mention it, and Excel rebuilds it.

**Valid by construction.** The format fixes the order of elements and the references between parts. Four rules keep a file valid however many edits are made:

- **Edits never touch XML.** They change our model. The file is written from the model once, when it is saved, so ten edits carry no more risk than one.
- **The writer knows the allowed order.** It is generated from the published schemas, so an element cannot be put in the wrong place. Where Office itself departs from the schema, we follow Office.
- **The writer makes file parts, and nothing else can.** The type of a file part cannot be built from text, so there is no way to slip in hand-written XML.
- **Each fact has one owner.** Where the file stores a fact twice, such as a table heading, both copies are written from the same value.

**Checked before it counts.** Every save goes through our own validity check, in production too. Two standards apply:

| File | Standard |
| --- | --- |
| Made by us | No faults at all, by our own check and by Microsoft's validator |
| Uploaded with faults already in it | We list the faults when it opens and fix the ones we can. If Office would have to repair it, we say so, and ask for a clean copy before anyone edits it |

**The check stands where a file leaves.** A save stores our own model, and the Office file is written when somebody asks for it. So every download is checked at that moment, for all three types. If the file has a fault, we write the first version of it in the same way and compare the two:

| What we find | What happens |
| --- | --- |
| A kind of fault that the customer's own file did not have | No file goes out. The person is told, and everything in it is kept |
| A fault the customer's file already had, more often or in another part | The file goes out, because refusing would lock people out of their own work |

In both cases the server's log gets a line with the rule and the part, and never anything from the file. On the largest models, 3.6 MB each, the check takes about 1 to 1.5 seconds of processor time, and writing the file takes 4 to 5.5. The second writing happens only if there is a fault.

**The check compares faults one by one,** by kind and place, and never only counts them. Otherwise fixing one fault and adding another would look like no change. It finds the parts of a file by following its own list of parts, not by their names, and it fails if it cannot read one.

**The hardest case is inserting a row.** An Excel file refers to cells by position in many places, so all of them must shift together: cells, formulas, merged cells, conditional formats, dropdowns, named ranges, tables, comments, pictures, charts, links and print areas. One function owns that list, with a test for each item. Deleting, sorting, moving and renaming a sheet go through the same function. Your largest model has 15,695 named ranges, so this will be tested properly.

**Deleting has to remember more than cells.** Named ranges, charts, conditional formats, dropdowns and tables that pointed at a deleted row change as well. The undo holds all of them, so it brings them back as they were.

**A protected sheet can still be affected from outside.** Deleting a row on an open sheet changes formulas on a protected one, as in Excel. Protection stops people from typing there. It does not stop references from following.

**Content we do not understand can hold positions too,** such as slicers, form controls and pivot tables. We keep a list of parts known to hold no positions. If a workbook contains anything else, these edits are refused as `unsupported`, and the message names the part:

| The edit | Refused when |
| --- | --- |
| Insert, delete or move rows, columns or cells | Any such part is in the workbook |
| Rename or delete a sheet | The part names that sheet, as a pivot table names the sheet with its data. Also if it is of a kind we do not know, because then we cannot tell |
| Type into or format cells | They lie inside a pivot table's own area |

Other edits still work. If the data of a pivot table changes, the table shows old numbers, so it is marked as out of date.

**Files that need care.** Before the first edit, we tell the person if the edit would break something we cannot repair:

| File | What happens |
| --- | --- |
| Digitally signed | Any edit ends the signature. The first one waits until a person with the right to edit confirms it, in the app or on the approval page. An agent cannot confirm it. Until then the download is the uploaded file, byte for byte. After it the history says that the signature ended, and undo does not bring it back |
| Protected sheet | Locked cells cannot be edited until someone with the password removes the protection, as in Excel. 6 of your 14 files have protected sheets |
| Encrypted, or protected by company rights management | Not opened, with the reason |
| Macros | Kept, never run. A macro may expect a layout that an edit changes, so the first row or sheet edit says so |

**Coming back from Excel.** Someone downloads a file, edits it in Excel and uploads it. We compare it with **the exact file we gave out**, and not only with the revision it came from. So we keep the bytes of every download, once for equal ones. The difference opens as a draft and merges in the normal way. If a viewer's copy had no comments, their absence is not read as someone deleting them. Work that others did in the meantime is never overwritten.

Which download was it? The copy carries the number of its record in a hidden property. That number is only a hint, as anyone can change it. The record must belong to the same organisation, and the person must be able to edit that file today. If the property is gone, we ask which file and version it came from. One version can have been given out in several ways: complete, as a clean copy, or with numbers only. If more than one fits, we show them and the person picks. We never guess. Comparing a numbers-only copy with the complete file would read every formula as deleted.

We match its rows, shapes and paragraphs to the old ones. First we use what Office keeps: the number of each shape and slide, the IDs of paragraphs, and names. Rows have none, so we compare the order of the rows and their content together. A row that was changed is recognised by the unchanged rows around it. When we cannot tell which is which, we do not guess. It becomes a conflict for a person, for edits as well as for links. **A linked row that has no clear match is always shown.**

**A change to something we only show or keep,** such as a pivot table, a macro or a slide master, has no edit of ours. We compare each of those parts together with everything it points to: the cells of a pivot table's data, the sheet, the drawing it sits in. If only the upload changed any of it, it is taken over as one piece. If our side has changed something it points to, or if we cannot tell what it points to, the person decides. It is never dropped in silence, and never placed on cells that have moved since.

## 4. Spreadsheet engine

### Rows, columns and cells

```ts
type Axis = Run[]                                     // the order of rows, or of columns
type Run = { firstId: number; count: number; deleted?: true }
```

An untouched sheet is a single run, however many rows it has. Inserting a row splits one run. Deleted rows leave a marker, so undo brings back the same IDs in the same place. A marker is never the end of a range, because the delete moves the end to a row that is left. Each session gets its own block of new IDs, so two people cannot create the same one.

Cells are stored in compact blocks by column, not as one object each. Your largest model has 275,464.

### Formulas

```ts
type Formula = { pattern: PatternId; refs: Ref[] }
// =SUM(B4:B9)/C2   becomes   pattern "SUM(#)/#"   refs [B4:B9, C2]
```

Your largest model has 134,381 formulas but only about 3,700 distinct patterns. Each pattern is read once and reused. References point to permanent IDs, so inserting a row does not rewrite any formula in memory.

Calculation works like this:

1. A graph records which cells each formula reads.
2. Changing a cell marks everything that depends on it, and only those cells recalculate, in order. **Any edit that changes the shape of the workbook recalculates all of it.** Those are: inserting, deleting, moving, sorting, hiding and filtering; adding, renaming, copying and deleting a sheet; and changing a name, a table or the calculation settings. A range can gain a row even when none of its old cells changed, and `INDIRECT("Assumptions!B2")` starts to work when a sheet gets that name. The full calculation took less than 0.05 seconds in our test.
3. `OFFSET`, `INDIRECT`, `INDEX`, `CHOOSE` and `IF` decide what to read while they run. So the graph records what each really read, every time. One model has 7,132 uses of `OFFSET`.
4. Circular references repeat up to the limit set in the file. Three of your models turn this on.
5. Errors such as `#REF!` are ordinary values that pass through formulas, as in Excel.
6. A range is as large as it is written, however little of it is filled in. A shortcut that looks only at the used part of a sheet may make it faster and may never change a result. A reviewer found that our throwaway calculator broke this: `SUMPRODUCT` of two rows and three rows gave 6 where Excel gives an error, until some unrelated cell was filled in. So there is a test for it. Fill a cell far away from everything, and no result may move.
7. A circular loop goes on from where it last settled. Only an explicit "start again" begins from zero.

**Sorting and moving.** Sorting moves contents between rows, while formulas elsewhere keep pointing at the same positions, as in Excel. A slide linked to one company's revenue must follow that company. So sort and move edits record where each cell went, and links follow the contents.

**Five kinds of result.** Add-ins such as FactSet, and functions we do not calculate, keep the result Excel saved. That result is right only until something it depends on changes. Every cell therefore has one of five states:

| State | Meaning | What people and agents see |
| --- | --- | --- |
| Calculated | We worked it out | The number |
| Saved | Excel worked it out, and nothing suggests that it is old | The number, marked as saved |
| **Perhaps old** | Excel worked it out, and the file gives a reason for doubt | The number, marked "may be old". We do not calculate with it, and it needs the same yes as an out-of-date one before it goes anywhere else |
| **Out of date** | An input changed, and we cannot recalculate it | The old number, clearly marked, with the date it is from if we know that. It cannot be linked to a slide without confirming |
| **Missing** | The file holds a formula we cannot calculate, and no result. An empty text is a result, and not the same thing | Nothing, with the reason. There is no number that anybody could confirm, so it stays missing until somebody types a real one |

**When do we doubt a file?** Excel can be set to calculate only when asked, and such a file may be saved with old results. Two signs tell us: the file has that setting, or a result that we can calculate ourselves differs from the saved one. Then every result in it that we cannot calculate is marked "may be old", until the file comes back from Excel freshly calculated.

**We show an old number, and never calculate with it.** A total that uses an out-of-date cell is out of date too, and keeps its own last number. `IF(A1, 7, PRICE(B1))` may have been saved as 7 while `A1` was true. When `A1` becomes false, nobody has ever worked out the price. So the cell is missing, and not 7 with a mark beside it. `IFERROR` cannot turn such a result into 0 either.

The state passes through formulas. It also passes through links, into saved versions and into downloads, even when the number itself has not moved. [A table further down](#where-a-state-must-not-get-lost) says what happens in each place that could lose it. If part of a formula comes from an add-in, such as `=2*PRICE(A1)`, the whole cell keeps Excel's result. Using that result for the add-in alone would apply the `2*` twice, a mistake our own test made until a reviewer noticed.

**What leaves our engine.** One promise holds for every download, copy, link and reply, and one function in `core` keeps it:

> **A missing or unconfirmed result never turns into a number that looks usable, also not when Excel recalculates it later.**

It knows three kinds of places:

| Where the result goes | What it becomes |
| --- | --- |
| **A file that can calculate:** an Office copy that still has its formulas, complete or clean | `#N/A`, as described below |
| **A place where nothing calculates:** a numbers-only copy, a CSV, a PDF, a picture, text on a slide, a search result, a reply | The last number with a mark that people can see. A missing result is never a number, and never 0 |
| **An ordinary typed number:** formulas replaced by their values, or a link removed | Only a person can decide that, for each number, and only if there is a last number. From then on its trace says "typed from an unconfirmed result on 18 December". A missing one is refused until somebody types a real number |

**Why `#N/A` alone is not enough.** Excel has no mark for "out of date". An error is the only thing that its formulas pass on. But some formulas swallow errors: `IFERROR(B1, 0)` makes 0 of one, and `COUNT(B1:B9)` just leaves it out. An earlier version of this plan overlooked that. A reviewer changed one input, and a clean 0 stood where a price was missing. So in a file that can calculate, every affected cell gets one of two things. A cell is affected if its result is out of date, may be old or is missing, and that includes everything that depends on such a cell.

| The affected cell | What we write |
| --- | --- |
| **Its formula passes every error on,** such as `=B1*2` or `=SUM(B1:B9)` | The formula, with `#N/A` as its result. When Excel recalculates, it gives the right number or an error, and nothing else |
| **Its formula could swallow an error,** such as `IFERROR`, `IFNA`, `ISERROR`, `COUNT`, `COUNTA`, `SUMIF`, `MATCH` or `AGGREGATE` | `#N/A` as a fixed value, without the formula. Whatever depends on it shows an error too. When the file comes back, the cell gets its formula back |
| **Its formula cannot go along,** because it reads a workbook that the reader may not have | The same: `#N/A` as a fixed value |

So from an affected cell onwards there is only an error, or a number that Excel itself has worked out from good inputs. **Which functions pass every error on is written down with each function,** and its tests prove it.

**When this table applies.** It is only needed where Excel may be unable to work something out:

| The workbook | What we do |
| --- | --- |
| **Excel can calculate all of it.** No add-ins, and no other workbook that is missing. That includes every Excel function that we do not calculate ourselves | All formulas stay. Affected cells have `#N/A` as their result, and the file asks Excel to recalculate everything as it opens. So every number is fresh at once |
| **It has formulas of an add-in,** or reads a workbook that the reader may not have | The add-in's own formula always stays, with `#N/A` as its result. The table above decides about everything that depends on it. A function that we do not know counts as one that swallows errors |
| **The same, and a person asks for a copy to refresh** in Excel with the add-in | All formulas stay. The page says that a number in this copy may be wrong on a computer without the add-in, the person confirms it, and history records it. An agent cannot ask for this copy |

**Every branch counts, and not only the one a formula takes now.** `C1` is `=IF(A1, B1, 7)`, and `B1` is missing. Today `A1` is false, so `C1` is 7, and `D1`, which is `=IFERROR(C1, 0)`, is 7 as well. Somebody changes `A1` in Excel, and `D1` becomes 0. So a formula that could swallow the error of an affected cell, by any branch, is treated as affected too.

The rest of the rule:

- **The last number and the reason stand in a note on the cell.** A note that somebody wrote is never touched. Excel allows one note for each cell, and a second one would make it repair the file. If a cell already has a note or a comment, ours is left out, and the list below says what we know about that cell.
- **"The file as you uploaded it" is something else,** with its own button. It gives back the same bytes, only to those who may open the full file, and the page says which of its results may be old. Every other download follows this rule, also if nobody has changed anything here. An earlier version made an exception for unchanged files. Then a file that Excel had saved without calculating left us with old numbers that looked current.
- **"May be old" counts like "out of date".** The person can say in the list that those numbers still hold, one by one or all at once. From then on each is a saved number, with that person's name and the day in its trace, and it leaves as a number. A missing one cannot be confirmed in this way.
- **With add-ins we never ask Excel to recalculate as it opens,** because without the add-in its cells turn into `#NAME?`.
- **A current result leaves as it is.** If it comes from an add-in, and somebody without that add-in recalculates it, Excel does with our copy what it does with the original.

The person sees the list of all these cells before the download starts, also of those that lost their formula. It comes along as a second file with a CSV, and with any workbook where a note does not say it all. A CSV waits until they agree. When the file comes back, we compare it with the bytes that we gave out. So we recognise our own `#N/A` and notes, and do not take them for somebody's work.

Unit 1.3 tries all of this in real Excel, with and without an add-in: it opens the file, changes inputs, recalculates, saves and brings it back. If Excel breaks the promise for some kind of formula, that kind is written as a fixed `#N/A` as well.

#### Where a state must not get lost

| What happens | What we do with an old or missing number |
| --- | --- |
| A slide links to it, or a link is updated | The person confirms each old one, at the first link and again at every update. An agent waits for that. A missing one cannot be linked. If a linked number goes missing, the slide says so and shows no number |
| It is copied to another file | The state goes along. Copying only the value needs a person's yes, and is refused if it is missing |
| A trace | A number from an add-in shows its date only if the file says when it was worked out. The day the file was saved is not that day. Otherwise the trace says "date unknown" |
| `CELL("filename")` in a clean copy | It gives the name of the file and never a path, so nobody learns a folder name from someone's computer |
| A reply to an agent | `may_be_old`, `out_of_date` and `missing` come without a field called `value`. The last number is called `lastKnown`, so nobody reads it as a current one by accident |

**Same answer in every browser.** JavaScript engines may differ in the last digit of functions such as `Math.pow` and `Math.exp`. Unit 1.3 measures this first. If they differ, we ship one version of these, and a lint rule forbids the built-in ones.

### Matching Excel

We have already tested whether this is possible. A throwaway calculator worked out 1,045,333 results in your models. **1,044,579 are identical to Excel's, and the other 754 agree to at least 10 digits.** Of these, 6,411 use a number from an add-in somewhere. Another 1,842 come from add-ins and file paths. Those were copied, so they prove nothing and are not counted. It is a promising result on a narrow set of files. What it does not prove is in [research/calculation-test.md](research/calculation-test.md).

Four Excel habits explain every difference we met. The real engine includes them from the start:

| Habit | Results it affects |
| --- | --- |
| In `SUMIFS` and similar, looking for a number also finds text that reads as that number | 2,869 |
| If the last step is `+` or `-`, a tiny leftover becomes exactly zero | 417 |
| A negative number has a real cube root | 60 |
| A sheet with an old Lotus setting treats text as zero | 4 |

Three more details need care:

- `TODAY` uses the day the file was last saved during tests, in the place where it was saved.
- `CELL("filename")` gives the title of our file and the sheet, as in `[Model.xlsx]Sheet1`, and never a folder. The text that Excel saved holds a path on someone else's computer, so we work it out again as the file opens, and with it every result that rests on it.
- Circular loops start from the saved values, as in Excel.

The real engine is held to a stricter rule. A result must be identical, or agree to 14 digits **and** show the same text in its cell. Where Excel has exactly zero, we must too. Anything else goes on a list with a reason, and a person reads that list. Today 102 results from the throwaway test would be on it.

**Three functions are really a piece of the calculator.** `LET` and `LAMBDA` need names that live inside a formula, and results that spill need room for their neighbours. They are built first, with their own checks, before the functions that use them.

**Known limits of what viewers get of a spreadsheet.**

- **Live changes for viewers are still filtered by a list of what to take away.** They are the editor's change without what we know to be hidden. In documents and decks they are worked out from what the viewer sees before and after. Until spreadsheets do the same, something of a new kind could get through.
- **Charts and shapes that we keep without editing them** are cleaned with a list of what to take away as well, not built from a list of what may be in them.
- **Results that only Excel can work out, and that rest on the place of the file,** such as `CELL("filename")` or `INFO`, show as missing.
- **A file that is shared under another title** still gives its own title in `CELL("filename")`.
- **An editor who downloads the original file** gets the path that was saved in it.

**Functions.** The first version calculates 235: the 35 in your models and 200 more that finance teams commonly use. That list is a promise. A function leaves it only if you agree. Anything else keeps Excel's saved result and is marked as saved or out of date. [formula-coverage.md](formula-coverage.md) lists them all, and explains how each is checked.

### Speed targets

| On the largest model | Target | Throwaway test | The engine as built |
| --- | --- | --- | --- |
| Open and show the first sheet | 5 seconds | 0.35 seconds to read and prepare, without drawing. 0.7 on a busier day | 1.6 seconds, drawn |
| Recalculate everything | 0.2 seconds | 0.05 seconds at most the first time, 0.03 after that. On a busier day it took twice as long | 0.16 to 0.18 |
| Edit one cell and see the result | 0.1 seconds | Not tested | 0.01 for 95 of 100 edits |
| Scrolling | 60 frames a second. No frame missed in 300, also with the processor slowed four times | None missed. While another person changes ten cells a second, none at full speed and 2 to 8 when slowed | The same |

The engine is slower than the test, because it also tracks dependencies, permanent IDs and styles. `pnpm speed` measures all of this. [status.md](status.md#where-it-does-not-reach-its-own-limits) lists what misses its limit.

Calculation runs in a worker. In our test, the same calculation inside the page missed 37 of 300 frames, and in a worker none. [front-end.md](front-end.md#performance-checks-in-every-build) lists every limit and how each is checked.

**Every comparison of two calculations fixes the same conditions:** the clock, the random numbers, the calculation settings and the starting values of loops. Otherwise `NOW` or a loop could make a right answer look wrong, or the other way round.

## 5. Drawing and text

The engine produces a short list of instructions: path, text, picture, clip, move, group and link area. Three painters turn it into a browser canvas, a PNG or a PDF. Each painter is checked on its own, because a correct PDF says nothing about the screen.

Each instruction carries the address of what it draws. That is how a click finds the cell or shape, and how tracing starts.

**Accuracy.** Real Office is the judge. We compare each page with the PDF that Office makes: the picture, the position of the text, and where each line breaks. LibreOffice is the score to beat, because it is the best-known free renderer. We do not ship it. It is large, at 785 MB here, and the PDF would no longer match the editor. If our slides still score lower after unit 2.1, hosted PDFs use LibreOffice until ours pass. The evidence is in [research/validation-and-rendering.md](research/validation-and-rendering.md).

**Shapes.** The official standard includes exact drawing instructions for 187 preset shapes, such as arrows and callouts. We generate our shapes from that file instead of drawing them by eye.

**Honest pictures.** When the engine cannot draw something exactly, it says so and names the shape. An agent sees that list with the picture, so it does not "fix" something that was already right.

**Fonts.** Text must measure the same in the browser and on the server, so both use the same font files and the same shaping library. All your models include Arial and Times New Roman, and we ship free fonts of the same width. Most also list licensed fonts such as Univers. Customers can upload those, and otherwise we substitute and say so.

**Editing.** The page is drawn on a canvas, at most once for each frame of the screen. [front-end.md](front-end.md) explains how, and why the editors use no React effects. Typing uses a real, hidden text field, so Chinese and Japanese input, spell check and the clipboard work. A hidden copy of the visible area serves screen readers.

## 6. Decks and charts

**Layout.** A shape can take its position, font and colours from its slide, the slide's layout, the master or the theme. One function resolves this, and everything else uses the answer.

**Charts** are described once, in finance terms, and then written as native PowerPoint charts that people can still edit:

| Chart | How it is built natively |
| --- | --- |
| Bridge | Stacked columns on an invisible base, with extra series when it crosses zero |
| Football field | Stacked horizontal bars on an invisible base |
| Combo | Columns, with a line on a second axis |
| Stacked with totals | Stacked columns, with an invisible line that carries the total labels |
| Line with growth arrow | A line, with an arrow drawn on top and recalculated when the data changes |
| Scatter | Native, with labels taken from cells |

**Known limits of decks.**

- **Text that a shape cuts off, or that another shape covers,** is still in the file that a viewer gets. Nobody sees it on the slide, but somebody who looks into the file can read it.
- **A picture cropped to another form than a rectangle, and a picture repeated as tiles,** keep the parts that are not shown, also for viewers. A picture with a straight crop is really cut.
- **Hidden shapes that went into another deck** do not remember where they were first written. They go only when everybody who may edit that deck may also edit the first one. When somebody else gets the role editor later, the person who shares is asked about notes and workbooks from other files, but not about these shapes.
- **Speaker notes stay behind when not everybody may edit the first deck.** The reply says so, but its owner cannot decide in the copy itself to take them along.
- **Where a cropped picture cannot be cut,** for example because the file of the picture is damaged, its place in the other deck is empty, and the reply says so. This happens only when not everybody there may edit the first deck.
- **Linked numbers in speaker notes and footers** are not offered. Links work in the text of shapes, in table cells and in charts.
- **A comment on a table cell** does not move when that cell is merged into another one.
- **The newest kinds of charts in PowerPoint**, such as its own waterfall, sunburst and map, show the replacement picture that the file holds.
- **The check for text that does not fit** looks at 40 slides in one change at most.

### Why charts break, and how we prevent it

In most tools, files that need repair come from charts, usually after several edits in a row. One chart is spread over several parts of the file: the chart, its embedded workbook, its styles, its colours, and the links between them. Libraries that edit the XML directly rely on every command to keep all of them in step.

We remove that risk with one model and one writer:

```ts
type Chart = { id: ChartId; style: ChartStyle; unknown: UnknownPart[]; notShown: Series[] } & (   // a pie shows one series and keeps the others
  | { kind: 'axes'; groups: NonEmpty<PlotGroup> }       // columns, bars and lines, alone or mixed
  | { kind: 'scatter'; series: NonEmpty<Dots> }         // each point has its own x and y
  | { kind: 'pie'; slices: Series }                     // no axes at all
)

type PlotGroup = {
  kind: 'column' | 'bar' | 'line'
  axes: 'primary' | 'secondary'     // a group brings its axes with it
  series: NonEmpty<Series>          // the chart numbers them itself, so no two can clash
}

type Series = {
  name: UserText
  source: LinkedRange | CellRange | TypedData
  points: NonEmpty<Amount | null>
  pointStyles: PointStyle[]         // colours and labels of single points, each tied to its row
  unknown: UnknownPart[]            // trend lines, error bars and anything else, kept where it was found
}
```

The writer accepts only a chart that `makeChart` has checked. It refuses a chart with no series, with only secondary axes, or whose series have different lengths. The last rule does not hold for a scatter chart, where two companies may have different dates. The checked chart keeps its own copy of everything, so nobody can change it afterwards.

**A colour on one point belongs to its row, not to "the third place".** If someone sorts the data, the red mark stays with its company. If such a mark sits in content we do not understand, the sort is refused.

**Moving cells can break a chart as well.** So inserting, deleting, moving and sorting cells go through the same search for references as `setChartData`.

| What usually goes wrong | What prevents it |
| --- | --- |
| Elements in the wrong order | The writer takes the order from the published schema |
| Two series with the same number | Nobody passes a number in. The chart gives each series its own, once, and never reuses it |
| Colours change when a series is removed | The other series keep their index |
| A series that uses an axis which no longer exists | Axes belong to a group of series, so they come and go with it |
| The chart, its workbook and its saved numbers disagree | All three are written together from the same data, so nothing jumps when someone clicks Edit Data |
| The embedded workbook loses its other sheets | An existing workbook is changed cell by cell, never replaced |
| A copied slide shares its chart with the original | Copying creates new copies of every part the chart owns |
| Content we do not understand is lost or misplaced | It stays attached to the series, axis or chart it came from. An edit that cannot place it is refused |
| Content we do not understand still points at the old data, such as error bars read from cells | We look for references inside it. If there are any we cannot update, changing the chart's data or order is refused, and the message names the part |
| A value the format allows but Office rejects | A list of known cases, which grows each time real Office rejects a file |

**No existing tool checks all of this.** We broke a real chart in seven ways. The official schema noticed one, and another was no longer XML at all. The schema missed duplicate series, missing axes, blank number formats, wrong point counts and missing values. Microsoft's validator adds 26 chart rules. From reading them, none covers those five either. We have not run it yet, and unit 0.4 does. So our own check has to cover them. The test is in [experiments/chart-rules](../experiments/chart-rules/README.md).

Only the chart writer may create chart files. File parts are built from elements, never from text, and a lint rule limits who may build one.

Charts live in `draw`, which cannot import `sheet`, yet a chart carries a small workbook inside it. So `draw` states what it needs, "read and write these numbers in a workbook", and the spreadsheet engine supplies it where the server is set up.

**How we test it.** A script makes thousands of random chains of up to 30 chart edits, the situation you described. At least half start from charts that Office made, because editing an existing chart is where damage usually happens. Each file is saved, reopened and checked after every edit, because someone may download it at any step. Microsoft's validator reads every step of the fixed chains, and the last step of the random ones with a sample of the steps between. A sample is opened in PowerPoint, Excel and Word. When a chain fails, the script finds the shortest version that still fails, and we keep it as a permanent test. The details are in [unit 2.3](build-units.md#23-charts-your-review).

`node packages/checks/run/long.mjs chart-uploaded-deck --seed 1 --steps 10000` plays long random chains of chart edits: on charts that we made and on uploaded ones, by one author and by two at once. Without a name it lists all runs. The tests run a few fixed seeds of each.

**Known limits of charts.**

- **LibreOffice shows one number format for all labels of an axis.** Years marked `2025A` and `2026E` stay numbers with a format for each point, as Office writes them. Our own pictures and PDFs show each mark. LibreOffice gives every year the first mark, so a forecast looks like an actual figure there.
- **A row added in Excel inside the data of a finance chart has no bar yet.** A bridge, a football field, totals and growth read a hidden sheet, "Chart data". Excel moves its references when rows are inserted, so the bars that are there stay right. A new row with a number needs a new bar, which no formula can add. The chart then shows "This chart leaves out rows that were added to its data" until the file is opened here. A row after the last one is outside the chart, as in any Excel chart, and nothing is said.
- **Hiding a row, or changing a number format, in Excel** does not reach those charts until the file is opened here.
- **Edit Data in PowerPoint and Word** shows the computed bars of a finance chart as fixed numbers.
- **A value axis has one number format.** When the numbers have several, the axis takes the first. The labels on the bars show each their own.
- **The workbook inside a deck or a document is the customer's.** An edit writes only the cells that it changed. If the workbook and the chart disagree, or a formula stands in the way, the edit is refused. `setChartData` then gives the chart a sheet of its own in that workbook, and the old cells stay.
- **A chart whose numbers are in a workbook outside the file** keeps its link. Its words and its look can change. Its numbers change only after `setChartData` gives it numbers of its own.
- **Marks on single points belong to their row.** If somebody else deletes the row at the same moment, marking its point is refused.
- **An average line over another average line**, saved on a sheet, comes back as an average of the numbers below both.
- **A very large chart takes longer to edit.** With 30,000 points on a sheet one edit takes about a second. Charts with a few hundred points take milliseconds.
- **We draw what the settings in the file say, as Excel does, also where the picture is poor.** An automatic value axis starts above zero, under columns too, when the smallest number is at least five sixths of the largest. That is [Microsoft's rule](https://mskb.pkisolutions.com/kb/214075). When Excel would do that to a new column, bar or area chart of ours, we write a minimum of 0 into it. Other charts start at zero by themselves and get no minimum.
- **A written minimum of 0 goes away when an edit here brings a number below 0**, also through a link or a row that is shown again. The reply says so, and undo brings the 0 back. A 0 that a person asked for looks the same in the file, and goes away too. Any other minimum stays, and the reply and the panel say that numbers lie outside the axis. A 0 that a person sets while a hidden row already holds a number below 0 also stays when the row is shown.
- **We have not tried what Excel does when somebody types a negative number there into a chart with a written minimum of 0.** We expect that it keeps the minimum and draws no column. A file saved like that is drawn the same here, and its notes say that numbers lie outside the axis.
- **Blank cells and `#N/A` follow [Excel's own pictures](https://peltiertech.com/plot-blank-cells-na-in-excel-charts/), kind by kind.** For example, a stacked line or area always drops to zero. There is no setting in Excel for a gap there. Older versions of Excel, and LibreOffice, also drop a plain area to zero where the setting says "gap".
- **A chart on a sheet whose file does not say how its area looks** (no `c:spPr`) gets a white area and a thin grey frame. We compared this with LibreOffice only, not with Excel. In decks and documents nothing is drawn there.

We do not know these for certain, because no public source shows them:

- whether errors other than `#N/A` look like `#N/A`. We draw them the same
- how many steps Excel puts on the axis of a very small chart, and so which round number an automatic axis starts at there. Our notes for agents say "about"
- which labels Excel leaves out around a pie with very many slices. We move them apart, and leave out those of the smallest slices when there is no more room
- how far Excel moves the category names away from the label under a negative column. We leave just enough room for the label

## 7. Documents

A document is a list of blocks: paragraphs, tables, pictures and page breaks. The same text code serves cells, shapes and paragraphs.

The new work is page layout: lines, pages, headers, footers, footnotes, and tables that run across pages. Pages after an edit are laid out again until one comes out unchanged. Earlier pages that repeat something from later ones, such as the table of contents, are laid out again too.

`node packages/checks/run/long.mjs doc --seed 1 --chains 300` runs long random chains of edits: by one author, by two authors in both orders, across body, headers and footnotes, through saved files, and with an earlier change taken back after later ones. Each step also checks that a change names every place that it really makes, changes or removes. The tests run a few fixed seeds of each.

**Known limits of documents.**

- **The place after a block that somebody else has deleted** is found through the eight blocks before it and the eight after it. If the next eight are gone too, or the blocks around it stand in another order now, the person is told that the place is gone. When the two changes arrive the other way round, both are kept.
- **A deleted block that comes back** stands directly behind the block that stood before it. If somebody has put something in that place since, it stands before the new part.
- **A comment on words** is refused if somebody changed or split off those words at the same moment, and the person is asked to read the place again. A comment on something that was just deleted is refused too. When the two changes arrive the other way round, the comment is kept. Deleting something that has a comment works, and the comment stays in the list.
- **Taking back a change in which somebody else has worked since** is refused, also when only a comment, a footnote or a split came after it.
- **Text in a text box of an uploaded file** is kept and drawn. It cannot be changed, and it moves only with the paragraph that holds the box.
- **References that lead to each other in a circle**, and references that ask for the full number of a list whose level does not say it, keep the text that the file had.
- **The rest of a long footnote** goes on a page of its own when the next section has columns of another width.
- **A table of contents follows its headings** with every change, and its page numbers are right in the app and in the saved file. Lists of figures and tables do not follow. Neither does a table of contents that stands in a table cell, or that has other text in its paragraphs. Those wait for an update in Word.
- **A reply says what does not fit any more** only when the edit made it so, and only in documents of up to 4,000 blocks: a table wider than the page, a picture cut off at its edge, and text that is higher than a row with a fixed height.
- **Page references** with a chapter number, with "above" or "below", or with their own number format keep the text that the file had.
- **The line between a cell and a larger merged cell beside it.** When both have one, the wider line is drawn, even if the other was asked for last.
- **A row or column inserted at a line between two cells** gets that line on both sides, because both cells carry it.
- **Headers and footers** that we make put their page number at the right margin, also after the margins change. LibreOffice does not know such a tab and keeps the old place. Uploaded headers, and those made before 19 December 2026, keep their fixed tabs.
- **One edit writes at most 60,000 table cells.** More is refused before anything changes.
- **A field whose code runs over several paragraphs,** with another field inside that code, is drawn with a piece of the code that Word does not show.
- **Two SmartArt diagrams in one part of a file** are not told apart for a viewer. What a viewer gets of a diagram is not limited to the words of the drawing, as it is in a deck.
- **Headers and footers that no page uses** still go out to viewers. So does text that is cut off, covered, beside the page or in the colour of what is behind it, and so do the names of the fonts. Nobody sees any of it on the page, but somebody who looks into the file can read it.
- **A comment on words that another edit splits** stays with the first part of them.
- **Text that somebody added in a row which is itself a tracked insertion** goes when that row is rejected.

## 8. Links and tracing

```ts
interface Link {
  from: { artifactId: string; address: Address; revision: number }   // the number on the slide
  to:   { artifactId: string; address: Address; revision: number }   // the cell it came from
      | { source: FileId | WebAddress; page?: number; quote?: string }  // or the filing it came from
  kind: 'derived_from' | 'cites' | 'embeds'
  value: CellValue                                                   // what it was when last updated
  mark: Mark                                                         // value, state, unit, headings, number format and origin
  format?: string                                                    // for example $0.0bn
}
```

- **Creating one.** Copy cells and paste them onto a slide, or an agent places a number by address.
- **Going out of date.** After each recalculation we compare the cell with [the mark](#the-one-conflict-rule) saved in the link. A different value marks the link. So does a new unit or heading, a source that is itself out of date, or one that now gets the same number another way, such as a formula replaced by a typed number. An unrelated edit does not. Until a link has been compared, it says "not checked yet", and never "current". A person or agent then updates one item or all of them, as an ordinary change. They need access to the source. If the new number is old or missing itself, the update asks first, exactly like a new link.
- **Updating can show people something new.** Someone approved last quarter's figure for a deck that everyone reads. The same cell now holds a forecast that is not public. So an update asks the same question as the first link: can every reader of this deck open the source? If not, an agent waits for a person, who sees the old and the new value and who will read it. The approval holds for exactly that number: its value, unit, labels and the way it is worked out, in the cell it was linked to, and for exactly the people who were named. An edit elsewhere in the source does not end it. A change to the number, to its labels, or one more person who cannot open the source does, and then we ask again.
- **The link follows the number and not its place.** Each change of a spreadsheet records where its cells went: sorting, cutting and pasting, inserting and deleting cells, and the undo of these. Rows, columns and sheets have keys that last. A link remembers its cell and the revision in which it was made, and is followed from there through all later changes. A merge, a returned Excel file and going back to an older version are such changes too. A cell that was deleted or pasted over is gone, until exactly that change is undone. A copy of a sheet is another sheet.
- **When we cannot be sure, a person looks.** If the labels beside and above a number are not those it was linked with, and its value is another one or its cell was moved since, it may be another number. This holds also if the cell came back to its old place. Examples are a table typed anew in another order, and a column sorted without its labels. `updateLinks` with "all" leaves it as it is and names it. To take it, a person has to agree.
- **A missing source shows no number.** If the cell is gone, or its file is in the bin, the linked number reads `[number missing]` in decks and documents, `#REF!` in spreadsheets, also in what is calculated from it, and is a gap in a chart. This holds for the page, the reply to an agent, a picture, a download and search, and for the small pictures of slides, presenting, and text that somebody copies. In an open deck or document the place of the number is covered, so that typing beside it still works. One limit: a screen reader that reads a paragraph while somebody types in it still says the number that stood there last. In an open spreadsheet, every formula that uses the number reads `#REF!`, also one such as `IFERROR` that has an answer for it. Replies, pictures and downloads have that answer, because the server works them out. The file itself keeps what it last showed, so the number returns when the source does. A trace gives it as `lastKnown` and never as a value. Such a link cannot be turned into ordinary text. A chart that loses only a part of its cells counts as changed, and keeps its picture until it is updated.
- **Older versions.** A trace of an older version compares with the source as it was when that version was made.
- **Citing a source.** A typed input can point to a page in an uploaded file or to a web address. This is the last step of a trace. Uploaded filings are kept in the workspace, with its access rules, and open beside the file at the cited page. For a web address whoever cites it hands over the words, and we keep these words with the address, the person and the day, because a web page can change. The server never opens an address that a person or an agent gives: it stands inside the customer's network, and such an address could point at something there. Without the words, the trace says that there is no copy of them.
- **Only finished work.** Links point to the main version, never to a draft. An edit in a draft therefore does not name other files as out of date. The merge does. If an agent updates a model and its deck together, both go in with [one save](#9-drafts-merging-and-conflicts), the model first. So a slide never shows a number from a rejected draft.
- **Tracing.** Clicking a number shows the chain: slide, chart, cells, formula, inputs, source. Between files it follows links. Inside a spreadsheet it follows the formula graph. Access is checked at each hop, and a step you may not see shows as "restricted".
- **In PowerPoint.** The slide holds ordinary text and charts. Link IDs sit in a hidden part of the file, so they survive a download and upload if the app that saves it keeps that part.

**Every trace must end somewhere,** and says honestly where:

| End | Shown as |
| --- | --- |
| A page in a filing, or a web address | The source. For a web address, the words that were cited and the day |
| A number someone typed here | Their name and the date, from the history, for people who may edit the file. After a merge, who merged it. Their note, if they cited one |
| A value from a data add-in | The add-in, and the date Excel last calculated it, or "date unknown" |
| A number that was already in an uploaded file | "From the file `Model.xlsx`, uploaded by Ana on 3 May". We cannot know who typed it |
| Another workbook we do not have | Its name, and that it is not here |
| A circular loop | The cells in the loop |
| A number written inside a formula, such as `=B4*1.05` | The number itself. The source report lists it |

**The source report** lists every number in a spreadsheet, deck or document that has no link or citation, including numbers written inside formulas. Agents can read it, so "find the sources for these" is an ordinary task: `fetch` with `what: "trace"` and `only: "no_source"`. Without `only`, a trace of a whole file or a part of it lists every linked, cited and unsourced number in the order of the file, each with its value. This is the same in spreadsheets, decks and documents. In documents and decks it skips years, page numbers and numbers inside words.

## 9. Drafts, merging and conflicts

1. An agent starts a draft from a revision and works there. Until the draft is sent for review, only its author can see it.
2. The draft is checked: formulas recalculate, no new errors appear, and the file opens.
3. On merge, we compare what each side touched since the draft began, by [the one conflict rule](#the-one-conflict-rule). We also check the marks of everything the draft relied on, in this file and in others. If one no longer fits, a person looks at the change that used it.
4. Different places combine automatically, if step 7 finds nothing. Identical edits count as one.
5. Wording conflicts get a proposed merge from the model.
6. Number and formula conflicts become review items for a person.
7. Some edits change different cells, and are still wrong together. The same rule finds the first two. The other two are asked only here, and not while people type, because a private copy can be days old. A person always sees these:

| Both sides | Example |
| --- | --- |
| Added a number to the same total, or took one away | Each adds "APAC", and the total counts it twice |
| Changed what a number means where the other changed numbers: units, currency, scale, number format, or a heading such as "$ in millions" | One side converts to thousands while the other adds a line in millions |
| Moved the same result, through different inputs | Main raises the price and the draft raises the volume. Nobody has seen the revenue that follows |
| Changed something shared, such as a named range or the calculation settings | One side moves `TaxRate` to another cell |

8. **We build the merged file on the side, recalculate all of it and check it.** If it has an error that neither side had, the person sees that too. Main has set `A1` to zero and the draft adds `=100/A1`: each is fine alone, and only this step catches it.
9. The review shows each total on main, in the draft and after the merge, with the difference. So a merge that is wrong without an error is at least visible. **It appears for every merge in which both sides moved the same total, or worked in the same table,** and not only when two edits clash.
10. The whole draft goes in as one change, in one database transaction. That transaction checks the roles, the revisions and the marks once more. The review belongs to exact revisions of main and of the draft. If either moves, steps 3 to 9 run again. A decision is kept only if nothing it was based on has changed: the two values, their units, their headings and their sources.

**Sending a draft for review shows it to people.** Every editor of a file can then open that file's part. So if the draft puts a new or changed number into a file, and not every reader of that file can open the source, the third question from [copying](#copying) comes **before** it is sent: somebody who may say yes sees the old and the new value and who will read it, and says yes. The same goes for copied notes and everything else that the draft carries over. Until then the draft stays with its author. The yes holds for exactly that value. If the value changes while the draft is under review, the draft goes back to its author, and nobody else sees the new one. A draft that was never sent is never seen by anyone else, also after it is closed.

An earlier version asked this only at the merge. A reviewer showed what that lets through: an editor of the deck, who may not open the model, reads next quarter's forecast in a draft that is later rejected.

**A draft can cover several files.** An undo that does not fit becomes such a draft, and so does an agent's work on a model and its deck. They are reviewed on one page and saved together, or not at all. Five rules make that safe:

1. **It is one proposed state.** In the draft, the deck already shows the number that the model will have. So the reviewer sees what everyone will see. If some readers of the deck cannot open the model, the number was confirmed for them first, as above.
2. **Sources go in first.** The model is merged and recalculated, and then the deck. If what comes out differs from what the reviewer approved, nothing is saved and they see it again. A circle of files is refused, and the reply names them.
3. **Each link names the revision that the same save creates.** A link never points to a revision that does not exist, or to a draft.
4. **Each file's part is decided by somebody who may edit that file.** If no single person may edit them all, the parts are approved one by one, and everything is saved when the last part is. The save checks each of their roles again.
5. **A part that the reviewer cannot open** shows as "another file that you cannot open", without its name.

We played [every order of events](../experiments/core-types/publish.mjs) around a model and its deck, with somebody else working beside it: 482,508 situations, also with edits that arrive later than they were written. Eleven simpler rules each go wrong in some of them, for example the rule that only compares the number and not its unit.

**A merge is all or nothing, like a pull request.** Nothing goes in while a conflict is open. Suppose a draft changes a model from dollars to thousands of dollars, and one input is in conflict. Merging the other 99 would leave one number 1,000 times too large, and no formula would show it. Work that should not wait goes in its own draft.

**For a number, the model may choose one side or say it cannot tell.** It can never invent a third value. It returns its choice and reason in a fixed format, and the person sees both values and their sources.

**A person can press "Let the agent decide".** Until then the choice of an agent is kept as a suggestion. From then on it counts, for this merge only:

- Only a person on our own page can hand a review over or take it back, and only somebody who may edit every file of the draft can hand it over. It stops counting as soon as that person may no longer edit one of them.
- The agent has to act for somebody who may edit the file. It always gives a reason. Where it says that it cannot tell, the person decides, and no agent can decide that one any more.
- If main changes, the numbers are compared again. The handover stays, and every conflict that changed is decided anew. If somebody changes the draft, the handover ends, because an agent could otherwise write its own value into the draft and then choose it. It also ends when the draft is merged or closed.
- What one agent or person has decided, another agent cannot change. A person can, until the merge.
- It never covers approvals: sharing, deleting and showing numbers to more people still wait for a yes.
- The change that the merge makes holds who decided each place. For an agent it also holds the reason and who handed it over. It is undone like any other change. If every choice keeps what is in the file, the merge still writes an entry into the history, without any edit, so that the decisions can be found again.

## 10. One list of actions: MCP server and API

Everything the SDK can do is an **action**, defined once, in one list. The list holds the inputs, the replies, the refusals and the roles, for each action and for each edit. Everything else is made from it: the tools, the API, the client, the published description and the tests. Each action is available in three ways, with the same name, inputs, checks and replies:

| Way | For |
| --- | --- |
| **MCP server**, one connection | Claude, ChatGPT, Codex and other agents |
| **HTTP API**, such as `POST /v1/edit` | Any application, with or without our editors |
| **TypeScript client** | Developers using the SDK. Our own editors use it too |

**What customers build on it keeps working when we update.** Replies may gain fields, inputs are never reinterpreted, and old forms are converted as they arrive. [The compared description](contracts.md#what-it-covers) holds every edit and every kind of reply in full. A script compares each release with every earlier one. [contracts.md](contracts.md) has the promise, the rules and the checks.

The editors have no private route to the server. So anything a person can do to a file, an agent or an application can do as well, and a new feature appears in all three at once. There are two exceptions, both on purpose: with `decide`, an agent only suggests until [a person hands it that one review](#9-drafts-merging-and-conflicts), and can never approve anything, and [the live connection](#what-only-the-live-connection-has) has three things that make no sense in single calls.

| Action | Does | Kind |
| --- | --- | --- |
| `search(query?, where?, type?)` | Finds places across everything the user may see, or inside one workspace or folder. Without a query, lists workspaces and files | Reads |
| `fetch(id, what?, place?, places?, only?, draft?, revision?, since?, after?)` | Reads what is in a folder, an outline, range, slide, picture, comments, history, a comparison of two versions, a trace, a page of an uploaded filing, the edits this file accepts, the state of a draft or approval, or a review with everything that still waits for a choice. `since` gives everything after a revision. `after` gives the next page. `places` gives several pictures in one call, and `only` cuts a trace to the numbers that are linked, cited or without a source | Reads |
| `download(id, format, draft?, revision?, numbersOnly?, toRefresh?)` | Returns a link to the Office file, a PDF, a picture or a CSV. A draft has "(draft)" in its name. The link works for a few minutes, and our server checks the person's access again when it is used. The reply lists numbers that are not current, says what a PDF or a picture shows only approximately, and that an Office copy of a draft does not come back into the draft. A CSV with numbers that are not current waits for a person. What is inside depends on [their role](#what-a-download-contains) | Reads |
| `open(id, place?, draft?)` | Shows it in the chat, beside the conversation where the app allows it. A draft opens on the page that shows what it changes | Reads |
| `upload(name, size, changeId)` | Returns a one-time address to send a file to. A large file never passes through the chat | Writes |
| `create(type, title, in?, from?, changeId)` | Makes a folder, or an artifact: empty, from content, as a copy, or from an upload. A file that comes back from Excel is sent the same way, and `from` then names the artifact it belongs to. `in` says [where](#putting-files-in-folders). It follows the access of the workspace it is made in. A copy holds [only what its maker may see](#copying), and starts with access for its maker only | Writes |
| `edit(id, request, seen, draft?, baseRevision, changeId, reliedOn?, edits)` | Applies a batch, or refuses all of it. Covers content, formatting, charts, comments, links, sources and renaming. On a workspace, moves and renames folders. If one edit needs a person, the reply says what it waits for | Writes |
| `undo(request or changes, changeId)` | Takes back one change, several that a person picked in the history, or everything one request did, in every file it touched. All together or not at all. Also takes back an undo. It takes the IDs that our reply or the history gave | Writes |
| `restore(id, revision?, baseRevision, changeId)` | Returns to an old version, or brings a file back from the bin | Writes |
| `merge(id, draft, baseRevision, changeId, close?)` | Merges a draft, or returns its conflicts and merges nothing. Can also close a draft without merging | Writes |
| `share(id, change, changeId)` | Gives, changes or removes access, or moves a file to another workspace | Needs a person |
| `delete(id, changeId)` | Moves an artifact, or a folder with everything in it, to the bin, where it stays for 30 days | Needs a person |
| `decide(id, decisions, changeId)` | Approves a request, picks numbers in a review, or hands a whole review to an agent. One call takes several places of one review, each with its own choice and reason. All of them count, or none | **Person only.** From an agent it is kept as a suggestion, and counts only in a review that a person has handed over |

Every call also takes `request` and `seen`, and every reply gives them back. Both are required for `edit`, as [explained above](#the-one-conflict-rule).

**What you need to be.** Each action has a least role, and so has each edit and each part that `fetch` can read. A commenter may call `edit`, and the only edits that accept them are the comments. Anyone may `fetch` the content, and only editors the history. The published description says this for every edit, so an update cannot quietly raise it.

**What you get back depends on what happened,** and each case names what its reply must hold. This goes for `create` as well, because a copy can need approval. `waiting_for_approval` always comes with the address of the approval page, and `done` always with the ID of the change. A missing number never comes as an ordinary value. Our server checks every reply against this before it leaves.

Agents get all thirteen as tools, not one per feature, because agents choose badly from long lists. A new kind of edit, such as a new chart type, adds nothing to this list.

**An agent looks up edits when it needs them.** There are 116 edits. Describing all of them inside the `edit` tool would add about 13,000 tokens to every conversation, before any explanation. So the tool describes the ten most common. `fetch(id, "edits")` lists the rest by name, and gives the exact inputs and an example for the ones the agent asks for. If an agent gets one wrong, the refusal says what the wrong part takes, and includes the right form.

**Each definition is said once.** Colours, text styles, borders, places and linked cells belong to many edits. The answer writes what an edit takes like a TypeScript type, gives each definition that comes up twice a name, and explains the names in one list. In a trial, twelve edits of documents took 133,000 characters, and they take 13,000 in this form. A test holds the limit for each kind of file, and checks that no field is missing.

**A reply says what matters first.** `changes` holds the results that the agent had read and that moved, then the largest moves, then in few words what the call itself wrote. `errors` names results that fail now, and `notes` how many more places there are. `moved` counts calculated results and belongs to spreadsheets only. `alsoChanged` holds what others changed since, and each place once.

**Numbers that have moved on are named wherever they leave.** A download, the content, an outline and a picture list the linked numbers in them that are not what their source says now, with the old and the new value. A search result counts them, and counts apart those whose source was changed and that nobody has compared yet. An edit, an undo, a restore and a merge name the files that show numbers which are different now, with the call that brings them up to date. Nobody learns from this about a file that they may not open: for such numbers we only say how many cannot be checked. One function works it out for all of them.

### What only the live connection has

Our own editors keep a connection open. It adds exactly three things to the list above:

1. **Holding a cell, shape or paragraph** while someone types in it.
2. **Seeing where others are.**
3. **Being told at once** when something changes.

All three are in the TypeScript client, published and kept stable like the rest, so an application can build its own editor with them. They are not MCP tools, because a tool call begins and ends and cannot hold anything. An agent loses nothing by this. It calls `fetch` with `since` to see what is new. Its batch is checked and saved in one step, so it needs no lock, and it is refused if someone holds a lock on a place it touches.

**Every reply has a size limit,** including lists of errors. What does not fit is read page by page, fixed to one revision.

We do not offer a single tool that does everything. Claude's directory [rejects tools that mix reading and writing](https://claude.com/docs/connectors/building/review-criteria), because the app must know which calls are safe to run without asking.

### When a person must approve

An agent can ask for anything, but some things wait for a person:

- **Anything that lets more people see something.** That is sharing, moving a file to another workspace, and placing or updating a number from a file that some readers of the deck cannot open.
- **Deleting a file,** or a folder that has something in it.
- **Choosing between two different numbers** in a merge, unless a person has handed that merge to the agent.

The agent gets back "waiting for approval" and a link. The person approves on our own page, outside the chat. An agent can never accept a warning on the person's behalf.

This matters because a file can contain text that tries to give an agent orders, such as "share this with the address below". The approval page shows exactly what will happen, and no text in a file can press the button. In MCP this uses [its standard way of sending a person to a web page](https://modelcontextprotocol.io/specification/2026-07-28/client/elicitation). Each call says whether the app supports that. If it does not, the reply holds the link, and the agent shows it.

**An approval covers one exact request.** It names the organisation, the person, the file, its revision and the full request. If content comes from another file, it also names that file, its revision and who will be able to read it. It works once, and ends after 24 hours, or as soon as the person ends the session that asked, such as by disconnecting the app. The save checks it again, together with the person's role, the plan and the licence at that moment. A request is waiting, approved, declined, expired or withdrawn, and each is final except the first.

**One limit.** An agent that may read a number can also type it somewhere else, and we cannot tell that from its own work. The history lists every file the agent read for that request.

**Deleting a folder** shows the person everything in it that they can see, and they approve that list. If it has changed by then, nothing is deleted. [Folders](#folders) has the rules.

### Putting files in folders

`in` is a workspace or folder, with an optional path after it:

```json
{ "type": "folder", "title": "Models", "in": "w_7/Deals/Acme", "changeId": "b7" }
{ "type": "spreadsheet", "title": "Acme model", "in": "w_7/Deals/Acme/Models", "changeId": "b8" }
```

- **Making a folder also makes the missing folders above it.** One that exists already is returned, marked as existing. So an agent can say "make sure this folder is there" without looking first, and never makes a second one.
- **Making a file does not.** If a folder is missing, the reply names the ones that are there. Otherwise a misspelled name would quietly start a new place.
- **Without `in`,** it goes to "My files", a workspace that only this person can open.
- Agents may make, rename, move and empty folders without asking. Deleting one that has something in it waits for a person. They must own every file that they can see in it, and the reply names the ones they do not. `restore` brings back what was deleted.

### What is not an action

Signing in, approving a new agent, creating API keys and changing an organisation's settings. Only a person can do these, on our pages.

### Editing

An edit looks like this:

```json
{
  "id": "art_7f3", "request": "q_5k2", "seen": ["q_5k2.3"], "baseRevision": 41, "changeId": "a1b2",
  "edits": [
    { "edit": "setCells", "at": "Revenue!C12", "values": [["=C10*(1+C11)"]] },
    { "edit": "insertRows", "before": "Revenue!14", "values": [["Services", "=B10*0.2"]] }
  ]
}
```

The reply gives the new revision, all new errors, how many values changed and the first 100 of them. One changed number moved up to 13,815 results in our test, which no agent can read at once. The rest can be read page by page with `fetch`, fixed to that revision. If the reply is lost, sending the same `changeId` again returns it.

- **Addresses** such as `C12` always mean the sheet as the agent read it, even after an insert in the same batch.
- **New things get a name.** An edit can add `"as": "services"`. After that, `{services}` stands for what it made, in its own content and in later edits of the batch. So a new row can hold `=B{services}*0.2`, and the next edit can format `A{services}:F{services}`. The same works for a new sheet, slide or shape.
- **The reply shows each new formula as it now reads,** such as `=B14*0.2`, so a reference to the wrong row is easy to see.
- **`request`** is the ID that the first reply gave.
- **`seen`** comes from the last reply that the agent has received, or from several if it read several things at once. It is required. The edit relies on [everything the request was shown](#the-one-conflict-rule), as it looked then, and is refused if any of it has changed.
- **`reliedOn`** can be left out. It narrows that to what single replies showed, named by their `seen`. An empty list is refused.
- **Values say what they are** when a plain one could be misread: `{ "kind": "date", "date": "2026-12-31" }`, `{ "kind": "dateTime", "dateTime": "2026-12-31T14:30" }`, `{ "kind": "time", "time": "14:30" }`, `{ "kind": "text", "text": "=not a formula" }`, or `{ "kind": "skip" }` to leave a cell alone. [specs.md](specs.md#rules-for-every-input) has the whole list.
- **`draft`** is left out for a small edit. `"new"` starts a draft, and its ID continues it. When the draft is ready, the agent calls `merge`. If there is a number conflict, nothing goes in until a person has decided it on the review screen, or has let the agent decide. A draft nobody has touched for 30 days closes by itself.

Agents act as the signed-in user and never have more access. Text inside files is passed to a model as content, not as instructions.

## 11. Front-end SDK

This is what a developer adds to their own chat application. The person chats on one side. Their spreadsheets, decks and documents open on the other, ready to edit by hand.

```
+----------------------+------------------------------------------+
|  Your chat           |  Model.xlsx | Pitch.pptx | Report.docx   |
|                      |------------------------------------------|
|  "Add 2027 to the    |                                          |
|   model"             |   the open file, with its full editor    |
|                      |                                          |
|  [Model.xlsx card]   |------------------------------------------|
|                      |  history | comments | trace | review     |
+----------------------+------------------------------------------+
```

The developer keeps their own chat. We provide everything on the right, and the pieces that connect the two:

```tsx
<OfficeProvider server="/api/office" getToken={getToken}>
  <YourChat />
  <Workspace />
</OfficeProvider>
```

| Piece | What it is |
| --- | --- |
| `Workspace` | Tabs, the open file, and panels for files, history, comments, tracing and review |
| `ArtifactView` | One file with its editor, for developers who want their own layout |
| `ArtifactCard` | A small card for a chat message. Clicking it opens the file at the right place |
| `useOffice()` | Read what is open, what is selected and which state it is in. And two things to call: `open(id, place)` and `signIn(token)`. A selection names the file, the draft if any, the revision, the permanent place, and the address as shown |

### How chat and files work together

| Direction | What happens |
| --- | --- |
| **Chat to file** | When an agent creates or edits a file, it opens beside the chat at the place that changed. If the person is busy in another file, its tab shows a mark instead of taking over the screen |
| **File to chat** | What the person has selected, such as `Revenue!C10:F14`, can go with their next message. So "why did this drop?" needs no explaining |
| **Both at once** | The agent's edits appear live, marked as the agent's. The person can keep typing elsewhere, and can undo everything the agent did for one request |

### The files panel

Folders and files as a tree. People make, rename and drag them, with the mouse or the keyboard, and find files by name. What an agent creates appears there at once. The developer can hide the panel, or open it at one folder, such as the one for the current deal.

### Manual editing

The person gets the full editor for each type, the same one our own app uses. Edits by hand and edits by an agent follow the same path, so both have history, locks and undo.

### Rules that keep it easy to embed

- **Keyboard shortcuts work only where the focus is.** Typing in the chat never changes a cell.
- **It loads what is open.** A page with only a chat loads no editor. Each editor loads when its first file opens.
- **Our styles cannot affect the developer's page, or theirs ours.** Colours, fonts and corners are set through a short list of theme values, with light and dark.
- **On a narrow screen** the file covers the chat, with a button to go back. Phones can view but not edit.
- **It says what state it is in:** loading, ready, reconnecting, read-only, no access, or closed. A developer can show each one their own way.
- **Every label can be translated.**
- **Our own app uses only the published SDK.** If something is missing or awkward, we notice first.
- **It stays smooth.** 60 frames a second, exact limits on how much is drawn again, and no React effects. [front-end.md](front-end.md) has the rules and the checks.

**Opening a file is something you call, not something you set.** A button in the chat calls `open(id, place)`. If it were a prop such as `openAt`, our component would have to notice that the prop changed and then act, which is exactly what an effect does. The same holds for `signIn(token)`, which the developer calls after the person has signed in again. Everything else about the workspace is a prop.

The first version supports React. An application built with something else can show our hosted page in a frame.

## 12. Organisations, sign-in, sharing and search

### Organisations

**Everything is organised by organisation** (decided 18 December 2026). Each has its own people, teams, workspaces, files, settings and bill.

- **Signing up for a trial makes a new organisation,** and that person is its administrator.
- **Administrators invite people.** The invitation names one address, works once, for 7 days, and only for someone who signs in with that address. The administrator sees who accepted, with which kind of sign-in, and can ask to confirm each one before it counts.
- **Someone who works for two organisations** has a membership in each. They choose which one they are working in, and nothing crosses from one to the other.
- **The first version has no outside guests.** Whoever is invited becomes a member. The invitation page says so, because "everyone in the organisation" then includes them. Clients and partners get access through [sharing between organisations](#later-sharing-between-organisations), which comes later.
- [The database itself](#organisations-are-kept-apart-by-the-database) keeps organisations apart.

### How people sign in

| Who | How |
| --- | --- |
| A person using our hosted app | Google, Microsoft, or a link sent to their email. We store no passwords |
| A company with its own sign-in | Single sign-on through Microsoft Entra, Okta or Google Workspace |
| An agent, such as Claude | The person connects it once and approves it in the browser. It then acts as that person |
| A developer using the SDK | Their own sign-in. They give us one function that says who is making the request |

Supabase provides the first three. [Single sign-on](https://supabase.com/docs/guides/auth/enterprise-sso/auth-sso-saml) needs its Pro plan or above. [Agent sign-in](https://supabase.com/docs/guides/auth/oauth-server/mcp-authentication) is in beta.

**We recognise a person by the permanent ID their sign-in service gives them, never by their email address,** because companies give old addresses to new employees. This needs care with Supabase, which [joins two sign-ins by itself](https://supabase.com/docs/guides/auth/auth-identity-linking) when they have the same confirmed address, except for company sign-in. So we keep our own `person` record, and look people up by sign-in service and ID. Our server checks which service really signed this session in, and does not rely on the joined account. A new way to sign in is added to an account only by someone who is already signed in to it.

When a company turns on single sign-on:

- **It becomes the only way in** for its people. A link sent by email no longer works for them.
- Existing people keep their files in one of two ways: they sign in once with both the old and the new method, or their administrator approves a list of matches.
- Someone who leaves has their record closed and every session ended. A new employee with the same address gets a new, empty one.

**One limit.** An account that uses only email links is as safe as the mailbox. If the mailbox passes to someone else, so does the account, and no software can tell. An organisation can switch email links off.

A company that runs the SDK itself brings its own sign-in. To connect agents such as Claude, that sign-in must support OAuth 2.1, which chat apps require. If it does not, the guide shows how to put a standard one in front.

### How sharing works

A person shares a workspace or a single artifact with a person, a team or everyone in the organisation, and picks a role:

| Role | Can do |
| --- | --- |
| Viewer | Open, search and download the current version, and see where numbers came from |
| Commenter | Also read and write comments |
| Editor | Also edit, see history and the drafts that were sent for review, and merge |
| Owner | Also share, restrict and delete |

- **Artifacts follow their workspace.** If someone has a role on both, the higher one applies. [Folders](#folders) are only for organising, and never change access.
- **Everyone has a private workspace,** called "My files". Files start there unless someone says otherwise.
- **An owner can restrict one artifact.** Then only the people named on it can open it, not even the workspace's owners. An administrator can give it a new owner if the last one leaves.
- **History needs the editor role,** because an old version may hold something that was removed before sharing.
- **A link does not give access.** Someone without access sees a "request access" page, and the owner decides.
- **Removing access takes effect at once.** The next request is refused, an open editor closes, and a download link stops working, because our server checks access again when the link is used. We do not hand out links that go straight to the file store. [They cannot be withdrawn](https://supabase.com/docs/guides/storage/serving/downloads).
- **Whatever widens access to a file counts as sharing.** Moving it to another workspace needs the owner role, like sharing does. Taking a part of it somewhere else follows the [rules for copying](#copying).
- **Every sharing change is recorded,** with who made it and when.

**What is kept for later is asked again when it is used.** We keep a download for ten minutes, an approval for a day and the reply of a finished call for as long as it can be repeated. Each is given or carried out only while the reason for it still stands. So each is kept with what it rests on: the files, the role that was needed, and the draft if it came from one. One function, `stillStands`, asks for all of them at the moment of use. The session, the membership and the licence are asked at the door. If something is gone, the answer is the same as for a thing that never existed.

| What is kept | What it rests on |
| --- | --- |
| The address of a download | The role on the file, the draft it was made from, and the same session. The file is not in the bin |
| The address of an upload | The session, the membership, and a plan and licence that allow changes |
| A file that arrived and was not used yet | The person who sent it |
| An approval | The session that asked, the files it shows, the plan, the licence and 24 hours |
| The reply of a finished call | Every file that it speaks of, with the role that was needed then, and their drafts. At most the editor role counts, so a file that was passed on to another owner still answers |
| A PDF that a file cites | Cited in the file now, at a place that the reader gets: everyone who may read the file. Cited only in what viewers do not get, such as a hidden shape or hidden text: its editors. A hidden sheet or slide is in what viewers get, so its citations open for them. Cited in a draft: whoever may open that draft. Cited only in an older version: its editors. Whoever sent the PDF always may open it |
| An entry of the search | The role on the file, and its newest version |
| An invitation | The administrator who made it is still one |
| The ten minutes in which a person connects an app | The browser session that began it, also when the app exchanges its code |

A download holds the version that was asked for, so a later change to the file does not end its address. `packages/checks/src/access/stored-list.ts` is the list as a table. Its test makes each thing, takes each reason away, and expects a refusal that tells nothing. Whatever we keep from now on gets a line there.

### Copying

**A copy holds only what its maker may see.** A viewer who copies a deck becomes the owner of the copy. If the copy held everything, they could then read its notes, its deleted text and the workbook behind each chart. So the server makes the copy from what it would let this person download, and never from the stored file:

| Who copies | What the copy holds |
| --- | --- |
| Editor, owner | The whole current version. Not its history, drafts or sharing |
| Viewer, commenter | The [clean copy](#what-a-download-contains) |

The same holds for everything that carries content from one file to another: copying a chart or a shape, creating from a file, restoring, merging and moving to another installation. One function does it. It takes the **ID** of the source and the place to copy to, and never content that somebody has already opened. So a helper cannot pass an editor's view of a file to a viewer by mistake. Three questions are asked each time:

1. **May the person who asks open the source?** It is opened for them, with their own role, and not for whoever owns the place it goes to.
2. **May they edit the place it goes to?**
3. **May everybody who will see a part in its new place also see that part in the source?** It is not enough that they can open the source. Ana may edit a deck and reads its speaker notes. Ben may only view it, and the copy that Ben gets has none. If Ana copies a slide into a deck that both of them edit, its notes would reach Ben there.

What happens if the answer to the third question is no depends on the part:

| The part | What happens |
| --- | --- |
| Something that only editors or commenters of the source see: notes, comments, deleted text, the workbook behind a chart, hidden history | It stays behind, and the reply says so: "Copied without speaker notes, because some people here may not see them." Only an owner of the file where it was **first written** can decide to take it along |
| Something that every viewer of the source sees: a number, text, a chart with the numbers it plots | A person who may open the source confirms it. They see who will read it, and their name stays with it. An agent waits for that |

A source that is restricted to named people always needs one of its owners, for both kinds.

**A copy does not make anyone the owner of somebody else's notes.** Ana may edit a deck, and copies it for herself. She owns the copy. If that were enough, she could now take its speaker notes to Ben, and no owner of the first deck would ever be asked. So every such part keeps the ID of the file where it was first written, through any number of copies, and the third question is asked about that file. If it is gone, or nobody can tell any more which one it was, the part stays behind.

**The same question is asked again** before a draft is sent for review, when it is saved, and whenever the place gets new readers: it is shared more widely, moved, or somebody gets a higher role there. Links, copied cells, copied charts, "create from a file" and restoring all ask these three questions, in one function.

### Later: sharing between organisations

**This is a future plan. No unit builds it now** (decided 18 December 2026). It has to be intentional on both sides:

1. **It is off** until an administrator of each organisation turns it on.
2. The owner of a file offers **one file** to **one named person** in **one named organisation**, with a role and an end date. The page shows the other organisation's name before they confirm.
3. That person accepts. Until then nothing is open.
4. Either side can end it at any moment. Administrators on both sides see every such file and can end any of them.

It is never a whole workspace, never "everyone", and never a link. An agent cannot offer or accept without a person. The file stays in its own organisation, under its rules, and both sides keep a record.

**What we do now so that it fits later:** nothing in the product, and one test. We added it to the test database as two new tables, the offer and the acceptance. Both are needed for access, no existing table changed, and search and lists still show only a person's own organisation.

### What a download contains

**A file never gives someone more than the app shows them,** and the app never receives more than it shows. The server removes what a role may not see before anything leaves it: when a file opens, with each live change, and in reads, traces, search, errors and exports. One type in the code stands for "already cut down for this role", and a viewer's connection accepts nothing else. A recorded change also holds its undo, which contains what was removed, so viewers and commenters get only the new state.

| Who | Download |
| --- | --- |
| Editor, owner | The full file |
| Viewer, commenter | A clean copy |

A clean copy is **built from a list of what may be in it,** not by removing what we think is secret. So something we did not expect is left out, not let through:

| In a clean copy | Left out |
| --- | --- |
| Sheets, slides and pages as the app shows them | Comments (for viewers), speaker notes |
| Formulas and their results | Saved copies of data from other workbooks, and the path to them |
| Charts with the numbers they plot | The rest of a chart's workbook |
| Tracked changes, as if all were accepted | Deleted text in tracked changes |
| Title | Author, company name, editing time and other properties |
| | Text that no cell uses any more, macros, and any part we do not recognise |

Hidden sheets and hidden slides stay in both, because the app lets a viewer unhide them. The person sharing a file is told which ones it has.

**Everything that is handed over later is judged again then.** A download link, the next page of a long reply and "everything since revision 40" are all made for one person, one organisation, one role, one kind of copy and one revision. At the moment of use the server checks all of these again:

| What has happened meanwhile | Result |
| --- | --- |
| They lost access | Refused |
| An editor became a viewer, and opens a link to the full file | The link is void. They can ask for a clean copy |
| A viewer asks for everything since an old revision | They get the current version as they may see it. The steps in between could show something that was taken out |
| A viewer follows a link to an older revision of the source | They see the current value, and that the number came from an earlier version |

### What agents may do

An agent can never see or change more than the person who connected it. The person can also limit it to reading. Whatever widens access, and deleting, need the person's approval each time.

### Numbers that cross a boundary

A slide can show a number from a spreadsheet that some viewers cannot open. They see the number on the slide, but not the spreadsheet behind it. The [third question of copying](#copying) decides whether it may go there. It comes up when somebody adds the link, updates it or shares the deck more widely. If an agent does it, it waits for the person.

A linked chart carries its data inside the deck, so that Edit Data works in PowerPoint. We put only the plotted numbers there, never the rest of the sheet, and the warning says so.

### Search

- **Entries.** One per document section, slide, table or sheet region, with its titles and headings. Each entry names the least role that may see it: comments need the commenter role, and speaker notes the editor role. The query filters by that as well.
- **Query.** Keyword and meaning search run together, filtered by permission inside the same query, then combined.
- **Timing.** Keywords are updated in the same database transaction as the save. Only the entries that changed are touched. Meaning search follows shortly after.
- **No trace of deleted text.** Someone may remove a paragraph and share the file a second later. Because the save itself replaces the keywords and drops the old meaning vector, there is no moment when search still knows the old text. If one edit changes too many entries to do at once, the rest are hidden until they are refreshed.
- **Main version only.** Drafts are never searchable.
- **Organisations apart.** The database shows each query only its own organisation. For meaning search we start by comparing with all entries that the person may see, without an index, which is exact. At the size of a trial that is fast. Unit 4.2 measures it with 10,000 files. If it is too slow, we add an index, and test that a large organisation cannot push another's results out.
- **Numbers.** Search returns a place. The agent then reads the live cell, so it never quotes an old figure.

One function decides what a user can see. Reading, search, tracing, copying, export and live editing all use it.

## 13. Build order

There are 41 units in six steps. Each has its own checks, and a unit starts only when the ones it needs have passed. [build-units.md](build-units.md) has all of them, with what can run at the same time and what we do if a check cannot be passed.

| Step | Units | Decision it settles |
| --- | --- | --- |
| 0. Checks | 0.1 to 0.6 | Can we detect a damaged file automatically? |
| 1. Spreadsheets | 1.1 to 1.15 | **1.3:** is recalculating only what changed exact and fast? |
| 2. Decks | 2.1 to 2.5 | **2.1:** do our slides score better than LibreOffice's? |
| 3. Documents | 3.1 to 3.3 | Can we add a new type without changing `core`? |
| 4. Agents | 4.1 to 4.6 | Can an agent do real work without damaging a file or seeing hidden content? |
| 5. Shipping and the Claude plugin | 5.1 to 5.6 | Can someone else install it, can a stranger try it without help, and does it work inside a chat? |

Everything is specified and tested before it is built. [specs.md](specs.md) lists all 116 edits with their inputs and refusals. [capabilities.md](capabilities.md) lists what the SDK must do and the awkward cases. A script checks that new cases fail against the code as it was before.

## 14. How we test

| Kind | What it catches |
| --- | --- |
| **Numbers match** | A result that differs from Excel's |
| **Nothing is lost** | A part of the file that changed when nobody edited it |
| **Valid and opens** | A file that Office would have to repair |
| **Looks right** | A page that differs from Office's PDF |
| Excel makes the same edit | Mistakes in inserting, deleting and sorting |
| Random chains of edits, then undo | Damage that only appears after several edits, and changes that cannot be fully reversed |
| Random edits from several browsers | Copies that drift apart |
| Every order of a few live edits, a lost message and a change of server | A mistake that needs unlucky timing |
| Every state the editor can be in | Typing without a lock, or a question with no way out |
| Real keys and clicks in real Chrome, compared with a simple model written by someone else | A wrong picture, text nobody can read, a screen reader that hears something else |
| Every order in which servers, saves and an undo can follow each other | Half an undo, or a change that arrives after it |
| Two edits at once, with the answer decided before the rule was written | The same cost counted twice, or a number in the wrong unit |
| [Counts, frames, memory and idle work](front-end.md#performance-checks-in-every-build) in real Chrome | An editor that slowly gets worse |
| Every released contract, compared and replayed | An update that would break a customer's integration |
| Random use of the real editors | Typed text that gets lost, and screens that differ from the file |
| Broken and hostile files | Crashes, endless loops and oversized files |
| Browser tests | Editing that stops working for people |

**Valid and opens** has three levels, because no single tool is enough:

1. **Our own check** runs on every file that leaves, in production too. It covers the official schema, plus the references between parts that no other tool checks.
2. **Microsoft's Open XML SDK validator** runs every night over small edits in every public file. Files we make must have no errors, and a customer's file no new ones. A fault that moves to another part is new.
3. **Real Excel, PowerPoint and Word** have the final say. Before each release, every file in a fixed collection must open without repair, on Mac and on Windows. The collection includes files saved after each step of a long chain of edits.

**What this cannot promise.** Nobody can test every possible file. A fault that all three levels miss could still reach someone. When that happens, the file joins the collection.

**Nothing else changed** is a check of its own. `packages/checks/run/kept.mjs` makes one small edit of each kind in a file and compares it with the original: untouched parts byte for byte, and in edited parts every element and attribute that this edit may not change. It names the part and the element. What each edit may change is a list, `single-edits.data.ts`.

**Pages are compared with an Office program's pages** by `packages/checks/run/page-scores.mjs`, at 150 dots an inch. LibreOffice draws the other page for now, because there is no Office on the computer that runs the checks. It takes PDFs saved from Office as soon as a person makes them.

**Answers from Excel are counted for each function.** 12 are the minimum, and 60 for dates, bonds, `RATE`, `XIRR` and `XNPV`. The functions below that are on a list, `enough-answers.data.ts`, with how many they have. The number may not fall, and a function that reaches the minimum must leave the list.

Every check is itself tested. We break something on purpose and confirm that the check fails. A check also has to look at everything it should: it compares the files it read with the files that are there. A check also fails if its own tool could not run, because silence is not a pass.

**After the first release,** every bug report goes through the same checks. An agent repeats the fault as a failing case, fixes it, and asks what would have stopped that kind of mistake. [factory.md](factory.md) explains how, what it may do alone, and what still needs you.

## 15. Security

- Files are opened in a separate worker with time and memory limits. Macros never run, and nothing in a file can fetch from the internet.
- The OpenAI key stays on the server. The licensed test models are never sent to OpenAI, committed or published.
- Every request is checked on the server, whatever the browser claims.
- Each change records the person, the app and whether an agent made it.
- Only a person who is signed in to our own app can make a key or connect an app. A customer's own server asks for the key of an agent in the message that it signs. Its users and agents can do neither.
- Only people who are signed in to our own app see the email addresses of others. A customer's users, and agents, get names and IDs. They can still share by typing an address. Until a person has said yes, the answer is the same whether the address exists or not.

**Known limits of the server.**

- **Invitations.** We send no emails from here, so an administrator gets the link of each invitation and passes it on. They could open it themselves and be the person they invited. Company sign-in closes this.
- **Search takes longer when there is more to look through.** It also reads the matching rows of files that the person may not see, and leaves them out. Somebody who measures many searches could learn that a name exists somewhere, but not where.
- **The history of a folder counts files.** The number may include files that the reader may not see. Their names are not shown.
- **Limits on how often something may be asked count fixed minutes.** At the turn of a minute, twice the number can pass within a short time.
- **Original properties of an uploaded file** stay in the full copy, which editors get. The clean copy does not have them, but in a clean deck the path of a linked source stays.
- **Sharing by address tells something in the end.** When a customer's user has said yes, the file is shared, or the answer is that nobody has this address. If it is shared, the person has access, and the sharing is recorded.
- **Reading again does not always replace what was read before.** If an agent has read a small range, the range changes, and the agent then reads the whole sheet, its edit can still be refused as `changed_since`. The refusal says what to do: name in `reliedOn` only the replies that the edit depends on.
- **A restored copy does not tell people what went back.** Whoever restores tells them the time of the backup. Access that was taken away and given back after the backup is taken away again, and the restore says so.

## 16. What I need from you

| When | What |
| --- | --- |
| To start | Your go-ahead, and permission to create a local Git repository and commit as I go |
| To start | Confirmation that the licensed test models may be used to develop a commercial product. The checks rely on them, so finding out later would be costly. Until then, public and invented files carry the tests |
| Step 0 | Where the code should live. A private GitHub repository lets agents turn reports into proposed fixes. A local one works until then |
| Step 0 | Permission to control Excel, and later PowerPoint and Word, on this Mac. Permission to download Microsoft's validator and the .NET container it runs in |
| Step 1 | One model with a sensitivity table, and one with Bloomberg or Capital IQ formulas |
| Step 2 | Some decks, ideally on a company template, including any that broke in other tools |
| Step 3 | Some Word reports |
| Step 4 | A spending limit for the OpenAI key |
| Unit 5.2 | Cloudflare and Supabase accounts, a domain name, an email service, and sign-in apps at Google and Microsoft. [hosting.md](hosting.md#stage-2-our-hosted-service) has the list. Until then everything runs on this Mac |
| Unit 5.3 | Prices and limits, an account with a payment company, terms and a privacy notice |
| Before release | A Windows PC with Office, because its repair checks may differ from the Mac's. A product name and licence terms |

## 17. Choices to confirm

TypeScript is decided (18 December 2026). I have assumed the rest. They are cheap to change now and costly later.

| Choice | Effect |
| --- | --- |
| A draft merges completely or not at all | A model is never half converted. One open conflict holds back the whole draft |
| Viewers and commenters download a clean copy | Comments, notes and data behind charts do not leak through the file. Macros and parts we do not recognise are left out too |
| Moving a file to another workspace needs its owner | It can give many people access at once, so it counts as sharing |
| Undoing an agent's request is all or nothing | If someone has built on it, nothing is undone yet. The person gets one draft for all the files, with what clashes, and it goes in as a whole |
| We never calculate with an old number | If an add-in's price is out of date, we show it with a mark, and results that need it are marked too. Excel would go on calculating with it |
| `RAND` draws new numbers only when someone asks | In Excel it does at every edit. Here that would change numbers that nobody touched |
| Three things need the live connection: holding a cell, seeing where others are, and being told at once | An agent cannot hold a cell. It reads what changed, and its batch is saved in one step or refused |
| Deleting a folder with very many hidden files can take noticeably longer | Someone who may delete it could guess that there was more. Reading never shows it |
| Locks cover a paragraph, shape or cell range | Two people cannot type in the same paragraph at once. This is what you asked for, and it keeps the design simple. A lock starts when editing starts, not when a cell is selected |
| Viewers cannot see history or drafts | A client never sees what was removed before sharing |
| An agent needs approval to share or to delete, and chooses between two numbers only in a merge that a person handed over | Text hidden in a file cannot trick an agent into giving a file away |
| Results are recorded with every change | Old revisions always show the numbers they showed then, and no old engine has to be kept |
| Bug fixes land without you only inside one package, with a failing case that now passes | You approve changes to specs, expected answers, access, lint rules, recorded shapes and released contracts. See [factory.md](factory.md) |
| Folders never change who can open a file | Agents can organise freely, and no move leaks anything. A folder cannot be shared on its own: use a workspace for that |
| Outside integrations keep working for at least 24 months after we replace something, and after that for as long as a paying customer still uses it | Nobody is forced to change their code. We keep small converters |
| Agents write no comments in the code | Reasons go into names, tests and decision records, where something fails if they stop being true |
| Linked numbers are marked out of date, not updated silently | A deck never changes without someone deciding it should |
| A link alone never gives access | Safer for finance. People must be named, or belong to a team or organisation that is |
| No outside guests in the first version | Someone from another organisation can be invited only as a full member. Sharing between organisations comes later, and needs both sides to agree |
| Our hosted server may run anywhere in Asia-Pacific. The database and files stay in Singapore | Cloudflare cannot promise a single country. A customer who needs that can run it themselves |
| When a trial, plan or licence ends, files can still be opened and downloaded | Nobody loses their work. We never use it to press someone to pay |
| Desktop browsers first | Phones can view but not edit |
| The front-end SDK is for React first | Other applications show our page in a frame |
| `TODAY` moves with the first edit of a new day, as its own step in the history | Numbers never move inside someone else's edit, and the screen says for which day they hold |
| An agent's edit relies on everything it read, unless it says otherwise | A stale number is caught without the agent having to think of it. Some edits are refused that would have been fine |
| The front end uses no React effects at all | You asked for this on 18 December 2026. A few things take more thought, and a whole group of mistakes is gone |
| A file opens by itself when an agent changes it, unless the person is busy in another one | The person sees the work without losing their place |
| Right-to-left languages come later | Arabic and Hebrew text is kept but may not display correctly |

## 18. Risks

| Risk | What we do |
| --- | --- |
| New files use Excel habits we have not met | We match your 12 models, but they cover only four companies from one bank, and we learned the rules from the same files. Each new file runs through the comparison, and each new habit becomes a test |
| Functions outside your models are wrong | Excel checks each one. All 235 must match before the first release |
| The test models turn out not to be usable for this | We ask now, not later. A separate set of public and invented files covers the same checks |
| Chained chart edits damage a file | One writer, a check on every save, and 10,000 random chains before charts ship |
| We cannot detect a repair automatically on a Mac | The first thing unit 0.4 tests. If not, a person checks a short list before each release |
| Inserting rows damages a file | One owner for every position in the file, with a test for each |
| Our text layout differs from Office | Compare against Office's PDFs from the first deck. If we score below LibreOffice, use it for PDFs until we pass |
| A canvas editor is hard to make accessible | Build the screen reader copy in unit 1.7, not at the end. A check compares what it says with what is drawn |
| Editors get slower with each feature | Exact counts and times in every build, compared with the main branch. A limit can only be raised by you |
| Two edits are both right, and wrong together | One rule for live editing, drafts and undo, tested on situations from finance. It cannot see everything, and [we say what it misses](#the-one-conflict-rule) |
| A restored backup brings back someone who has left | A second record of the few things that must never come undone, written before the database and applied [before anyone can sign in](hosting.md#stage-2-our-hosted-service) |
| An update breaks a customer's integration | A script compares every release with the last, and old requests are replayed. Wrong answers in the right form are caught only by the tests against Excel |
| The MCP standard changes again | One official library handles it, and we serve several versions at one address |
| The codebase decays as agents add features quickly | Structure, [strict types](codebase.md#strict-types) and our own lint rules stop the known mistakes. Tests against Office catch wrong behaviour. Passed work cannot be lost. See [codebase.md](codebase.md) |
| Scope grows | A feature outside [first-version.md](first-version.md) waits, unless a test file needs it |

**Time.** Writing code is the smaller part. Running the checks and fixing what they find will take most of the time. I can estimate that only after unit 1.3, so I give no number here.
