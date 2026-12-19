# What two outside reviewers found, and what we changed

Two models from other companies reviewed the plan on 18 December 2026. They saw the documents and the experiments, never the test models or any key.

| Reviewer | Read | Verdict |
| --- | --- | --- |
| GPT-6.3, through Codex, first time | An early version | Not ready. 26 findings |
| GPT-6.3, through Codex, second time | The full plan | **No.** "Not ready for product implementation" |
| Gemini 4 Neon, through Antigravity | The same full plan | **Yes, after named fixes,** which it put at one or two days of design work |
| GPT-6.3, third time | The plan with those corrections, and the experiments | **No.** 33 findings, many with code that showed them |
| Gemini 4 Neon, second time | The same | **Yes, after named fixes.** 17 findings |
| GPT-6.3, fourth time | The plan with those corrections | **Yes, after named fixes.** 32 findings. Six to fix before any work starts |
| Gemini 4 Neon, third time | The same | **Yes, after named fixes.** 13 findings. Five to fix before any work starts |
| GPT-6.3, fifth time | The plan with those corrections | **Yes, after named fixes.** Four to settle before any work starts |
| Gemini 4 Neon, fourth time | The same | **Yes, after named fixes.** It judged 12 of its 13 earlier findings fixed |

| GPT-6.3, sixth time | The plan with those corrections | **Yes, after named fixes.** Three points to settle before any work starts. No more experiments needed first |
| Gemini 4 Neon, fifth time | The same | **Yes, after named fixes.** It judged all 13 of its earlier findings fixed. Three to fix before any work starts |

The owner wanted this repeated until both agreed, and then ended it with the seventh round, which comes first below.

While the product was built, GPT-6.3 also read the code, in nine parts by 19 December 2026. It saw the code and never the test models or a key. It named about 330 faults, most with a case that showed them. Each was repaired with a test, or is named as a limit in the plan. The owner then ended these reviews as well.

## The seventh round

Both say yes, after named fixes. GPT-6.3 judged 20 of its 24 earlier findings fixed and four partly. It asked for three changes before work starts. Gemini found nothing critical and asked for two. This was the last round: the owner decided that building starts after it.

| From | What was wrong | What we decided |
| --- | --- | --- |
| GPT-6.3 | **Two copies in a row got around an owner.** An editor copies a deck for herself, owns the copy, and may then pass on its speaker notes | [Protected parts keep the file where they were first written](../implementation-plan.md#copying), and only an owner of that file can release them |
| GPT-6.3 | **The first look is not always the safe one.** A revenue of 200 became 240 and then 200 again, and "Revenue is 240" was saved | [Two looks that disagree are a refusal](../implementation-plan.md#the-one-conflict-rule), unless the tokens settle it |
| GPT-6.3 | **A total could miss a new line.** One person adds APAC, another makes the total end above it | Changing a total collides with joining it. Tried in both orders, in 51 situations |
| Both | **The download rule contradicted itself.** It removed formulas that Excel can calculate, and left old numbers in files nobody had changed | [Three kinds of workbook, each with its rule](../implementation-plan.md#formulas). The bytes as uploaded are a separate button |
| GPT-6.3 | The old server could stay open for a moment during a move. A `create` from before a restore could run twice | The old place closes first. Every `changeId` begins with the generation |
| GPT-6.3 | Seven more ways past the rules, the contract check and the drawing count | K40 to K47 in [known-gaps.md](../known-gaps.md), each with the unit that closes it |
| GPT-6.3 | A pie had no place for the other series. Copying a slide from another deck and showing sparklines were promised and not specified | Written down in [specs.md](../specs.md) and [capabilities.md](../capabilities.md) |
| Gemini | Some units depended on later ones | Three parts moved, and the stages in [capabilities.md](../capabilities.md) say what each unit must reach |

## The sixth round

Both say yes, with conditions. GPT-6.3 judged 8 of its 28 earlier findings fixed and 20 partly. It asked for exactly three changes to the plan before work starts, and gave everything else to a named unit. Gemini found three to fix first, and five smaller ones.

### What had to be settled before any work

| From | What was wrong | What we decided |
| --- | --- | --- |
| GPT-6.3 | **Who may start a session, and whose job is it?** Our own code could still name the wrong organisation when a session starts. An export that an agent had asked for went on after the agent was disconnected | [A session is made from a row that the person has confirmed](../implementation-plan.md#organisations-are-kept-apart-by-the-database). The part of the server that answers people cannot start one. A job belongs to the session that asked |
| GPT-6.3 | **Copying asked the wrong question.** Everybody in the new place could open the source, so a slide went along with speaker notes that some of them may not see there | [May everybody who will see a part here also see that part there?](../implementation-plan.md#copying) It is asked again before a draft is sent, when it is saved, and when more people get access |
| GPT-6.3 | **A later look hid an old one.** "Total is 200" was saved after the total had become 240, because a second read had overtaken the sentence | [Every reply carries `seen`, and an edit sends back the last one its author had](../implementation-plan.md#the-one-conflict-rule). It never changes. If the author forgets one, the first look counts. Tried in every order of events: 482,508 situations |
| GPT-6.3 | **`IFERROR` turned a missing price into 0** in a download, because it swallows the `#N/A` that we write | [A missing result never turns into a number that looks usable](../implementation-plan.md#formulas), also when Excel recalculates. A formula that could swallow an error goes out as a fixed `#N/A` |
| Gemini | A draft could show a number from a restricted file to everyone who reads the deck | A draft is its author's alone until it is sent, and the question about readers comes first |
| Gemini | Somebody could queue work in a colleague's name | The database refuses it |
| Gemini | Our note about an old number could replace a note that an analyst had written | A note that somebody wrote is never touched |

### What the units have to close

GPT-6.3 ran code against our checks and got past them in 33 ways. They are in [known-gaps.md](../known-gaps.md), each with its example and the unit that has to refuse it. Others went straight into the text of their unit:

| What was found | Where it went |
| --- | --- |
| The last entry of the second record can be missing, and nothing shows it. Restoring twice gives the same generation | [Hosting](../hosting.md#stage-2-our-hosted-service), unit 5.2 |
| After a move, the old server still lets people read who were removed on the new one | Unit 5.3. The old one closes |
| Somebody pays in the second before their organisation is deleted | Unit 5.3. It is locked away for 30 days first |
| A hold on a file could be used by another undo | Unit 1.5 |
| `setTable` can turn a formula into text. A missing number could be "confirmed" | [Specs](../specs.md#what-may-be-written-where), units 1.4 and 1.13 |
| Four checks came before the thing that they check | `NOW`, merging over a spilled result, two live locks and a resting live connection have moved to the right unit. Unit 5.1 runs everything once more |
| One of our 24 wrong programs was not wrong for the reason we gave | Replaced |
| Two of our own numbers said more than they showed. 65,536 groups of files were only 80 different ones | 45,307 different ones now. The others are described as what they are |

It also asked us to stop making text rules cleverer, and to ask the compiler, the database or a run instead. That is now [in the rules](../codebase.md#rules-and-what-enforces-them).

## The fifth round

Both say yes, with conditions again. Of its 32 findings from the round before, GPT-6.3 judged 9 fixed, 22 partly fixed, and one rightly left for later. Gemini judged 12 of 13 fixed.

### The four points to settle before any work

GPT-6.3 asked for four decisions, because everything else would be built on them:

| Question | What was wrong | What we decided |
| --- | --- | --- |
| **Who is asking?** | The server named a person and an organisation, and the database checked that they fit. For someone who works for two organisations, the wrong one fits as well | [The server names neither](../implementation-plan.md#organisations-are-kept-apart-by-the-database). It hands over the key of a session. No function takes a person. Tested in Postgres |
| **What was the edit based on, and what is saved together?** | An agent that had seen a new total was still refused because of the old one. A model and its deck could be saved one after the other | [The newest look counts](../implementation-plan.md#the-one-conflict-rule). A [draft of several files](../implementation-plan.md#9-drafts-merging-and-conflicts) is one proposed state and one save. Every order of events was played, 232,778 situations, and ten simpler rules fail |
| **What does an old number become when it leaves?** | A note beside the cell. But a total in Excel does not read notes | [One rule for every way out](../implementation-plan.md#where-a-state-must-not-get-lost). In a file that can calculate it becomes `#N/A`, with the last number in the note |
| **What do the first rules and types promise?** | The contract was as loose for us as for customers. Several rules could be got around | Our own replies must fit [a strict form](../contracts.md#room-to-grow-from-the-first-day). Every example that got around a rule is now one of its tests |

### Other findings

| Finding | By | What we did |
| --- | --- | --- |
| A filled row that goes in between two others did not look at their unit. Neither did a formula, or a label that loses its words | Both | [42 situations](../../experiments/core-types/README.md), up from 27. Seven simpler rules fail |
| Someone could move a file that they cannot see, by undoing a change to it | Both | Refused, as if the file did not exist. It moves back only with the folder it was deleted with |
| An approved deletion did not notice that a file had been edited since. A role that ended while someone waited still counted | Codex | The approval holds the version of everything in it. The role is checked after the wait |
| An undo listed its files before it closed the request, so one could slip in between | Codex | It closes first. 24,200 situations with three files, late calls and messages that come twice |
| A missing result counted as zero, in three ways | Codex | Fixed, with checks by hand |
| An answer that came late could put an old number back on the screen | Codex | Every value names the revision it belongs to, and an older one is ignored |
| The check of the screen did not see a covered decimal point, a dead Backspace key, or a half visible row | Both | It compares the shape of the text, and knows what each key was meant to do. 27 planted mistakes are noticed, up from 17 |
| Several lint rules could be avoided, and some refused right code | Both | 174 wrong and 82 right examples. The rule that guessed tables from the text of a query is gone, and the database is asked instead |
| One role stood for everything that `fetch` can read | Codex | Each part has its own. 107 mistakes are refused by the compiler |
| Merging cells, hiding rows, freezing formulas and removing a link could lose or bless a number without a word | Both | [The specs](../specs.md) ask first |
| Four lines of the plan were proven before what they need was built. Search could show a speaker note to a viewer | Gemini | [Proven in steps](../capabilities.md#lines-that-take-several-units). Each search entry has the least role that may see it |
| The second record for restores stood in the way of every edit, and nobody knew whether it was complete | Both | [Only rare events, written there first](../hosting.md#stage-2-our-hosted-service), numbered, and a new generation after each restore |
| Something we have announced could disappear when a release goes back | Codex | The list of what was announced [is kept in the database](../contracts.md#what-blocks-a-release) |
| A customer could edit in two places while moving. A wrong clock could end a licence | Codex | [Frozen during the final copy](../hosting.md#moving-between-the-ways). [The clock has limits](../hosting.md#stage-3-run-by-the-customer) |
| Some figures said more than was measured, such as "stopped by lint" for rules that have not run | Codex | Corrected, and what has not run is named |

### Where we did not follow them

| Suggestion | Why not |
| --- | --- |
| Catch a list that can change inside a readonly map also when its type has another name (Codex) | The rule reads one file at a time, and would have to follow the name into others. Oxlint's typed rules may be able to. Until then, unit 1.5 opens two files at once and compares |
| Hide every sign that something happened (Codex mentioned it) | The change numbers in a workspace have no gaps that we explain. Someone can guess that something happened, and not what. We say so |

### What we found ourselves

One Escape did two things in our small editor: it ended typing, and it also closed a question that had just appeared and that nobody had read. And the check for deadlines in our database test fails on a busy computer, so it has to run alone.

## The fourth round

Both now say yes, with conditions. Of the 33 findings of its third review, GPT-6.3 judged 13 fixed, 19 partly fixed and one not fixed. Both again wrote programs that got around our tests, and again most of them worked. We then went further than the findings, because the same kind of hole had now come back three times in some places. Each test has mistakes planted in it, and has to notice every one.

### What was wrong in the foundations

| Finding | By | What we did |
| --- | --- | --- |
| The database kept organisations apart, and believed our own server about which one it was | Codex | The database now looks up whether the person belongs there. [16 planted mistakes](../../experiments/database/README.md) in the tables are noticed |
| Deleting a folder could delete a hidden file two levels down, or reveal it | Both | Hidden files move to the nearest folder that stays. The person approves an exact list, and if it has changed, nothing is deleted. [Folders](../implementation-plan.md#folders) |
| A request had no beginning and no end. A late edit could join it after it was undone. Undoing in several files went past the servers that had them open | Both | [A request](../implementation-plan.md#a-request) is now a record of its own, and undoing closes it. [Undoing](../implementation-plan.md#undoing-a-whole-request) asks each server to wait first. We tried every order of events in a model with three servers |
| Two people each add the same cost, in two steps, and nobody is asked. And in other places everyone would be asked all the time | Both | A new rule, with the right answers for [27 situations](../../experiments/core-types/README.md) written down first. The old rule got 6 of them wrong |
| The types still let an undo carry the wrong thing, and a checked chart be changed | Both | Closed. 95 mistakes are refused, up from 81 |
| A list inside something frozen could still show one customer's number to another, and passed every lint rule | Codex | Only a short list of our own functions may make something at the top of a file. [The rules](../../experiments/agent-rules/README.md) now have 137 wrong examples and 69 right ones |
| The editor went on showing a number that the server had refused | Both | Confirmed values and typed ones are kept apart. [Every state](../front-end.md#how-we-know-it-is-correct) of a small editor is tried, 1.3 million of them |
| An invisible page passed our check of the screen, and so did an editor that dropped every letter | Both | The check now looks at the pixels, presses real keys in real Chrome, and compares with a simple model. It notices 17 planted mistakes |
| The script that compares contracts still called two breaking changes safe | Both | It first checks that it knows every word of the description. All 62 planned changes are judged right, and none of 8,000 random ones is wrongly called safe |

### What was missing or too weak

| Finding | By | What we did |
| --- | --- | --- |
| Two more wrong answers in our calculator: a number typed far outside a table, and arrays of different sizes | Codex | Fixed. Every model now runs with such a number in it |
| An add-in's old price could be used in a calculation without a word | Codex | We show an old number, and never calculate with it |
| Content copied from one file to another could be read with the wrong person's rights | Codex | Copying takes the ID, and opens the source for the person who gets the copy |
| A download link, the next page of a reply or an old request kept yesterday's rights | Codex | [Everything that is handed over later is judged again then](../implementation-plan.md#what-a-download-contains) |
| A restored backup would let people back in who had left | Codex | [A second record](../hosting.md#stage-2-our-hosted-service) of what must never come undone, applied before the doors open |
| "The administrator cannot open the restricted files" cannot be kept on a server that the administrator runs | Both | The promise is gone. [What we can promise](../hosting.md#moving-between-the-ways) is written there instead |
| A licence could end while the server runs, and two payment messages could cross | Codex | Checked at every save, and one job at a time for each customer |
| Going back to the last version could take a new edit away from a customer who already uses it | Both | [Two releases](../factory.md#releases-that-take-themselves-back) for anything new, and the first one does not mention it |
| Nine lines had to be proven in a unit before what they need was built | Both | [Proven in steps](../capabilities.md#lines-that-take-several-units), and each [release](../build-units.md#what-is-complete-at-each-release) has its own list |
| A case for an edit that does not exist yet could not even start | Codex | Cases name the edit as text. Adding a case is kept apart from changing a rule |
| The specs were vague about spilled results, sensitivity tables, chart conversions and log scales | Codex | [One table](../specs.md#what-may-be-written-where) for all edits that write into cells, and eight edits corrected |
| Opening a hidden file had to take exactly as long as a missing one, also when deleting. That cannot pass | Both | Only for reading, with a limit of 1 millisecond that the test has to show |
| A rule against waiting in a row, and one exception for comments, did more harm than good | Both | Both are gone. The text that customers see comes from a file of its own |
| The plan still allowed us to adapt Univer's functions, and was vague about Singapore | Codex | Both engines are references only. [A table](../hosting.md#stage-2-our-hosted-service) says what is in Singapore and what is not |
| Several numbers claimed more than we had measured | Codex | Corrected. The size test now fails if its own code does not compile, and the calculator really runs with 1 MB |

### Where we did not follow them

| Suggestion | Why not |
| --- | --- |
| Open the live lock to agents as well, or drop it (Codex offered both) | A tool call cannot hold anything. The exception is written down instead, with exactly three things in it |
| Moving hidden files later, in the background (Gemini's option) | Then there is a moment in which a file is in a folder that is gone. It moves in the same step, and we accept that a thousand of them can be felt |
| Let the owners of restricted files move them by themselves (Gemini's option) | Files would be left behind without anyone noticing. Owners are told, and can choose to leave one behind |

### What we found ourselves

Making the tests stricter showed faults that nobody had reported. In our own small editor, a question that appeared while someone clicked could not be answered with the keyboard, and "Type it again" could be pressed while another person had the cell. Reading a page aloud to a screen reader was prepared all at once, which cost one frame. And our [24 programs](typescript.md) showed that no compiler option notices a price of zero that is taken for a missing one.

## The third round

Both reviewers ran our experiments and then wrote code that got around them. Nearly every example worked. None of it needs another technology or another decision by the owner, but it changed the foundations in nine places.

### What was wrong in the foundations

| Finding | By | What we did |
| --- | --- | --- |
| A folder tree stored as a file of its own named hidden files, lost new files, and could not be undone in two cases | Both | Folders are now ordinary tables, with one function for every change. [Tested in Postgres](../../experiments/database/README.md) with 12 people at once |
| A viewer's connection could be sent an editor's content. Ten more examples got around the types | Both | Nobody holds a connection now. The store sends to whoever opened the file. All examples are among [81 refused mistakes](../../experiments/core-types/README.md) |
| A list at the top of a file could show one customer's price to another | Codex | Refused by a lint rule. Each open file has its own calculation. [Unit 1.5](../build-units.md#15-server-history-snapshots) edits two files with the same addresses at once |
| A viewer who copied a deck became its owner, with everything in it | Both | [A copy holds only what its maker may see](../implementation-plan.md#copying) |
| Updating a link could publish a new number that nobody had approved | Codex | An update that shows people something new needs a person, like the first link did |
| Undoing a request in several files could stop halfway | Both | One database transaction for all of them, or none. [Tried with 3,179 such undos](../../experiments/database/README.md) |
| Two people who add the same row at once count it twice. A number typed in millions lands in a column that is now in thousands | Both | The total and the unit count as touched, [also in live editing](../implementation-plan.md#the-one-conflict-rule) |
| Going back to an old version could make new history unreadable | Codex | [A new shape takes two releases](../factory.md#releases-that-take-themselves-back) |
| The script that compares contracts called breaking changes safe | Both | Rewritten, and [tested against an independent library](../../experiments/contracts/README.md). The contract now holds the edits and replies in full |

### What was missing or too weak

| Finding | By | What we did |
| --- | --- | --- |
| An agent did not have to say what it had read | Codex | Leaving it out now means everything it read for this request |
| Edits that exist only for undo could be requested. Deleting a row that does not exist removed the last one | Codex | Undo has its own kind of edit. Such rows are refused |
| A checked chart could be changed afterwards. Scatter and pie charts did not fit the model | Both | It keeps its own copy. Each kind has its own shape |
| A red mark on one point stayed in place when the data was sorted | Codex | The mark belongs to the row |
| A file saved without calculating looks fresh | Codex | A fifth state, "may be old" |
| `TODAY` would stay on yesterday, or move inside someone's edit | Gemini | [A step of its own](../implementation-plan.md#what-gets-recorded) before the first edit of a new day |
| `INDIRECT` would not notice a renamed sheet | Gemini | Any change to the shape of a workbook recalculates all of it |
| History did not record what a formula had chosen to read | Codex | Recorded, and so is the order after a sort |
| A recorded change is larger than 75 KB | Codex | Right. Measured in full, it is 7 KB on average and 297 KB at most |
| A repeated request could act twice after 30 days, or repeat an answer to someone who has lost access | Codex | What it did is kept for good. The reply is made again with today's access |
| A backup of the database does not hold the stored files | Codex | [Both are backed up and restored together](../hosting.md#stage-2-our-hosted-service) |
| Cloudflare's way to reach a container, and to release to a few customers, differs from our plan | Codex | A small routing file, and two named servers |
| Download links cannot be withdrawn. Supabase's mail reaches only our own team | Codex | Downloads go through our server. An email service is on the list |
| A licence that ends could lock a customer out. A moved archive could open restricted files | Codex | Reading never ends on a customer's own server. Restricted files stay locked in the archive |
| Two requests at once could pass a limit. Payment messages can come in the wrong order | Codex | Counted in the same transaction. We ask for the plan as it is now |
| A file could be broken in the middle of a chain of edits and right at the end | Codex | Every step is saved, opened and checked |
| Renaming a sheet could break a pivot table | Gemini | Refused, and so is typing inside one |
| An undone deletion left names, charts and rules broken. A protected sheet blocked it | Gemini | The undo holds all of them. References follow on protected sheets |
| An upload from Excel could lose a link, or a change to a pivot table | Gemini | Matched by order and content together. What has no match is shown |
| `INDEX` with row 0 gave a wrong answer | Codex | Fixed, with a test |
| Many lint rules could be avoided, and refused right code | Both | [Twenty rules, 103 wrong examples and 52 right ones](../../experiments/agent-rules/README.md). Every folder in the plan has a place |
| The factory learned from a mistake only after merging the fix. A test could fail for the wrong reason | Codex | Learning comes first. A protected runner tells a real failure from a crash |
| Four units needed something built later. Nobody built the command that drives the app | Both | [Order corrected](../build-units.md#order), each tool has a unit, and [seven lines are proven in steps](../capabilities.md#lines-that-take-several-units) |
| Finance edits were missing or wrong in the specs | Both | 116 edits now. New: paste special with arithmetic, limits on input, notes, fixed and moving references, and more for charts and pages |
| 12 cases are too few for bond and date functions. Decks from one template prove little | Gemini | At least 60 cases there, and 60 public decks |
| Nothing tested MCP Apps as a standard | Codex | Its own tests are part of [unit 5.5](../build-units.md#55-viewer-inside-a-chat-your-review) |
| The size test used types written by hand | Codex | It builds real packages now. That showed that our types could not be published, which is fixed |
| Some numbers in the documents did not match the results | Both | Corrected, and "Univer has all 235" has [a script](../../experiments/calculation/README.md) |

### Where we did not follow them

| Suggestion | Why not |
| --- | --- |
| Give up "all or nothing" for an undo in several files (Gemini) | It works in one transaction, and half an undo leaves a deck and its model in disagreement |
| Remove the weekly look for decay, and the removal of unused rules (Gemini) | The owner wants code that gets better with age. They start after the first release |
| Make the limit on file length advice (both, earlier) | Agents maintain this code, and advice is what they skip. Tables of data are exempt |
| Keep folders as an artifact type (Codex called it a good simplification) | Gemini's examples, and Codex's own, showed more harm than good |
| A fingerprint that cannot be invented (Gemini) | An invented one does no harm. The server works it out again and refuses what does not match |

## The second round: where both agreed

The third round replaced some of these answers. Neither reviewer saw the other's findings on this version. Gemini had seen our summary of the first Codex review.

| Finding | What we did |
| --- | --- |
| Our types could be bypassed. Both wrote code that followed every rule and still broke it, for example saving with a viewer's access | Every example compiled, so the holes were real. We replaced the design, and all of them are now refused, among 81 mistakes. [Core types](../../experiments/core-types/README.md) |
| Inserting a row touched nothing, so clashes were missed | It touches the gap it goes into, and the cells its formulas name. [Section 2](../implementation-plan.md#2-the-core) |
| An agent could act on a total that had since changed | Each read carries a fingerprint, checked inside the save. Section 2 |
| An undo could carry the wrong information | Checked by the compiler, and run for real in a second test |
| A new row's formulas could not refer to that row | New things get a name that the same batch can use. [Section 10](../implementation-plan.md#10-one-list-of-actions-mcp-server-and-api) |
| Asking Excel to recalculate on opening destroys add-in results | Never asked when a file has add-ins. Old numbers get a visible note. [Section 4](../implementation-plan.md#4-spreadsheet-engine) |
| Invitations by email could reach the wrong person | They work once, for 7 days, and then belong to one sign-in. [Section 12](../implementation-plan.md#12-organisations-sign-in-sharing-and-search) |
| A viewer's copy still held deleted text and other workbooks' data | Built from a list of what may be in it. Section 12 |
| A merge could be wrong without an error, such as the same row added twice | A person sees these cases, and every total's change. [Section 9](../implementation-plan.md#9-drafts-merging-and-conflicts) |
| Actions were missing: undo, uploads, recovery, deciding | Added. Agents get twelve tools. Section 10 |
| One `edit` tool describing every edit is too long | Measured at about 13,000 tokens. Agents look edits up when needed |
| Search could still show replaced text | Keywords change in the same step as the save. Section 12 |
| Some units needed things built later | [The order](../build-units.md#order) is corrected, and a script checks it |
| The specs got some Office rules wrong and missed common finance edits | Corrected. [The list](../specs.md) grew from 91 to 116 edits over two rounds |
| Keeping every old engine version is too much | Dropped. Every change now records the numbers it moved, which is cheap enough: 7 KB on average |
| Repeating tests 1,000 times, and checking the order of commits, prove little | Dropped |
| The estimate of 30,000 lines had no basis | Removed |

## The second round: what only one of them found

| Finding | By | What we did |
| --- | --- | --- |
| Deleting needed only the editor role, and an approval could be used for another file | Codex | Owner only. An approval covers one exact request |
| Moving or copying a file got around approval for sharing | Codex | Anything that widens access counts as sharing |
| Viewers' browsers were sent hidden notes and comments | Codex | Cut down on the server. The type that should have enforced it had a hole, found in the third round |
| `=2*PRICE(A1)` applied the `2*` twice in our calculator | Codex | Fixed. The whole cell keeps Excel's result. No result in your models was affected |
| `SUMIFS`, `OFFSET` and `INDEX` gave wrong answers in cases your models do not contain | Codex | Fixed, with tests |
| Our test took the date for `TODAY` from the answers it was checking | Codex | It now comes from the day the file was saved. All results still match |
| Our chart check could pass when its tool gave no clear answer | Codex | Every chart needs a verdict. 23 public files that could not be opened are now reported |
| A returning upload was compared with the revision, not with the copy we gave out | Codex | Every download is recorded |
| Traces claimed to know who typed a number that came in an uploaded file | Codex | They say "from the file", and name it |
| A deleted end of a range broke later inserts and undo | Gemini | The range moves to a row that is left |
| Removing an entry from a shared list changes sheets nobody touched | Gemini | Those lists only grow while a file is edited |
| Locks vanish when a file changes servers | Gemini | Browsers ask for them again, and keep the typed text |
| Dates need a time zone | Gemini | Each spreadsheet has one. Using the wrong one changed 18 results in our test |
| The first unit could never pass, because nothing in the specs exists yet | Gemini | Each line is planned or done |
| "Univer has all 235 functions" was not checked | Gemini | Checked against its code. It does |
| The calculator counted copied results as matches, and used far more memory than a browser allows | Gemini | Copied results are counted apart. It needs only 1 MB for nested calls, less than we thought. We have since run all the models with that limit |

## The second round: where we did not follow them

| Suggestion | Why not |
| --- | --- |
| Drop the separate types for user text and amounts (Gemini) | They are what lets the compiler tell content from a position. Without them, `C14` could be recorded as text |
| Split `draw` now (Gemini) | It has separate folders already. We split it when a type needs one part without the others |
| Check search results again at the moment of a search (Gemini's option) | Changing the keywords with the save leaves nothing to check |

## From the first review

Of its 26 findings, the second review judged 12 fixed, 11 partly fixed and 3 still open: emailed invitations, the calculator's accounting, and the build order. Those three are covered above. The ones that shaped the plan most:

| Finding | What we did |
| --- | --- |
| A half-merged model can mix dollars with thousands of dollars | A draft merges whole or not at all |
| Two correct drafts can combine into an error | The merged file is built on the side, recalculated and checked first |
| A server that froze could save over the new owner | Each change of owner gets a higher number, checked in every save |
| Error bars could point at the wrong data | Such an edit updates them or is refused |
| A picture score can hide a wrong number | Numbers and labels must be right, not similar |
| The 200 other functions could be skipped | Nothing ships before they pass, and only the owner can drop one |

## What still worries us

Both reviewers say the plan cannot settle these on paper: how close slides get to PowerPoint, inserting rows in real files, and finding repairs by script on a Mac. They are in [what is not proven](../status.md#what-is-not-proven).
