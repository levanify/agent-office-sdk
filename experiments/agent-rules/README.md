# Do our own lint rules work, and are they worth having?

A small test, run on 18 December 2026, and again on 1 January 2027, when the examples with schemas moved from Zod to Effect. Every number is the same. It is evidence for the plan, not product code.

```bash
node experiments/agent-rules/run.mjs
```

Give it a folder to count how often other people's code breaks each rule:

```bash
node experiments/agent-rules/run.mjs reference/betteroffice
```

List the functions that someone wrote twice:

```bash
node experiments/agent-rules/twins.mjs reference/betteroffice --list
```

Once: `npm ci` in `experiments/`, which brings TypeScript 7.1.2. Each takes a few seconds.

## Do they work?

Twenty rules. Each has examples that it must refuse and examples that it must accept: 184 wrong, 86 right, all as expected. The example edits in `core-types` must pass as well. If a rule is broken on purpose, the run fails. `rules.mjs` holds every rule with its message and its examples side by side.

**Many of the examples came from reviewers** who wrote code to get around the rules: a list that looks like a constant, the clock under another name, an effect imported with a new name, a test that only says `expect(1)`, a list that can change inside one that cannot. They also found right code that was refused, such as Excel's own function `INDEX` in a file called `index.ts`. All of them are examples now.

**They also have to accept real code.** The [small editor](../front-end/README.md) was not written to please the rules. Fifteen of them read its five files and object to nothing. Each file is then spoiled once, so that silence cannot pass for a result.

**Two rules are gone.** Ours for a forgotten case could not see types, and refused right code. Oxlint has one that can. Ours against waiting in a row refused right code as well: some things must happen one after the other. The front end now counts requests that wait for another.

**Guessing tables from the text of a query is gone as well.** Reviewers got around it twice. Now a rule only says where a query may stand: in the lists of a table's own file, or of a change that needs several. Which tables it uses is [asked from the database](../database/README.md).

**One is new.** `sound-types` refuses types that compile and promise too much. It came out of [24 programs that pass every compiler option](../typescript/README.md) and still go wrong.

**`places.mjs` is the map.** It lists 41 kinds of place, such as `sheet/src/edits/rows/`, with what each holds, where it runs and what it may use. The rules read it, so a path decides which rules apply. A file that fits no place is refused. The list of packages is at the top, and everything else follows from it. The run also reads `docs/build-units.md` and fails if a folder named there has no place.

**Finding comments** is harder than it looks, because text such as `"https://..."` contains `//`. We compared ours with TypeScript's own reading of two large projects:

| | Files | Comments | Files where the two disagree |
| --- | --- | --- | --- |
| BetterOffice | 3,426 | 15,459 | 0 |
| Univer | 7,181 | 26,784 | 0 |

**Copied functions.** `twins.mjs` compares what functions do and ignores what their variables are called. It finds a copy with other names, and leaves alone one that compares the other way or calls something else. In BetterOffice it finds 244 functions that were written more than once, such as one that splits messages, in four packages. In Univer it finds 55. It is a report and not a rule, because two functions can look alike and mean different things.

## Are they worth having?

We replayed the history of Univer, a similar product, through five of the rules. The others are about our own layout, comments, tests and React, so they cannot apply. `history.mjs` does this, and needs a copy of Univer's public Git history.

| | Changes | A rule objected to a line that the change removed |
| --- | --- | --- |
| Fixes | 715 | 146 (20%) |
| Ordinary changes, for comparison | 457 | 129 (28%) |

**So the rules do not find most bugs.** They object to ordinary changes at least as often as to fixes. A count of hits alone would have looked like a success, which is why we measured the second row.

Reading the fixes by eye, three had a cause that a rule names exactly:

| Fix | Cause | Rule |
| --- | --- | --- |
| [#8227](https://github.com/dream-num/univer/pull/8227) | Sorting depended on the computer's language | `repeatable-engine` |
| [#8322](https://github.com/dream-num/univer/pull/8322) | Turkish letters changed case differently | `repeatable-engine` |
| [#6896](https://github.com/dream-num/univer/pull/6896) | Listeners were never closed | `use-lifetime` |

Univer already runs a linter, so mistakes that lint can catch rarely reach its history. The real number may be higher in a project without one.

**What we conclude.** Lint keeps the code in a shape that agents can read and change safely. It is cheap, at under a second for each package. It does not show that the code is right. Types, and tests against real Office, have to do that.

## What this does not show

- The map describes folders that do not exist yet. Units may show that a place is missing, and you approve each new one.
- `twins.mjs` finds functions that do the same steps in the same order. It misses two that reach the same result in different ways.
- A rule can refuse the usual ways to share something between two open files. It cannot prove that nothing is shared. Unit 1.5 tests that with two files open at once.
- The rules run in our own small script, on TypeScript's own reading of the code. Unit 0.1 writes them again for oxlint, which reads code in another way, and runs the same examples.
- A rule reads text, not meaning. Someone who wants to get around one can still find a way. Types, tests and a second agent are there for that.
- The hits in other projects are places we would write differently. They are not bugs.
