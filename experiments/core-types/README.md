# Do the core types stop mistakes?

A small test, run on 18 December 2026 with Zod, and again on 1 January 2027 with Effect Schema. The same 109 mistakes are refused by both. It is evidence for the plan, not product code. Nothing here opens an Office file.

```bash
node experiments/core-types/run.mjs
```

```bash
node --no-warnings experiments/core-types/behave.mjs
```

```bash
node experiments/core-types/scale.mjs
```

```bash
node experiments/core-types/tool-size.mjs
```

```bash
node --no-warnings experiments/core-types/conflicts.mjs
```

```bash
node experiments/core-types/publish.mjs
```

Once: `npm ci` in `experiments/`, which brings TypeScript 7.1.2 and Effect 4.2.3. Each takes under 30 seconds, and the size test a minute or two. Add `--explain` to the first to see the compiler's messages.

| Question | Result |
| --- | --- |
| How many of 109 deliberate mistakes does the compiler refuse? | All 109 |
| Does each one compile after the smallest correction? | Yes, so each is refused for the right reason |
| Do insert, delete, undo and redo give back the exact starting state? | Yes, on a small sheet in memory, after being saved as text and read back. 4,533 random edits, and 2,447 undos of any earlier change |
| What happens with a row that does not exist, or that is named twice? | It is refused, and nothing changes |
| Can a request use an edit that exists only for undo? | No. It has no name that a request could use |
| How many existing files change when a new artifact type is added? | None. `src/whiteboard.ts` is the only new file |
| Can two artifact types share an edit safely? | Yes. The text edit works for anything with text boxes, and is refused elsewhere |
| Do two edits collide when they should, and only then? | In 51 situations from finance, all as a person would judge. Eight simpler rules each get between one and ten of them wrong. Two of those were in earlier plans |
| Can a model and its deck be saved together, with somebody else at work? | Yes. In 482,508 situations, also with an edit that arrives long after it was written, no slide shows a wrong number, calls an old one current, or is saved with something nobody approved. Eleven simpler rules fail |
| In which order do several files go in? | Sources first. In 45,307 different groups of files the order is right, and each of the 40,055 circles is named. Every way to link four files is among them |
| How long does one package with 100 edits take to check? | 0.8 seconds, and 74 MB of memory |
| And an app that uses 30 finished packages with 100 edits each? | 0.7 seconds, and 116 MB |
| And 30 packages with 100 edits each, all in one go? | About 8 seconds, and 441 MB. Separate packages avoid that. These times were taken while the computer was busy with other work, so they are upper limits |
| How long would the `edit` tool be if it described all 116 edits? | About 15,000 tokens, from the average of four. Too long, so agents look edits up |

`src/core.ts` is the design. `mistakes.mjs` lists the mistakes, each next to its corrected version. The ones that outside reviewers found are marked.

**This is the third design.** The first refused all 38 mistakes we had thought of. Then two reviewers wrote code that followed every rule and still saved a file with a viewer's access, undid an edit with the wrong information, and recorded a position. We ran their examples against the old types, and they compiled. What changed:

| Before | Now |
| --- | --- |
| A proof of access, handed to whoever needs it | A file already opened with one role. There is nothing to pass to the wrong place |
| The store accepted prepared edits | It accepts only the request, and runs the checks itself |
| An undo named an edit and carried anything | It must fit the file and carry exactly what that edit needs |
| Some values could be changed after reading | Everything read is readonly, all the way down |
| An edit could say it touched nothing | The list cannot be empty |
| A chart's series were numbered by the caller | The chart numbers them |

Then they broke the second one, with ten new examples. All of them compiled, and all are refused now:

| Before | Now |
| --- | --- |
| A viewer's connection could be passed on as one for anybody | Nobody holds a connection. The store sends to whoever opened the file |
| Content could be changed after it was cut down for a viewer | Reading gives a copy |
| A file to write in could stand in for one to read, and be turned back | They are two separate things |
| Anyone could mark a position as a lasting ID | The mark is private to one file |
| A checked chart kept the caller's lists | It makes its own copy |
| Edits for undo stood among the public ones | They are a separate kind, and the type must list them |
| Deleting a row that does not exist removed the last one | Refused before anything changes |

**It could not have been published.** When we built real packages from it, the compiler refused: a private mark showed through in the public types. The size test had missed that, because its types were written by hand. The marks now have public names, and the test builds real packages. If one of them does not compile, the test fails.

**A third round found more.** An edit taken from a list forgot what it records, so an undo could carry the wrong thing. A checked chart could still be changed through another name. A lasting ID could be made from any text. All of these are among the 107 now. `conflicts.mjs` is new as well: it is the one rule that decides when two edits collide, with situations written down before the rule was.

**A fourth round** found that one call could need several roles. `fetch` reads many kinds of things, and one role stood for all of them. Now each part has its own role, and its own answer. `publish.mjs` is new. It plays every order of events around a model and the deck that quotes it.

**Folders used to be here,** as an artifact type of their own. That was a mistake, and they are now [tables in the database](../database/README.md).

## Limits

**What this does not show.**

- Types can be switched off with `any`, `as` or `!`. The lint rules that forbid those are tested in [agent-rules](../agent-rules/README.md).
- TypeScript lets a readonly object be passed to code that changes it. A shared test that freezes what readers return has to cover that.
- TypeScript cannot say that a function changes something if the function also returns a value. A shared test covers that, as it does the line above.
- The code for the size test is generated and simpler than real edits.
- `publish.mjs` is a model of the server with a few numbers and two people. Units 2.5 and 4.1 repeat it with the real code.
- The whiteboard proves that the types fit together. It has no editor and no file format.
- The mark of what someone read is ordinary text, so it can be invented. That does no harm: the server looks up what the mark stands for, and refuses an edit that relies on something else.
- The 51 situations are the ones that we and the reviewers could think of. [What the rule cannot see](../../docs/implementation-plan.md#the-one-conflict-rule) is written in the plan.
