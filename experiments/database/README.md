# Are organisations kept apart, and do folders and undo stay whole?

A small test in a real Postgres, run on 18 December 2026. It is evidence for the plan, not product code.

```bash
node experiments/database/run.mjs
```

```bash
node experiments/database/undo.mjs
```

```bash
node experiments/database/owners.mjs
```

The first two need Docker, and a Postgres image that is already on this Mac. Each starts its own empty database in a container of its own and removes it at the end. The third needs nothing.

**Organisations**

| Question | Result |
| --- | --- |
| Can a query that forgets to say which organisation see anything? | No. It sees nothing |
| Can our own server name the wrong person or organisation by mistake? | No. It names neither. It hands over the key of a session, and the database looks up whose it is |
| What about someone who works for two organisations? | They have a session for each, and each shows one |
| What opens nothing? | A key that has run out, one that was ended, one of somebody who has left, and a proof that was kept from an earlier transaction |
| Can it claim to have been let in? | No. Writing the setting by hand opens nothing, because it lacks a proof that only the database can make |
| What happens to background work when its author leaves? | Keeping files right goes on, and belongs to nobody. An export that they asked for is dropped |
| Can one row refer to a row of another organisation? | No. The database refuses it |
| What can be asked before an organisation is known? | Who signed in, which organisations are theirs, and which job is next. The account that answers cannot read a file |
| Does a script notice a mistake in the tables? | Yes, 28 planted ones: a table, rule, view, function, right or account that lets something through, and a function that is told who is asking |
| Can we know which tables a query uses? | Yes. The database says how it would carry the query out, which names them. Tried on 12 forms of a query |
| Does sharing between organisations fit later? | Yes, as two new tables. No existing one changes |

**Folders**

| Question | Result |
| --- | --- |
| Do folders stay whole when several people change them at once? | Yes. No folder is ever inside itself, and an undo that no longer fits is refused |
| Does deleting a folder reveal or delete a file that the person cannot see? | No, at any depth. It moves to the nearest folder that stays, and the reply does not mention it |
| Is anything deleted that the person did not approve? | No. If anything in it was added, moved, renamed or edited since, nothing is deleted |
| Can someone undo a change to a file that they cannot see? | No, and the reply is the same as for a file that does not exist. A hidden file moves back only with the folder it was deleted with |
| What if someone loses their role while they wait in the queue? | They are refused when their turn comes |

**Undoing a whole request**

| Question | Result |
| --- | --- |
| Can one undo cover several calls and several files, or none? | Yes. 12 people made 38,440 changes in 8 seconds, while others undid 5,446 requests. Another 5,136 did not fit any more and were left for review. Nothing was half undone or undone twice, and nothing arrived after its undo |
| Can a file that joins late be missed? | No. The request is closed first, and only then are its files listed. The save compares the files that are held with the files of the request |
| Are the simple ways good enough? | No. One file after another leaves things half undone. The first change first leaves a cell in the middle |
| Does it hold with servers that keep files in memory? | Yes, in every order of events: three files on their own servers, a late call, a server that stops, and messages that come twice. 24,200 situations and 72,301 steps. Six simpler designs fail, and the script shows how |

| File | What it holds |
| --- | --- |
| `schema.sql` | The tables, the door, and the rules for folders |
| `run.mjs` | Organisations, folders and speed |
| `undo.mjs` | Undoing a request, with a real database |
| `owners.mjs` | The same with several servers, as a list of every order of events |
| `output*.txt` | The last run of each |

**Earlier versions were wrong in several ways,** and reviewers found all of these:

- They trusted the server to name the right organisation. The next one checked that the person belonged there, which says nothing about someone who belongs to both.
- They could delete a hidden file two folders down.
- A person could move a hidden file by undoing somebody else's change.
- A late call could add to a request that had just been undone. After that was repaired, a third file could still slip in between the list and the save.

**Run `undo.mjs` alone.** It needs more than a certain number of changes in a few seconds, and fails on a busy computer.

**What came later is not in here.** A session starts from a row that the person has confirmed, a job belongs to the session that asked for it, and a hold belongs to one undo. The [plan](../../docs/implementation-plan.md#organisations-are-kept-apart-by-the-database) has these three, and unit 1.5 builds and tests them. Here, `start` still takes an organisation, and an undo of two files where one is hidden still moves the other. That is K33 in [known-gaps.md](../../docs/known-gaps.md).

**What this does not show.** It runs on one computer, and the edits are single numbers. `owners.mjs` is a model of the servers and not the servers themselves. Unit 1.5 repeats its orders of events with the real ones.
