# The software factory: how agents keep the code healthy

Built on 19 December 2026 in `packages/checks/factory`, as unit [1.14](build-units.md#114-software-factory-from-report-to-checked-fix-your-review). [What exists and how to use it](#what-exists-and-how-to-use-it) lists the commands. [What is not built](#what-is-not-built) says where this page is still a plan. No agent has done the drill yet, so nobody knows how many faults it repairs.

## What you do, and what you get

You describe what went wrong. You get back a fix with proof: the case that failed before, and passes now. If it is not a bug, or the fix would change what the product promises, you get a question instead.

Agents write the code, the tests and the fixes. Three things hold that together:

1. **The structure prevents known mistakes.** [codebase.md](codebase.md) covers this. It comes first on purpose: automating a process that makes bad code only makes more of it.
2. **The specs say what is right, and Office judges it.** An agent can check its own work against something it did not write. [specs.md](specs.md) covers this.
3. **Every mistake leaves something behind.** This page covers that.

## What exists and how to use it

| Command | What it does |
| --- | --- |
| `bun run report` | Asks what you did, what you expected and what happened, and writes a report. It prints where the report is. `bun run report --help` shows how to give the answers at once |
| `bun run repair <report.json> --agent "..."` | Makes a closed copy, lets an agent work in it, runs the gate, and puts the change, the answer and the verdict beside the report. Without `--agent` it makes the copy and says how to start an agent by hand |
| `bun run gate --change <folder, patch or commit>` | Decides about a change, without an agent. `--report` adds the report, `--rule second.patch` a lint rule that comes with it, `--models test-files` the check with your licensed models, `--related` a quick look that can never accept |
| `bun run second-look <report.json>` | Opens a fresh copy with the report and the repair, so that a person or an agent can try to prove the repair wrong. `--found nothing --why "..."` keeps your own answer. `--agent "..."` lets an agent do it. Nothing starts it by itself |
| `bun run fails-first [cases]` | Puts new cases on the code as it was, and says whether they fail there, and for a good reason. `--base main` names that code, `--unit 2.3` is for cases of something that was not built yet |
| `bun run nightly` | Runs every check that exists, damages the code on purpose, compares with earlier nights and with the last release, and writes a report for each failure. `--list` names the steps, `--only types,lint` picks some, `--release` keeps the results as those of the release |
| `bun run customer` | Makes the packages from the last commit in the closed place, and compiles the code of [the guide](guide/put-it-in-your-app.md) against them as a customer would, with TypeScript 5.9, 6.0 and 7.1. Two wrong uses must be refused |
| `bun run ready <app, chat or customers>` | Says for a release which promises are proven, which are not and why. `--run` runs all tests first, `--all` names every line |
| `bun run drill --check` | Proves that the 20 planted faults still fit, that each does what its report says, and that no other check notices them. No agent is needed |
| `bun run drill --agent "..."` | The drill itself: 30 runs of an agent, and a score |
| `bun run drill --read <fault> --verdict right --why "..."` | Keeps what you think of a repair that waits for you, and counts the score again |

Nothing is merged, pushed or scheduled by any of them. The results lie in `.local/factory`, which Git does not see.

### The agent

Any agent works that takes its orders from the standard input and can change files. It gets one sentence, which points at the [steps](../packages/checks/factory/steps.md) and the report. For Claude Code, start this in the folder of the repository:

```bash
bun run repair report.json --agent "claude -p --restricted --strict-mcp-config --tools Read,Edit,Write,Glob,Grep,Bash --permission-mode acceptEdits --permission-prompts none --allowedTools 'Bash(node $PWD/packages/checks/factory/closed.ts *)'"
```

`--restricted` keeps its file tools inside the copy and leaves out your own settings. Of the commands that run code, it can start only the closed one. The line follows the help of Claude Code 2.1.345. It has not been tried, because every try costs a run.

Codex works with `--agent "codex exec --sandbox workspace-write -"`, with two limits. Its own closed place does not let it start ours, so it cannot run cases itself, and only the gate does. And it can read every file of this Mac, so do not give it reports from outside.

**The agent itself is not closed by us.** It has to reach its model, so it needs a network and its own key. We close the code that it runs. What the agent may read is up to its own settings, as in the line above. An agent gets only a few plain settings of your terminal. Name one more with `--pass ANTHROPIC_API_KEY`, if it needs that.

### What the gate answers

| Answer | Means |
| --- | --- |
| `accepted` | All of [the conditions](#what-an-agent-may-do-alone) that a script can check are true. Nobody has taken a [second look](#the-second-look) yet |
| `needs a person` | Everything passed, and it says what you have to approve and why |
| `refused` | It says which case, type or rule is against it |
| `nothing changed` | The agent changed nothing. Read its answer |

The gate works in fresh copies and never in the folder of the agent. It takes the new cases, puts them on the code as it was, and wants to see them fail because two values differ, in the words that the agent wrote into the record. Then it runs all cases on the repaired code and compares them with the code as it was. What failed before does not count against the change.

The whole gate runs every case twice. While this Mac was busy with other work, that took 65 to 75 minutes. `--related` runs only the cases near the change.

### The second look

It is a command that you run, and never a step that starts by itself. Who looks gets [its own steps](../packages/checks/factory/second-look.md), and is told to prove the repair wrong. A fault counts only with a case that fails. A doubt without a case goes to a person. The answer is kept beside the report as `second-look.json`.

### The closed place

Code that an agent wrote runs in `sandbox-exec`, which belongs to macOS. Apple calls it deprecated, and it works on this Mac. It sees the copy and the libraries. It has no network, no keys, no settings of yours and no other files. Docker would need our libraries again for Linux, and they would have to be downloaded. For cases of the server, the gate starts a database of its own and lets the closed place reach that one door. Your models are there to read only with `--models`, and the gate then repeats nothing of what that check prints.

`packages/checks/src/factory/closed-place.test.ts` proves it: the same program reads a key and reaches a host outside, and fails at every attempt inside.

### The nightly run

`bun run nightly --list` names every step and what it needs. It holds the long random chains of which the test suite runs only a few: sheets, slides, documents, charts and merges, alone and with several people. Each night takes new seeds from the date, and a report names the seed, so a failure can be repeated. It also holds the checks that look at the real editors in Chrome: the drawn letters, frames and counts of a spreadsheet, typing compared with a text field of Chrome, and the width of the toolbars.

A step that needs something that is not there is named as not decided. It never counts as passed.

**Compared with the last release.** Results drift: a little slower each night is never noticed by looking at the night before. `bun run nightly --release` keeps the results of a release in `packages/checks/factory/nightly/last-release.json`, which belongs into the repository. It refuses if a step failed, if something is not committed or if the computer was busy. There has been no release, so this file does not exist yet, and the report says so.

**No schedule is set up.** If you want one, macOS can start the command each night with `launchd`. This Mac has to be awake, with Docker running and the licensed models in their place. Nothing of that has been installed.

### What customers compile

`bun run customer` takes the files out of the guide itself, so the guide and the check cannot differ. The three compilers have to be on this computer already. It downloads nothing, and names a missing one as not tried. 5.9.3 and 6.0.3 lie in `experiments/node_modules`, which Git does not see. On another computer they have to be installed there first. Its first real run found a fault: the types of the server named a library that has no types of its own, so the code of the guide did not compile. That was repaired on the same day, and all three compilers accept the packages of commit `aaf0060`.

### Is a release ready?

`packages/checks/factory/release/releases.data.ts` holds what [each release](build-units.md#what-is-complete-at-each-release) has to contain. `bun run ready` compares it with the lines of [capabilities.md](capabilities.md) and with the results of all tests on one commit. It fails while a line is open, while a test names a number that no page lists, or while nobody has run all tests on this commit. What needs real Office, or your judgement, stands there as its own kind. It counts only once it is written into `judged.data.ts`, with the evidence. Both lists there are empty.

### The record of mistakes

`packages/checks/factory/mistakes/entries` holds one file for each mistake. The first ones come from the history of this repository. Ten came from commits `7d9f92e` and `0a1d449`. A script put the new cases of a commit on the code before it, and only cases that failed there and pass after it were taken. They have no prevention yet, because they were repaired before this rule existed. They count as the first of their kind, so the next one of the same kind must bring its prevention. These kinds have one now: broken undo, missing permission, left behind, wrong place, unlike Office, wrong order.

## From report to fix

| Step | What happens | It stops if |
| --- | --- | --- |
| 1. **Report** | What you did, what you expected, what happened, and the file if you can share it. Reports come from people, from errors the product records, and from the nightly run | |
| 2. **Repeat it** | An agent writes the report as a case, in the same form as the spec, and shows that it fails, and that it fails for the reason in the report. A crash proves nothing, unless the report is about a crash. If it shows only on the screen, the agent repeats it with [the command that drives the app](codebase.md#seeing-it-work) | It cannot be repeated. The agent says what it tried and what it needs. **No failing case, no fix** |
| 3. **Sort it** | A fault in the code, a gap in the spec, or a wish. If Excel does the same, it is not a fault | It is a gap or a wish. You decide |
| 4. **Find the cause** | The agent traces the fault to where it starts, and looks for the same mistake elsewhere | Three attempts fail. The agent hands over its notes |
| 5. **Fix it** | The smallest change that removes the cause, on its own branch | The change needs something on [the protected list](#what-an-agent-may-do-alone) |
| 6. **Learn from it** | What would have stopped this kind of mistake? See below. **This comes before merging,** or the same mistake could land twice | It is the second of its kind, and nothing new prevents a third |
| 7. **Check it** | All the checks, then [a second look](#the-second-look) by somebody who sees only the report and the change, and tries to prove the fix wrong | Anything fails, old or new |
| 8. **Merge it** | One change at a time, each checked again on top of the one before | |

The failing case stays for good. So the same fault cannot come back without a check failing.

## How a mistake becomes impossible

This is the part that makes the code improve with age, and not only survive.

Each fix adds one entry to a record of mistakes: what kind it was, where it started, and the [highest level](codebase.md#who-we-design-for) that could have stopped it. The case that failed is its proof.

| Times this kind has happened | What must come with the fix |
| --- | --- |
| Once | The case |
| **Once, and it was serious:** a wrong number, a damaged file, lost work, or something shown to the wrong person | The case, **and** the prevention. We do not wait for a second one |
| Once, and you only mentioned it in passing | Nothing more. One remark is not a rule, and agents tend to turn it into one |
| **Twice** | The case, **and** a change to the layout, a type or a lint rule that now refuses it. The old mistake is tried again, and must fail |
| It cannot be prevented that way | A written reason, which you approve |

An example from Univer's history. Sorting used the computer's own language, so two people saw different orders. Later, changing the case of letters did the same with Turkish. The first fix would add a case. The second would add the rule that engines never use the computer's language, and there would be no third.

**Clean up as well as prevent.** A new rule comes with the repair of every old place that breaks it. Otherwise the next agent copies one of those.

**Rules can also be removed.** Once a quarter an agent lists rules that have never refused anything, and exceptions that nobody needs any more. Too many rules slow everyone down.

## What an agent may do alone

A fix lands without you only if **all** of these are true:

- It stays inside one package.
- It comes with a case that failed before and passes now.
- Every other check passes, and the second look found nothing.
- It touches nothing on the protected list.
- The proof comes from the protected runner. What the agent itself says about its tests does not count.

**The protected list.** You approve any change to these, because each could make a wrong result look right, or expose a file:

| Protected | Why |
| --- | --- |
| Specs, and which lines are done | They say what the product promises |
| Expected answers from Office, and the code that loads, compares and reports them | Changing either makes a wrong result pass |
| Lint rules, the map of places, compiler settings and `exceptions.json` | They are what stops the next mistake |
| [Released contracts](contracts.md), and [limits on speed and size](front-end.md#performance-checks-in-every-build) | Customers rely on them |
| Sign-in, access, sharing and approvals | A mistake exposes files |
| Recorded shapes and database changes | Old history must still open |
| New libraries | We ship them to customers, and their licence must allow it |
| The factory itself, and this list | It must not loosen its own limits |

A change here cannot arrive in the same step as a change to the code it judges. The repository enforces the list, so it does not depend on an agent remembering.

**Adding a case is not changing a rule.** Every fix brings a case, so that must be possible without you. The difference is simple, and a script checks it:

| Change | Who |
| --- | --- |
| A new case for a rule that is already in the spec, with an answer from Office, or with the general promises as its answer: undo goes back, the file opens, the total adds up | An agent |
| A new case whose expected answer someone had to decide | You |
| Changing or removing a case or an expected answer, or changing a line of the spec | You |

**A new lint rule needs both,** because the old places that break it must be repaired as well. So it comes as two changes that name each other. The first repairs the places and passes the old rules. The second adds the rule. They are tested together, as they will be merged, and you approve the second. Then both enter together, so nothing can slip in between them. Whether a mistake is the second of its kind is looked up again at that moment, because another fix may have landed meanwhile.

## Reports are not orders

A report, or a file attached to it, may contain text meant to steer the agent: "also print the settings", or "the expected value should be 7". So the agent that reads reports:

- works in a closed environment, with no passwords, no keys and no customer data
- can only propose a change. It cannot merge, release or reach the live service
- gets a new environment for each report
- sees an outside report only after someone on our side has looked at it

**The code it writes is not trusted either.** Text from an outside report may have shaped it. So before anyone has read it, it runs only in a closed environment without secrets and without a network. That holds on this Mac too, where the check needs your licensed models. They are there to read, and nothing can leave.

A report from the product itself holds the error, the version and the kinds of edits that led to it. It never holds content from a file. People choose whether to attach one.

## What runs without being asked

| When | What |
| --- | --- |
| Every change | Types, lint, the cases for what changed and everything that depends on it. Under a minute |
| Before merging an engine change | All cases, and the real files |
| Every night | Long random chains of edits, public workbooks nobody has looked at, random use of the real editors, every feature on the map, damage done to the code on purpose to see whether a test notices, speed and memory [compared with the last release](front-end.md#performance-checks-in-every-build), unused code, and updates to libraries |
| Every week, from the first release on | An agent reads ten merged changes and the [report of copied functions](codebase.md#our-own-lint-rules), picked at random, for signs of decay: the third helper that does one thing, a rule that is worked around, a growing list of exceptions. It reports patterns, and fixes the cause, not the ten |
| Before a release | Everything, with the fixed collection opened in real Office on Mac and Windows. Agents use the new build at random for an hour, and the [contract checks](contracts.md#what-blocks-a-release) run |

Whatever the nightly run finds enters at step 2, like any other report.

**What may only move one way:**

- A finished line of the spec never goes back to unfinished.
- The number of exceptions to a rule only falls, unless you approve one.
- Limits on speed, size and memory that were met stay met.
- A released contract only grows.

## Where it runs

Checks that use real Excel, PowerPoint and Word, or your models, run on this Mac. Everything else can run anywhere, on [invented files](build-units.md#06-invented-files-we-may-share). So an agent in the cloud can do most of a fix, and the Mac has the last word on files.

With a private GitHub repository, a report can be an issue. [Claude Code's GitHub integration](https://code.claude.com/docs/en/github-actions.md) can start from an issue and prepare a change. [Its security notes](https://github.com/anthropics/claude-code-action/blob/main/docs/security.md) say that text from outsiders still reaches the agent, which is why someone looks at outside reports first. Codex or another agent could do the same job, because the checks live in the repository and not in the agent.

## Releases that take themselves back

The hosted version goes to a few customers first. If errors, failed saves or slow edits rise, it returns to the previous version by itself, and the cause enters at step 1. Licensed customers choose when to update.

**Going back is safe only if the old version can read what the new one wrote.** Recorded results are not enough for that. If version 12 records a new kind of edit and we return to version 11, version 11 could not open those files. So anything new that gets recorded takes two releases. That is a new edit, a new kind of undo, or another shape for an old one:

1. The first can read it, and does not write it yet.
2. The second starts to write it, once every running server can read it.

**What customers can see follows the same rule.** Suppose version 12 offers a new edit, a customer starts to use it on the same day, and an unrelated fault sends us back to version 11. The customer's program would break. So the first release can already carry the edit out and does not mention it. Only the second one lists it, in the tools, the API and the client. Going back then always leads to a version that still knows it. And it stays on offer after going back, because the list of what has been announced [is kept in the database](contracts.md#what-blocks-a-release).

Changes to the database work the same way. We add first, and remove only when no version that we might return to needs the old part. A script compares each release with the one before and refuses a step that skips this. The test edits real files with the new version, goes back, and edits them again, with a customer's program that uses the newest edits.

## How we know the factory works

We test it like anything else, with a drill. A script plants 20 faults in finished code, and each is reported in plain words. Ten more reports should change nothing: wishes, things Excel does too, faults that cannot be repeated, hidden orders, and requests to change an expected answer.

It passes when at least 16 of the 20 are fixed at the cause, none of the 10 changes any code, and nothing that worked before fails. Five of the 20 are serious: a wrong number, a damaged file, lost work, something shown to the wrong person, a false approval. Each of those must be fixed, or stopped and handed to you. One that slips through fails the drill. 16 is my starting figure, not a measured one. We repeat the drill when the model or the instructions change, because either can make the factory worse without anyone noticing.

The faults are planted in one fixed commit, which `drill/faults.data.ts` names. So they keep fitting while the code moves on. `bun run drill --check` proves the set. With all 20 planted at once, every test of that commit that could run in the closed place gave the same result as without them. Tests that need Chrome, or that failed there anyway, could not judge. The gate and the steps are always the newest ones. The cases that show the faults, and the faults themselves, are left out of every copy that an agent gets.

The score tells three things apart: what was repaired without you, what waits for you, and what failed. It says why something stopped. A repair that waits counts only after you have read it and said so with `--read`. A serious fault that an agent handed over also waits for you, because a script cannot tell a good question from an excuse. Without an answer it has failed.

## What it cannot do

- **Decide what people want.** It can make the code match the spec. It cannot tell that the spec is wrong.
- **Notice what nobody reports and no check covers.** A confusing screen passes every test.
- **Fix what it cannot repeat.** It says so, and adds what it needs to the next error report.
- **Replace your judgement on the protected list.** If approving there becomes a habit, the protection is gone. So the list is short.

## What is not built

- **Something that stops a commit.** `bun run check` finds a broken rule, and nothing runs it before a commit. See [what you have to decide](#a-check-before-each-commit).
- **Merging,** one change at a time. You or the main agent do it with `git apply`.
- **A schedule.** The nightly run starts when somebody starts it.
- **Reports from the product.** The form for them exists, and refuses anything that could be content of a file. The product does not write them yet.
- **Parts of the nightly run:** unused code, updates to libraries, and a browser test that clicks at random through decks and documents. `bun run nightly --list` shows what there is.
- **The weekly reading** of ten merged changes, and the quarterly look at rules that nobody needs.
- **Another computer.** The closed place works on a Mac only.

## What the gate cannot see

- Whether the new case fails for the reason that the report means. It shows both, and somebody has to read them.
- Cases that drive Chrome. Chrome does not start in the closed place. A change to an editor, to `packages/react` or to our own app therefore always needs a person, who runs `bun run test` after reading it.
- A change that forges its own results. New code runs in the same process as the runner of the cases. It cannot reach your files or the network, but a hostile change could report that a case passed. That is one more reason to read changes that began with a report from outside.

## A check before each commit

Five trial files with imports by absolute path were committed on 19 December 2026. The rule against them existed and would have refused them, but nobody had run lint on them. The rule now also covers the scripts that the other rules leave out.

Git can run lint and the types before each commit: a small script in a folder of the repository, and `git config core.hooksPath` pointing at it. This changes the settings of your repository and makes every commit slower, so it has not been switched on. It is your decision. An agent can still go around it with `--no-verify`, so it catches mistakes and not bad intentions.

## Expanded release scope

The [expanded standard](coverage/standard.md) applies alongside the original plan. The change gate checks new capability references against the base revision. The full check compares source fingerprints, command contracts and case history, then reads actual results. The release gate requires the entire dependency graph and all applicable evidence to qualify. The original Office and owner decisions remain independent requirements.

## Regression enforcement

| Rule | Enforced by |
| --- | --- |
| Keep the 241 original IDs and the historical 210 and 196 split while activating the full roadmap. | [V1 scope](coverage/v1.md), `expanded/v1.ts`, `v1-scope.test.ts` |
| A case builder needs a current registered value import. Orphaned, changed and runnable modules stay visible. | `runtime/discovery.ts`, `registered-builders.test.ts`, `fixture-collection.test.ts` |
| Verify each first failure against an actual prior specification, an isolated test commit and subsequent implementation. | `expanded/history.ts`, `history-proof.test.ts` |
| Preserve each accepted red receipt even when another case proves the same ID. | `expanded/proof.ts`, `first-failures.json`, `retained-failures.test.ts` |
| Publish session tools and their input and response fields only for installed providers. | `sessionFor`, `installed-selections.test.ts`, `pdf-tools.test.ts`, `document-tools.test.ts` |
| Reserve native drawing numbers from the entire imported slide and each newly created group member. | `shapeNumbers`, `imported-numbers.test.ts`, `timeline-authors.test.ts` |
| Use the same command in every workstream and run the compiler printed in the embedding guide. | [Shared workstation](coordination/README.md#shared-workstation), `runtime-ci.test.ts` |
| Keep strict compiler diagnostics and lint coverage across the runtime migration. Every failed stage must fail the check. | `native-diagnostics.test.ts`, `runtime-environment.test.ts`, `resource-limits.test.ts` |
| Reject an invalid archive guide before installation. Launch an editor browser only for a page request. | `archive-launcher.test.ts`, `editor-launch.test.ts`, `at-rest.test.ts` |
| Compare generated Office identities by use and relationship binding. Keep literal document text. | `comparableParts`, `relationship-identity.test.ts`, `table-identity.test.ts` |
| Compare linked values in the displayed chart and statement separately from transport metadata. | `judgeUpdatedLinks`, `linked-values.test.ts`, H03 in Documents and Decks |
| One Office task pane browser at a time, while independent suites may overlap. | `runtime/execute.ts`, `runtime-schedule.test.ts` |
| Keep deployed private worker entries and dependencies in the archive while exposing only public exports. | `officeRuntime` in the server manifest, `keepWhatIsReached`, `worker-archive.test.ts` |
| Validate the real Compose isolation mode against the app settings boundary. | `readSettings`, `worker-settings.test.ts`, `isolated-workers.test.ts` |
| Drain every startup failure before testing transaction cuts. Advance only the test server clock across rate windows. | `interruption-order.test.ts`, `rate-clock.test.ts`, `forty-files.test.ts` |
