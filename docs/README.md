# Agent Office SDK: plans and evidence

Start here. This page is for anyone reviewing the plan, whether a person or an agent.

**Status, 18 December 2026.** GPT-6.3 and Gemini 4 Neon reviewed the plan in seven rounds. Both say yes, with named fixes, and all of those are in the plan. [What they found and what changed](research/reviews.md). The owner has said that work may start, and building began on this day. [status.md](status.md) says what exists, what is proven, and what does not work yet. The tests under `experiments/` came before and are kept as evidence.

## What we are building

An SDK that gives a chat application spreadsheets, slide decks and documents that people and agents edit together. Every file has history, sharing, search, and a trail from each number back to its source. It opens and saves real Office files.

## Read in this order

| Document | Answers |
| --- | --- |
| [guide/run-it.md](guide/run-it.md), [guide/put-it-in-your-app.md](guide/put-it-in-your-app.md), [guide/agents.md](guide/agents.md) | How do I run it, put it into my own app, and connect an agent? |
| [plan.md](plan.md) | What are we building, and why? |
| [first-version.md](first-version.md) | Which features are in the first version? |
| [implementation-plan.md](implementation-plan.md) | How does each part work? |
| [formula-coverage.md](formula-coverage.md) | Which Excel functions do we calculate, and how do we prove each one? |
| [specs.md](specs.md) | What does each edit take, and when is it refused? How do we get from spec to test to code? |
| [capabilities.md](capabilities.md) | What exactly must it do, and which awkward cases are tested? |
| [build-units.md](build-units.md) | What gets built in which order, and what must pass? |
| [codebase.md](codebase.md) | How is the code organised, and what enforces the rules? |
| [front-end.md](front-end.md) | How do the editors stay correct, and smooth at 60 frames a second? |
| [known-gaps.md](known-gaps.md) | Which ways past our checks have reviewers found, and which unit closes each? |
| [contracts.md](contracts.md) | How do we update without breaking what customers built? |
| [hosting.md](hosting.md) | How does it run on one computer, as our service, and at a customer? How do people try and buy it? |
| [factory.md](factory.md) | How do agents turn a bug report into a checked fix, and stop the same mistake coming back? |
| [adr/0001](adr/0001-build-our-own-engine.md) | Why build our own engine? |

Research, in [research/](research/):

| Document | Covers |
| --- | --- |
| [calculation-test.md](research/calculation-test.md) | The test of our calculation against Excel |
| [validation-and-rendering.md](research/validation-and-rendering.md) | File checkers, repair problems, LibreOffice |
| [test-files.md](research/test-files.md) | What the test models contain |
| [univer.md](research/univer.md), [ooxml.md](research/ooxml.md) | The reference products and the Office formats |
| [collaboration-and-sites.md](research/collaboration-and-sites.md) | Live editing, merging, sites |
| [search-and-permissions.md](research/search-and-permissions.md) | Search and access control |
| [mcp-and-plugins.md](research/mcp-and-plugins.md) | Working inside Claude and other chat apps |
| [reviews.md](research/reviews.md) | What GPT-6.3 and Gemini found in the plan, and what changed |
| [repeated-mistakes.md](research/repeated-mistakes.md) | Mistakes a similar project keeps fixing, and what stops each one here |
| [typescript.md](research/typescript.md) | Strict types: which options we use, and what no option stops |
| [poteto-lessons.md](research/poteto-lessons.md) | Lauren Tan's advice on making a codebase work for agents, and what we do about each point |
| [traceability-and-market.md](research/traceability-and-market.md) | Tracing numbers, and other products |

The research reports record what we found at the time. Where one disagrees with the plan, the plan is current.

## Decisions made by the owner

| Decision | Date |
| --- | --- |
| Ship it three ways: hosted, as a licensed SDK, and as an API | 18 December 2026 |
| A person decides when two edits disagree on a number. An agent suggests, and can decide if asked | 18 December 2026 |
| Build our own engine, with Univer and BetterOffice as references only | 18 December 2026 |
| Spreadsheets, decks and documents first. Sites later | 18 December 2026 |
| TypeScript, in its latest stable version, with the strictest types | 18 December 2026 |
| Hosted data in Singapore | 18 December 2026 |
| Everything runs on one computer for now. Later the owner opens Cloudflare and Supabase accounts for the hosted service | 18 December 2026 |
| People try the hosted app first. Then they build on our service, or buy the SDK and run it themselves | 18 December 2026 |
| Everything is organised by organisation, each with its own users. Sharing between organisations is planned for later, has to be intentional on both sides, and is not built now | 18 December 2026 |
| No React effects, strict React rules, 60 frames a second, and checks for correctness and speed in every build | 18 December 2026 |
| Agents write no comments. A file's path says what it is | 18 December 2026 |

Choices we assumed and the owner has not confirmed are in [section 17](implementation-plan.md#17-choices-to-confirm).

## Claims worth checking

| Claim | How to check it |
| --- | --- |
| A small calculator worked out 1,045,333 results. 1,044,579 are identical to Excel's, and the other 754 agree to 10 digits. 1,842 more are copied and not counted, and 6,411 of those we count rely on a copied one. This holds for 12 files of four companies, and for the 28 functions they use in cells | Run `node experiments/calculation/run.mjs`. It needs the files in `test-files/` |
| The compiler refuses 109 mistakes, including the ones both reviewers found, and a new artifact type changes no existing file | Run `node experiments/core-types/run.mjs` |
| Insert, delete, undo and redo give back the exact starting state | Run `node --no-warnings experiments/core-types/behave.mjs`. It uses a small sheet in memory, not a real file |
| One rule decides when two edits collide. It judges 51 situations from finance as a person would | Run `node --no-warnings experiments/core-types/conflicts.mjs` |
| A model and its deck are saved together, and no slide ever shows a wrong number or calls an old one current | Run `node experiments/core-types/publish.mjs`. It is a model of the server, with a few numbers |
| With every compiler option on, 24 small programs still give wrong answers. 20 are stopped by lint rules, of which 11 belong to Oxlint and have not run yet | Run `node experiments/typescript/run.mjs` |
| Our twenty lint rules refuse 184 wrong examples and accept 86 right ones, our own small editor, and our example edits | Run `node experiments/agent-rules/run.mjs` |
| A script can tell whether a release would break a customer | Run `node experiments/contracts/run.mjs` |
| The database keeps organisations apart, also for someone who works in two, and folders stay whole with 12 people at once | Run `node experiments/database/run.mjs`. It needs Docker. It tests the tables, not the server in front of them |
| One undo covers several calls in several files, or none of them | Run `node experiments/database/undo.mjs`, which needs Docker and a computer that does nothing else, and `owners.mjs` beside it for several servers |
| Recording one typed number takes 7 KB on average and 297 KB at most, measured on 400 of them in one model | Run `node experiments/calculation/ripple.mjs`. It needs the files in `test-files/` |
| Checking an app takes about 0.1 seconds with 30 finished packages of 100 edits, and 0.2 with 100 | Run `node experiments/core-types/scale.mjs` |
| An editor without effects works in every state of a small version, and shows the right thing in real Chrome | Run `states.mjs` and `correct.mjs` in `experiments/front-end/` |
| It reaches 60 frames a second, and a script notices when it gets slower | Run `frames.mjs` and `performance.mjs` there |
| Univer has all 235 functions | Run `node experiments/calculation/univer-has.mjs`. It needs the files in `reference/` |
| The comparison would notice a mistake | The same command breaks each of the 29 functions on purpose and reports what goes wrong |
| A full recalculation of the largest model takes 0.05 seconds at most in Node, and up to 0.08 when the computer is busy | The same command writes the times to `results.json` |
| Nested `IF`s work to 64 levels, and 12 cases the reviewers raised are right | Run `node experiments/calculation/nested.mjs` |
| The official Office schema misses most chart damage, and rejects charts that Excel saved | Run `python3 -I experiments/chart-rules/check.py`. It needs the files in `test-files/` and `reference/` |
| The order of work has no loops, and all 41 units are described | The table in [build-units.md](build-units.md#order) |

## What is not proven

These are the weakest points of the plan, in order of risk:

1. **Slides.** We have no test decks and no renderer, so we do not know how close to PowerPoint we will get. Unit 2.1 decides.
2. **Inserting rows.** Many parts of an Excel file refer to positions. We have a design and no test yet. Unit 1.4 decides.
3. **Detecting repairs automatically.** We do not know whether a script can do this reliably on a Mac. Unit 0.4 decides.
4. **Recalculating only what changed.** The test recalculates everything. Unit 1.3 decides. Recalculating everything is fast enough to fall back on.
5. **Functions outside the test models.** 207 of the 235 have not been tested, and the other 28 only in the ways your models use them. Unit 1.11 decides, one function at a time.
6. **Excel's habits in other files.** We learned them from models of four companies, all made by one bank. Unit 1.3 tests files that nobody looked at first.
7. **A complete new type.** Adding one without changing others is proven for the types alone. Unit 3.1 proves it with documents.
8. **The software factory.** It is a design. Unit 1.14 tests it with faults planted on purpose.
9. **Contracts in practice.** The script judges descriptions. No real customer's integration has been through an update yet. Unit 4.6 replays one.
10. **Smoothness with real content.** The test editor had plain cells. Styles and charts cost more. Units 1.6 and 1.7 measure them.
11. **Files with add-ins and old results.** We have a rule for what Excel gets to see, and have not tried it in Excel. Unit 1.3 decides.
12. **Oxlint and React Compiler.** Their rules are in the plan and have not run on our code. Unit 0.1 tries them first.
13. **One model of financial meaning.** We say what gives a number its meaning: unit, headings, format, state and source. A file may say it in another way, such as a colour or a note. Units 1.8 and 4.1 test it on real files.

**One question is open for the owner.** The test models are licensed research. Please confirm before the work starts that they may be used to develop a commercial product.

## Ground rules

- `test-files/`, `reference/` and `.env` are never committed. `reference/` holds the official Office standard, Microsoft's SDK, Apache POI, Univer and BetterOffice, for study only.
- Documents hold counts from the test models, never the companies, text or figures inside them.
- No test model is sent to a model provider.
