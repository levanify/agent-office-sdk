# Agent Office SDK

Start here, whether you are a person or an agent.

**Status, 20 December 2026.** The first version is packaged and tested locally. Customer release is on hold. The source is public. There is no hosted service. [status.md](status.md) says what works, how far it is proven and what does not work yet. GPT-6.3 and Gemini 4 Neon reviewed the plan in seven rounds, and GPT-6.3 also reviewed the code. [What they found and what changed](research/reviews.md).

## What it is

An SDK that gives a chat application spreadsheets, slide decks and documents that people and agents edit together. Every file has history, sharing, search, and a trail from each number back to its source. It opens and saves real Office files.

## Read in this order

| Document | Answers |
| --- | --- |
| [status.md](status.md) | What exists, how far is it proven, and what is missing? |
| [guide/run-it.md](guide/run-it.md), [guide/put-it-in-your-app.md](guide/put-it-in-your-app.md), [guide/agents.md](guide/agents.md) | How do I run it, put it into my own app, and connect an agent? |
| [guide/use-a-deck-without-a-server.md](guide/use-a-deck-without-a-server.md) | How does one program change and draw a deck, without a server? |
| [plan.md](plan.md) | What are we building, and why? |
| [first-version.md](first-version.md), [release-1.md](release-1.md) | Which features are in the first version, what is a preview, and what is left out? |
| [implementation-plan.md](implementation-plan.md) | How does each part work? |
| [formula-coverage.md](formula-coverage.md) | Which Excel functions do we calculate, and how do we prove each one? |
| [specs.md](specs.md) | What does each edit take, and when is it refused? How do we get from spec to test to code? |
| [capabilities.md](capabilities.md) | What exactly must it do, and which awkward cases are tested? |
| [build-units.md](build-units.md) | What gets built in which order, and what must pass? |
| [codebase.md](codebase.md) | How is the code organised, and what enforces the rules? |
| [front-end.md](front-end.md) | How do the editors stay correct, and smooth at 60 frames a second? |
| [known-gaps.md](known-gaps.md) | Which ways past our checks did reviewers find, and which test closes each? |
| [remaining-work.md](remaining-work.md) | What is left to do after the second beta? |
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
| [ooxml-quirks.md](research/ooxml-quirks.md) | What Office files leave unsaid, and what we got wrong. Read it before you change how something is drawn |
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
| People, organisations, groups and agents come from Agent Access, from the application that Office is part of, or from one owner key. Office keeps no accounts | 25 December 2026 |
| People try the hosted app first. Then they build on our service, or buy the SDK and run it themselves | 18 December 2026 |
| Everything is organised by organisation, each with its own users. Sharing between organisations is planned for later, has to be intentional on both sides, and is not built now | 18 December 2026 |
| No React effects, strict React rules, 60 frames a second, and checks for correctness and speed in every build | 18 December 2026 |
| Agents write no comments. A file's path says what it is | 18 December 2026 |
| Version 1 is Sheets, Documents and Decks. PDF editing is a preview | 23 December 2026 |
| Boards and tables are projects of their own and not part of this one: [Agent Whiteboard SDK](https://github.com/levanify/agent-whiteboard-sdk) and [Agent Tables SDK](https://github.com/levanify/agent-tables-sdk) | 24 December 2026 |

Choices we assumed and the owner has not confirmed are in [section 17](implementation-plan.md#17-choices-to-confirm).

## How to check it yourself

| Claim | Command |
| --- | --- |
| Types, our own lint rules and the map of the folders hold | `bun run check` |
| Every capability and every known gap has a test | `bun --no-env-file --no-install packages/checks/run/capabilities.mjs` |
| All tests pass | `bun run test`. It needs Docker, and takes about an hour on a calm computer |
| The engine calculates your models as Excel did | `bun --no-env-file --no-install packages/checks/run/models.mjs`. It needs the files in `test-files/` |
| An uploaded file keeps what an edit did not touch | `bun --no-env-file --no-install packages/checks/run/kept.mjs` |
| The editors show what is in the file, also after real keys and clicks | `bun --no-env-file --no-install packages/checks/run/sheet-editor.mjs`, `deck-editor.mjs all <folder>` and `doc-editor.mjs all <folder>` |
| It is fast enough | `bun run speed`, on a computer that does nothing else |
| Many random steps of many people never end in two different files | `bun --no-env-file --no-install packages/checks/run/long.mjs` names the runs |
| A release does not break what customers built | `bun run contract` |
| A customer can install the packages and follow the guide | `bun run customer` |
| A release is ready | `bun run ready customers --run` |

The folder `experiments/` holds small programs from before the building began. They answered questions about the plan, and are kept as evidence.

## Ground rules

- `test-files/`, `reference/` and `.env` are never committed. `reference/` holds the official Office standard, Microsoft's SDK, Apache POI, Univer and BetterOffice, for study only.
- Documents hold counts from the test models, never the companies, text or figures inside them.
- No test model is sent to a model provider.
