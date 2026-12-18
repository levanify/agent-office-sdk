# What we took from poteto

Written 18 December 2026. Lauren Tan, known as poteto, leads a team whose agents merge about 11,000 changes a month. This page lists her advice on making a codebase work for agents, what we do about each point, and where we differ.

## Where it comes from

| Source | How we read it |
| --- | --- |
| Her talk ["All Code Is Slop (Except Mine)"](https://www.youtube.com/watch?v=O_zcc6Xl12g), 14 November 2026, with [slides](https://ai.engineer/talks/O_zcc6Xl12g-all-code-is-slop-except-mine) | The whole transcript. Times below point into it |
| Her skills, [pstack](https://github.com/cursor/plugins/tree/main/pstack) | The ones about code, tests, types, comments and correcting agents |
| Her [example of a verification skill](https://github.com/poteto/verification-skill-example) | In full |
| A workshop of hers, from [a write-up with its transcript](https://skills.tenten.co/en/docs/skills-atlas-lauren-tan-agent-trust) | The write-up, not the recording. Marked "workshop" below |
| Her posts on X | Only through [a site that copies them](https://poteto.fyi/en/prompts), because X refuses to be read by a script. Not checked at the source, and marked "post" below |

The figures are her own. Nobody outside her team has confirmed them.

## The main idea

Effort goes [where a mistake is cheapest to stop](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=127s): first the design of the codebase, then automatic checks, then running the product, then a little written advice, and people reading code last. Our [five levels](../codebase.md#who-we-design-for) follow the same order.

## Lessons about the code

| Lesson | What we do |
| --- | --- |
| [The code is the agent's memory](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=177s). One workaround becomes the pattern | Old places are repaired when a rule is added. No second way of doing a thing is left standing |
| [If an API needs care to use well, agents will use it badly](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=324s). Her example is React effects | `no-effects` allows them nowhere. [A small editor](../front-end.md#no-effects) showed that we can do without |
| [Folders carry meaning](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=388s), such as where code runs. Imports across are refused, types too | [The path says what a file is](../codebase.md#the-path-says-what-a-file-is), and `import-map` covers types |
| A file name can carry a rule, such as `.hot.ts` for code that may not create objects | The same ending, checked by `hot-code` |
| [Ban 99% of comments](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=498s). Her team went from 65,824 to 1,227 | [No comments](../codebase.md#no-comments), tests included |
| [Stop agents from leaving notes](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=415s) that nobody asked for | `known-place` refuses them |
| [A quick fix spreads](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=447s). One zero-delay timer became 183 in five weeks | `use-lifetime` refuses them |
| Keep about 80% of the work on a feature in one folder. New work adds files, and does not add branches to shared ones (workshop) | One file for each edit, function and action |
| Every lasting value has one obvious writer (workshop) | `one-door` |
| No huge files. Her product began with eight files of more than 10,000 lines (a summary of an interview) | `file-size`, 400 lines |
| Let types rule out wrong states, read outside data once at the edge, no casts (skill) | [Strict types](../codebase.md#strict-types), and `no-type-escape` |
| One way for each task. Move every caller and delete the old way at once, unless outsiders depend on it (skill) | The same. [Contracts](../contracts.md) are the part that outsiders depend on |
| Watch for the third copy of a helper ([her gardening bot](https://poteto.fyi/en/prompts), post) | A script finds functions that do the same thing under other names |

## Lessons about checks

| Lesson | What we do |
| --- | --- |
| [Every correction becomes a check, or the problem is designed away](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=568s). Her team went from 7 rules to 167 in four months | [How a mistake becomes impossible](../factory.md#how-a-mistake-becomes-impossible) |
| Prefer design over types, types over lint, lint over tests, and tests over text (skill) | The five levels |
| The message names the fix, because agents follow it literally (skill) | A rule without a message and two examples does not load |
| Prove a new check on a real past mistake (skill) | The same |
| Stop new cases first, then clean up the old ones (skill) | The same order |
| Give every exception a reason, an end date and a person's approval (skill) | The build fails after the date |
| Keep a list of which check enforces which rule, and drop rules that no longer help (skill) | The tables in [codebase.md](../codebase.md), and a review each quarter |
| Fail the build when the first download passes its limit. In her game, that is about 124 KB (post) | A limit for each editor |
| [What nobody measures gets worse](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=875s). Opening the app became 39% faster, while resizing took more than twice as long and the startup code grew from 2.0 to 7.7 MB | [Limits](../codebase.md#what-nobody-measures-gets-worse) on speed, size and memory |

## Lessons about proof

| Lesson | What we do |
| --- | --- |
| [Verification is the most important step](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=578s) | Expected answers come from Office, never from an agent |
| [Let agents use the real app](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=636s) through one command, with a map of every feature and what proves it | [Seeing it work](../codebase.md#seeing-it-work) |
| Judge a test by two imagined edits: one that breaks the behaviour must fail it, and one that only tidies the code must not (skill) | Damage done on purpose, and `honest-tests` |
| Do not replace your own code with a fake (skill) | `honest-tests` |
| Check the kind of error, not its wording (skill) | `honest-tests` |
| Use the app at random to find what nobody thought of, with [Bombadil](https://github.com/antithesishq/bombadil). It has [already caught a few faults](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=695s) for her team | Every night, on the real editors |
| [Prove the costly parts with mathematics](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=656s), using TLA+ or Lean. She calls it no silver bullet | We differ. See below |
| The judge is never the author (skill) | Another agent, in a fresh session, reads each fix |

## Lessons about how to work

| Lesson | What we do |
| --- | --- |
| [Automate last](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=937s). Automating a bad loop makes bad code faster | The factory starts at unit 1.14, after the checks exist |
| Small changes that each do one thing (skill) | One unit, one branch |
| A repeated review comment means that a check is missing (workshop) | Twice is enough: the second one must become impossible |
| Agents [turn one remark into a permanent rule](https://www.youtube.com/watch?v=O_zcc6Xl12g&t=416s) | Once is not a rule, unless the result was serious |
| Read a sample of merged changes, and fix the environment, not the one agent (post) | Ten a week, picked at random |
| Cut the written advice. Delete what repeats the code, turn the rest into checks, and test what is left by removing it (skill) | A sentence in `AGENTS.md` goes when a check takes it over. We do not test what is left by removing it. With so few tasks the result would be chance, as a reviewer pointed out |

## Where we differ, and why

| Her advice | Ours | Why |
| --- | --- | --- |
| An exception sits on the line it excuses | All exceptions are in one file | Her own first lesson: agents copy what they see. A silenced line is an example to follow |
| A formal model of the risky parts | We try every order of events against the real code | Our engine gives the same result each time, so the real code can be tested that way. A separate model can be right while the code is wrong. We come back to this if unit 1.8 finds faults that this missed |
| 1% of comments stay | One kind stays: a sentence on each thing we publish | It is shown to customers, so it is part of the product |
| Mostly one product, updated for everyone at once | Contracts that stay for 24 months | Our customers build on us, and choose when to update |

## What this does not prove

Her product is a chat application, and ours calculates money. Her checks keep the code in good shape. They cannot tell whether a formula gives the right number, and neither can ours. [We measured that](../codebase.md#what-lint-can-and-cannot-do). Only the comparison with real Office can.
