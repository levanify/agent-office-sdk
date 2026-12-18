# Mistakes that keep coming back

Studied 18 December 2026. We have no code yet, so we looked at a project that builds the same kind of product in the same language.

## What we looked at

The titles of Univer's last 1,200 changes, from April to December 2026, read from its [public history](https://github.com/dream-num/univer/commits). About 700 are fixes or reverts.

We grouped them by title and checked each group by eye. We did not read the code of each fix. The counts are approximate and probably low, because many titles do not say what went wrong. A fix can be in two groups. This is not a criticism of Univer, which is a large and active project. Any project like ours will meet these.

## The groups, and what stops each one here

| Mistake | About how many | An example from Univer | What stops it here | Level |
| --- | --- | --- | --- | --- |
| Something kept for speed goes stale | 30 | [Old spilled results kept after recalculating](https://github.com/dream-num/univer/pull/8616) | Anything kept is registered in one place, and compared with a fresh calculation after random edits. Structural edits recalculate everything | Test |
| It differs from Excel or Word | 30 | [`TRIM` removed more than spaces](https://github.com/dream-num/univer/pull/8233) | Excel's answer for each function is saved before the function is written | Test |
| Focus or shortcuts go to the wrong place | 30 | [Pressing Delete in a size field deleted the selected drawing](https://github.com/dream-num/univer/pull/8555) | One focus handler owns all shortcuts. Listening to the whole page is an error | Lint |
| A permission check is missing | 18 | [Merge, sort and rename were not checked](https://github.com/dream-num/univer/pull/8351) | One path for every edit. A file can be saved only by code that holds it open with the right role | Types |
| Clean-up is forgotten | 18 | [A progress timer was not cancelled on closing](https://github.com/dream-num/univer/pull/8118) | Timers and listeners come from one helper that stops them | Lint |
| Text, numbers, true or false, and blanks are mixed up | 14 | [Text values were not kept when a style changed](https://github.com/dream-num/univer/pull/7951) | A cell's value says what kind it is, and must be checked before use | Types |
| Undo or replay breaks on older edits | 11 | [History written by older versions needed special handling](https://github.com/dream-num/univer/pull/8402) | Every recorded shape has a version, and a script refuses a silent change. Every edit's undo is tested automatically | Script |
| Links, pictures or formulas stay behind when rows move | 10 | [Pictures did not move with sorted rows](https://github.com/dream-num/univer/pull/8557) | Everything refers to permanent IDs. Each file part must say how it shifts | Types |
| The server and the screen behave differently | 7 | [Dropdown rules differed without a screen](https://github.com/dream-num/univer/pull/8617) | Both run the same engine code, and the editor cannot change a file itself | Layout |

The permission group is the clearest lesson. Over several months, checks were added for merging, sorting, renaming, hiding, resizing, sheet tabs and filling, a few commands at a time. Each command had to remember. When the structure does the remembering, there is nothing to add.

## Mistakes from our own study

We also made some, and the plan now guards against them. Outside reviewers found the last four:

| Mistake | What stops it |
| --- | --- |
| We reported copied results as calculated ones | Every read of a saved answer is recorded. The test also swaps the saved answers for wrong ones |
| A check could pass although its tool had failed | Every check is run once with its tool missing, and must fail |
| We said the schema caught two broken charts. It caught one, and the other was not XML at all | The report separates the two |
| A count was right for one kind of formula and missed another | Counts are made where the thing happens, not by looking at how a formula starts |
| We said the types stopped 38 mistakes. They did, and others got through | Reviewers are asked to break the rules, and each success becomes a permanent example |
| A test took its input from the answer it was checking | Inputs and answers are read by separate code, and a wrong answer is planted to see what moves |
| A saved answer for a whole cell was used for part of its formula | Only one place may read a saved answer, and it always takes the whole cell |
| A measurement reported "out of memory" for every kind of failure | A check says why it failed, and "could not run" is never a result |

## What we cannot prevent this way

Types and lint do not know what a user wants. They will not notice a confusing screen, a slow one, or a rule of Excel's that nobody has met. Those need the comparison with Office, the tests people write from the spec, and someone trying it.
