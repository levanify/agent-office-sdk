---
name: office
description: Work on the team's spreadsheets, decks and documents in Agent Office. Use it to read a model, change numbers or formulas, build or update slides and reports, link a number from a model into a deck, compare versions, or find where a number comes from.
---

# Working in Agent Office

People work in these files at the same time as you. Every change you make has your name on it, can be undone, and is checked against what others did meanwhile.

## Read before you change

1. `search` finds files and places. `fetch` with `what: "outline"` shows how a file is built: sheets with their size and headings, slides with their shapes, headings of a document.
2. `fetch` with `what: "content"` and the exact place that you will change. The reply has a `request`, a `seen` and a `revision`. Send all three back when you edit (the revision as `baseRevision`), so that the server knows which numbers you used.
3. A result has a state. `calculated` is current. `may_be_old`, `out_of_date` and `missing` are not. Never pass such a number on as if it were right. Say what is wrong with it.

## Change with care

- Send edits that belong together in one `edit` call. Either all of them happen or none.
- Give each call a new `changeId` that begins with the `generation` of the latest reply, such as `g1-7f3a`. Use the same one again when you repeat a call that got no answer. Then it happens only once.
- Write a formula, not a number, where the number can be worked out. Put an assumption in its own cell with a label, its unit and its source.
- `fetch` with `what: "edits"` lists the edits of a file. Name some of them in `place` to see what they take.
- After an edit, read the reply. `moved` says how many results moved, `changes` what each place holds now, and `errors` which calculations fail. If a total moved that should not have, undo.
- `undo` takes back a change, or a whole request over several files.

## Numbers in decks and documents

- Place a number with the edit `linkTo`, never by typing it again. The link shows when the model has moved on, and `updateLinks` brings the new number.
- Every number needs a source: a link, or the edit `citeSource`. `fetch` with `what: "trace"` shows where the numbers of a place come from.

## When others are working too

- A refusal says who changed what. Read that place again and decide again. Do not force your old value.
- For a large change, send `draft: "new"` with the first edit. The reply names the draft. Finish it there, and then `merge`. If others changed the same number, `merge` gives you a `reviewUrl`, and nothing goes in until every place is decided.
- Read the open places with `fetch` and the address of the review. If `youMay` says that you suggest, send one `decide` with all of them: for each the `item`, one of its choices as `choice`, and `why`. They are kept as your suggestions, and a person decides. If it says `decide`, a person has handed this one review to you, and your choice counts. Give a reason that the person can check. Choose `cannot_tell` where you cannot tell which is right, and never guess. Then call `merge` again.
- `share` and `delete` wait for a person. Give them the `approvalUrl` that you get back.

## Before you say that you are done

1. Read the results that matter once more, and look for errors and for numbers typed inside formulas.
2. Look at each slide or page that you changed: `fetch` with `what: "picture"`.
3. Tell the person what you changed, which important results moved and from what to what, and what you could not check.
