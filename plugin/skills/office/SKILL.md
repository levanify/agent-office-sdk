---
name: office
description: Work on the team's spreadsheets, decks and documents in Agent Office. Use it to read a model, change numbers or formulas, build or update slides and reports, link a number from a model into a deck, compare versions, or find where a number comes from.
---

# Working in Agent Office

People work in these files at the same time as you. Every change you make has your name on it, can be undone, and is checked against what others did meanwhile.

## Read before you change

1. `search` finds files and places. `fetch` with `what: "outline"` shows how a file is built: sheets with their size and headings, slides with their shapes, headings of a document.
2. `fetch` the exact range, slide or section that you will change. The reply has a `seen` mark. Give it back in `based` when you edit, so that the server knows which numbers you used.
3. A result has a state. `calculated` is current. `may_be_old`, `out_of_date` and `missing` are not. Never pass such a number on as if it were right. Say what is wrong with it.

## Change with care

- Send edits that belong together in one `edit` call. Either all of them happen or none.
- Give each call a new `changeId`, and use the same one again when you repeat a call that got no answer. Then it happens only once.
- Write a formula, not a number, where the number can be worked out. Put an assumption in its own cell with a label, its unit and its source.
- `fetch` with `what: "edits"` lists all edits with their inputs.
- After an edit, read the reply: it says which results moved. If a total moved that should not have, undo.
- `undo` takes back a change or a whole request over several files.

## Numbers in decks and documents

- Place a number with a link (`{ "kind": "linked", "artifact": "...", "address": "Summary!C12" }`), never by typing it again. The link shows when the model has moved on.
- Every number needs a source: a link, or `citeSource`. `fetch` with `what: "sources"` lists those that have none.

## When others are working too

- A refusal says who changed what. Read that place again and decide again. Do not force your old value.
- For a large change, start a draft, finish it there, and `merge`. If two people changed the same number, a person chooses. You may suggest one and say why.
- `share` and `delete` wait for a person. Give them the address that you get back.

## Before you say that you are done

1. `fetch` with `what: "checks"`: errors, formulas that differ from their neighbours, numbers typed inside formulas.
2. Look at a picture of each slide or page that you changed (`download` with `as: "png"`).
3. Tell the person what you changed, which important results moved and from what to what, and what you could not check.
