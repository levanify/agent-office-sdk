---
name: office
description: Work on the team's spreadsheets, decks and documents in Agent Office. Use it to read a model, change numbers or formulas, build or update slides and reports, link a number from a model into a deck, compare versions, or find where a number comes from.
---

# Working in Agent Office

People work in these files at the same time as you. Every change you make has your name on it and is checked against what others did meanwhile. `undo` takes back changes to files and folders. It does not take back who has access (use `share`), choices in a review, or edits in a draft (change the draft).

## Read before you change

1. `search` finds files and places. `fetch` with `what: "outline"` shows how a file is built: sheets with their size and headings, slides with their shapes, headings of a document.
2. `fetch` with `what: "content"` and the exact place that you will change. The reply has a `request`, a `seen` and a `revision`. Send all three back when you edit (the revision as `baseRevision`), so that the server knows which numbers you used.
3. A result has a state. `calculated` is current. `may_be_old`, `out_of_date` and `missing` are not. Never pass such a number on as if it were right. Say what is wrong with it.

## Change with care

- Send edits that belong together in one `edit` call. Either all of them happen or none.
- Give each call a new `changeId` that begins with the `generation` of the latest reply, such as `g1-7f3a`. Use the same one again when you repeat a call that got no answer. Then it happens only once.
- Write a formula, not a number, where the number can be worked out. Put an assumption in its own cell with a label, its unit and its source.
- `fetch` with `what: "edits"` lists the edits of a file. Name some of them in `place` to see what they take: `takes` is written like a TypeScript type, `shared` explains its names, and `example` is one whole edit. Put the places and IDs of your file into it, and send it.
- After an edit, read the reply. `changes` begins with the results that you had read and that moved: `was` is the old value, `now` the new one. Entries with `wrote` are what you wrote. `errors` says which calculations fail, `moved` how many results of a spreadsheet are different, and `notes` where the rest is. You know these numbers now, and need not read them again. If a total moved that should not have, undo.
- `alsoChanged` names places that somebody else changed since you read them. Look at them before you go on.
- To write over a linked number or one with a source, name the new source in the same call: `citeSource` or `linkTo` behind the edit that writes. This holds for every edit that writes over it, in all three kinds of file.
- `oldIsFine: true` is a person's word. When you send it, the edit waits: you get `waiting_for_approval` with an `approvalUrl` whose page lists each old number, and the person's yes makes the edit. Give them the address.
- `undo` takes back a change, or a whole request over several files.

## Numbers in decks and documents

- Place a number with the edit `linkTo`, never by typing it again. The link shows when the model has moved on, and `updateLinks` brings the new number.
- `dependents` in a reply names the files that still show the old numbers of what you changed. With `more` there are others: `fetch` the model with `what: "dependents"`. Bring each up to date with one `edit`: `updateLinks` for all links, as `todo` shows it. Its reply lists the numbers that are different now.
- `notCurrent` in a reply lists linked numbers that are not what their source says now, with the old value and the new one. `notCheckable` counts those from files that you may not open. Never pass on a file or a number without saying so. In a search result, `notCompared` counts those that nobody compared yet, and they may be right.
- Every number needs a source: a link, or the edit `citeSource`. `fetch` with `what: "trace"` shows where the numbers of a place come from. Add `only: "no_source"` to get the numbers that nobody can check.

## When others are working too

- A refusal names every place that changed, and who did it. Your own edit is a reason only when it came after the revision you sent, so send the `seen` and revision of the latest reply. Read those places again and decide again. Do not force your old value.
- Slide 2, paragraph 2 and B2 are only positions. They mean something else as soon as anybody adds, moves or deletes something in front. For slides and paragraphs, send the lasting ID from your read instead, such as "p_257/Title 1". Cells have none. When `notes` or a refusal says that places moved, use the ID or read the new order before the next edit.
- For a large change, send `draft: "new"` with the first edit. The reply names the draft. Send its ID as `draft` with every further `fetch` and `edit` of the file. `open` and `download` take it too, so that the person can look at it. Finish it there, and then `merge`. If others changed the same number, `merge` gives you a `reviewUrl`, and nothing goes in until every place is decided.
- Read the open places with `fetch` and the address of the review. If `youMay` says that you suggest, send one `decide` with all of them: for each the `item`, one of its choices as `choice`, and `why`. They are kept as your suggestions, and a person decides. If it says `decide`, a person has handed this one review to you, and your choice counts. Give a reason that the person can check. Choose `cannot_tell` where you cannot tell which is right, and never guess. Then call `merge` again.
- An Office copy of a draft cannot come back into the draft. To go on in Office, merge first and then download the file.
- `share`, `delete` and a CSV with old numbers wait for a person. Give them the `approvalUrl` that you get back. After the yes, call `download` again.

## Previews

PDF editing is a preview. It can be used now, but it may change without the compatibility promise, and important files do not belong in it yet. Tell the person before you make one. The text of `create` lists its known limits if this server has it. A PDF that you `download` from a spreadsheet, deck or document is not a preview.

## Show it to the person

- `open` with the `place` that your answer is about shows the file in the chat, where the chat app can do that, and gives a `url` in any case. Call it once when there is something to see. What is shown follows later changes by itself.
- The person can change numbers and texts there. Such a change goes through the same connection as yours, so the history cannot tell it from your own. Read a place again before you build on it.

## Before you say that you are done

1. Read the results that matter once more, and look for errors and for numbers typed inside formulas.
2. Look at each slide or page that you changed: `fetch` with `what: "picture"`, and up to eight of them in `places`.
3. Before a file goes out, get the list of numbers without a source, and look at `notCurrent`, `notExact` and `notes` in the reply of `download`. If it has a `listUrl`, give that file along.
4. Tell the person what you changed, which important results moved and from what to what, and what you could not check.
