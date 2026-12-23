# DO-55 · Recipient merge

Make one separate Word document for each recipient from a template with the typed slots of [DO-56](document-templates.md).

In the direct SDK, `recipientCopies` takes a stored template and 1 to 500 rows, each with `values`. It opens the template anew for every row, fills it with `requireAll` and returns a clean DOCX for that row. The outcome of a row is its file or its refusal with the slot and place. A refused row gives no file and does not stop the others. A blank must be said: a required slot without a value refuses the row, `null` or a missing value leaves only an optional slot blank. Refuse a template that already holds filled slots, because its values belong to somebody.

A file holds the values of its own row only. It has no saved fragment, section template, comment, history or name of another recipient, in any package part. Two runs with the same rows give the same text.

A client of the service makes a copy of the template with `create` and fills it with `populate` and `requireAll: true`, once for each row. Every copy is a file of its own with its own history and undo, and only its maker can open it until it is shared. A refused row leaves the copy as the template was. The template keeps its slots.

Verify two recipients with different optional fields through the direct SDK, installed client, HTTP and MCP. Compare every part of both packages, their histories and reads by an outsider. One request that makes all files, delivery to recipients, native Word display and release qualification remain separate.

## Using recipient merge

With the direct SDK, open or import the template, save it and pass the bytes on. `recipientCopies(template, [{ values: { client: 'Ada', note: null } }, { values: { client: 'Ben' } }], { ids })` returns one entry for each row with its `row` number and either `file` or `refusal`.

With the service, call `create` with `from` set to the template, then `edit` with `populate` and `requireAll: true` on the new file. Share or download each copy on its own.

## Evidence and limits

The three engine cases failed at c4505731f and passed after d56e3501f. The client cases failed at 7da2cb3df, before 45aaea628 added `populate`. A search of every part of the full and clean downloads found all values of the own recipient and none of the other.

There is no `mailMerge` job, no ZIP of all files, no dataset upload and no single document with one section for each recipient. A client loops over the rows, and an interrupted loop leaves the copies that it already made. The editor has no merge dialog. Merge fields made in Word are not read as slots. Native Word display, performance with many recipients, combined inventory counts and the release gates remain open.
