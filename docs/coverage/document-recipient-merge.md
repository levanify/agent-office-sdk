# DO-55 · Recipient merge

Make one separate Word document for each recipient from a template with the typed slots of [DO-56](document-templates.md).

In the direct SDK, `recipientCopies` takes a stored template and 1 to 500 rows, each with `values`. It opens the template anew for every row, fills it with `requireAll` and returns a clean DOCX for that row. The outcome of a row is its file or its refusal with the slot and place. A refused row gives no file and does not stop the others. A blank must be said: a required slot without a value refuses the row, `null` or a missing value leaves only an optional slot blank. Refuse a template that already holds filled slots, because its values belong to somebody.

A file holds the values of its own row only. It has no saved fragment, section template, comment, history or name of another recipient, in any package part. Two runs with the same rows give the same text.

A client of the service makes a copy of the template with `create` and fills it with `populate` and `requireAll: true`, once for each row. Every copy is a file of its own with its own history and undo, and only its maker can open it until it is shared. A refused row leaves the copy as the template was. The template keeps its slots.

## One request for all copies

`download` with format `office` and `mergeJob` makes one ZIP with a clean DOCX for each recipient. It is `document.mailMerge` in the plan.

| Field | Meaning |
| --- | --- |
| `action` | `document.mailMerge`, or `document.cancelMerge` with only `requestId` |
| `requestId` | 8 to 64 letters, digits, `-` or `_`, chosen by the caller |
| `revision` | The current revision of the template |
| `name` | Name of the ZIP without an ending |
| `recipients` | 1 to 500 entries, each with `values` as in `populate` and an optional `name` for its file |

The caller needs editor access to the template, in the same organisation and outside the bin. A viewer or commenter is refused, and an outsider finds nothing. Refuse a draft, an older revision, another file type and every other export option. The request changes no file and writes nothing to the history of the template.

The reply has `mergeOutput` with `files`, the row and the file name of every copy, and `refused`, the row, code and message of every recipient that got none. The two lists hold every row once. When no recipient can be filled, the request itself is refused with the first reasons and there is no ZIP.

A file name is the given name without path characters, control characters, leading dots and names that Windows reserves. A second equal name gets ` (2)`, also when only capitals differ. A recipient without a name gets the ZIP name and its row number.

The copies are made in groups of 25 outside the transaction, so other work goes on between them. Together they may hold at most 48 MiB. A larger merge is refused as a whole.

Sending the same request again with the same `requestId` gives the same files and a new link, and the earlier link ends. Two calls at the same moment make one ZIP. The same `requestId` with other content is refused. A cancelled `requestId` makes no files: a merge that runs stops before its next group, a finished one loses its link, and one that comes later is refused. A `requestId` belongs to the person and the connected app that chose it. Nobody else can cancel it or fetch its files.

The document editor offers Merge recipients in its Insert menu. The person pastes rows from a sheet with the slot names in the first row, chooses the column for the file names, reviews the count, makes the files, reads the refused rows and downloads the ZIP. A column such as `items.name` fills a repeated section, and a row whose other columns are empty adds a row to the recipient above it. The dialog can cancel a merge that runs.

Verify two recipients with different optional fields through the direct SDK, installed client, HTTP and MCP, once with a file for each and once with the single request. Compare every part of all packages, their histories and reads by an outsider. Delivery to recipients, native Word display and release qualification remain separate.

## Using recipient merge

With the direct SDK, open or import the template, save it and pass the bytes on. `recipientCopies(template, [{ values: { client: 'Ada', note: null } }, { values: { client: 'Ben' } }], { ids })` returns one entry for each row with its `row` number and either `file` or `refusal`.

With the service, call `create` with `from` set to the template, then `edit` with `populate` and `requireAll: true` on the new file. Share or download each copy on its own.

## Evidence and limits

The three engine cases failed at c4505731f and passed after d56e3501f. The client cases failed at 7da2cb3df, before 45aaea628 added `populate`. A search of every part of the full and clean downloads found all values of the own recipient and none of the other.

There is no `mailMerge` job, no ZIP of all files, no dataset upload and no single document with one section for each recipient. A client loops over the rows, and an interrupted loop leaves the copies that it already made. The editor has no merge dialog. Merge fields made in Word are not read as slots. Native Word display, performance with many recipients, combined inventory counts and the release gates remain open.
