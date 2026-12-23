# DO-55 · Recipient merge

Make one separate Word document for each recipient from a template with the typed slots of [DO-56](document-templates.md).

In the direct SDK, `recipientCopies` takes a stored template and 1 to 500 rows, each with `values`. It opens the template anew for every row, fills it with `requireAll` and returns a clean DOCX for that row. The outcome of a row is its file or its refusal with the slot and place. A refused row gives no file and does not stop the others. A blank must be said: a required slot without a value refuses the row, `null` or a missing value leaves only an optional slot blank. Refuse a template that already holds filled slots, because its values belong to somebody.

A file holds the values of its own row only. It has no saved fragment, section template, comment, history or name of another recipient, in any package part. Two runs with the same rows give the same text.

A client of the service makes a copy of the template with `create` and fills it with `populate` and `requireAll: true`, once for each row. Every copy is a file of its own with its own history and undo, and only its maker can open it until it is shared. A refused row leaves the copy as the template was. The template keeps its slots.

Verify two recipients with different optional fields through the direct SDK, installed client, HTTP and MCP. Compare every part of both packages, their histories and reads by an outsider. One request that makes all files, delivery to recipients, native Word display and release qualification remain separate.
