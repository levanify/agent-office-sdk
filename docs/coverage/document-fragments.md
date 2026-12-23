# DO-53 · Reusable fragments

An editor can save up to 100 body paragraphs and tables under a name in the document, then insert the saved content many times. The library travels with the Word file as a glossary document part. Each saved fragment is a Word building block with its own name, so other people and agents with edit access use the same library. Keep building blocks that came with an uploaded file and leave them out of this library.

Use one command, `buildingBlock`, with a `library` name of 1 to 60 letters, digits, spaces, points, hyphens or underscores. Send `blocks` to save, `where` to insert or `remove: true` to delete. Refuse any other mixture. Saving a name that exists needs `replace: true`. Removing or replacing a fragment never changes the copies that stand in the text. Limit a library to 200 fragments.

Text in the form `{{key}}` is a parameter. A key starts with a letter and has up to 40 letters, digits or underscores. Insertion takes the exact set of keys in `parameters`. Refuse a missing or unknown key before anything changes, and name it. An empty value is allowed and leaves no text. A placeholder that crosses differently formatted words takes the look of its first letter. A value is plain text and is never read as another placeholder.

Give every copy new block, bookmark, drawing and content control identities. Point references and links inside the copy at the bookmarks of the same copy. Keep references to places outside the fragment. Restart numbered lists in each copy. Keep pictures and web links. Leave out comments, spelling marks and bookmarks that begin or end outside the selection.

Refuse a fragment with a footnote, tracked change, section break, chart, embedded object, table of contents, linked number, citation, subject mark or part of a field, and say which. These depend on records outside the selected text.

Inspect with an object read of `@fragments`. Return the name, plain text, parameter keys and block count in name order. Only editors and owners see the library, its text or its size. Viewers, commenters and clean copies receive none of it. Inspection changes nothing.

Saving two different names at the same time keeps both. Saving or removing a name conflicts with another change to that name. An insertion conflicts with a change to the fragment it copied. Preserve the library and all copies through undo, redo, save, Word export and reopening. Verify the editor, direct SDK, installed client, HTTP and MCP with roles, tenant isolation, stale changes, retry and refusals. Native Word display, performance and release qualification remain separate.

## Using fragments

Select the paragraphs or tables to reuse, then choose Insert and Fragments. Give the selection a name and save it. To insert, pick a saved fragment, fill in its parameters and choose Insert copy. The copy goes after the selected block. Saving under a used name offers Replace fragment.

An editor can submit `{"edit":"buildingBlock","library":"Greeting","blocks":["paragraph 1"]}`, then `{"edit":"buildingBlock","library":"Greeting","where":"end","parameters":{"client":"Ada"}}`. Send `remove: true` with a name to delete it. An object read of `@fragments` lists each name, its text and its parameters.

## Evidence and limits

The five engine cases failed at 5bba5b3d5. The editor and client cases failed at 5ab787dc8. All passed after b987f3747. Revision 23ee51e78 placed the command in the document target and editor inventories.

Older building blocks in an uploaded file stay in place and are not listed. A document that this service stored before this change and that already holds a glossary part must be imported again before it can take fragments. Headers, footers and footnotes cannot be saved or receive a copy. The library belongs to one document and is not shared across a workspace. Native Word display and insertion from the Word gallery, combined inventory counts, performance and the release gates remain open.
