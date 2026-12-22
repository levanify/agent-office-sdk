# BO-50 · Import PDF pages and PowerPoint slides into a Board

Use create with type board, the first upload as from, a title and the optional boardPages field to run board.importPages. The ordered pages array names a one-based page or slide, a mode, world x and y and a positive scale in Board units per point. The first placement uses from. Later placements can name another upload with file. Support mixed PDF and PPTX in the same new Board. Preserve the normal refusal for unqualified Office import into Boards. Only expose import where the installed Board accepts adding, reparenting, inserting pictures and locking frames.

Validate edit rights to the destination and the current user's ownership and availability of every file, including on retry. Accept completed uploads only. Do not attach a downloadable original to the Board or use the ordinary Office return path. Exclude speaker notes, unselected pages, hidden material, private metadata and external data sources. Reject a request containing a saved file reference, template conversion, draft-return hints, unrelated file types, absent or malformed pages, unsupported visuals or excessive input. Conversion runs in the existing file worker. Bound the total uploaded bytes, placement count, picture budget and frame count before committing. Either create the entire Board or return a refusal. Repeating a successful request returns that Board. Its created-file history uses the ordinary undo path.

- Backdrop mode places a locked PNG picture frame rendered from the visible page, including page crop and rotation. Inspect the lock, media type and bounds in the ordinary object result. Users can unlock and move the picture. Its contents are not editable text.
- Editable mode places an unlocked root with editable text children at the source positions. Preserve world and local offsets. Support representable text on ordinary slides and PDF pages. Refuse pages whose contents or bounds cannot be converted safely and recommend backdrop mode. Report text conversion limits explicitly. Never silently replace an editable request with a picture.

Offer the workflow from the Board editor with ordered input, explicit modes, position and scale controls and visible conversion notes. Verify genuine PDF and PPTX data, separate users and tenants, worker restarts, default refusal, explicit capability discovery, repeat calls, file access, changed text, undo and reopen. Compare the installed SDK, HTTP and MCP. Keep independent native Office trials and final performance qualification open.

## Independent imports

A retry returns the original Board and its existing frame IDs. Two separate create requests from the same uploads must allocate disjoint frame identities and preserve their child relationships. Undo of a creation uses ordinary approval and affects only its own file. Confirm both identities across worker reopen. A session that cannot use all required Board commands can neither start a new import nor recover an import through a retry.

## Focused verification

Build `f544781a` after `550e90b8` passed engine, server and browser strict types, lint and formatting. All 282 cases passed across 106 files with 4,582 assertions. The [63 observations](evidence/bo-50-f544781a-observations.json) cover 21 operations each on the installed SDK, HTTP and MCP. The mounted editor created a Board and displayed conversion notes.

- `0de8ab04` showed missing discovery, access checks and editor controls. `2150569e` added the conversion worker and `a391a894` added the editor workflow. `506010a1` compared clients.
- The independent import case needed corrections for persisted host capabilities and owner reads of a binned file. At `9dc9b020` it observed two unique frame IDs instead of four. The service had restarted its ID counter on every job. `f544781a` gives each new frame an independent server ID. The same case then passed. This is ordinary regression evidence. Its earlier fixture revisions preclude a first-failure receipt for that case.
- The focused run verified 50 histories across 85 checked Board and host records. Nineteen unchanged inherited bindings remain for integration.

BO-50 remains partial pending combined registration and release checks. Editable conversion supports simple visible text with representable geometry. It does not preserve slide styling or produce editable complex graphics. Backdrops use the built-in page painters. Native Office and performance qualification remain open.
