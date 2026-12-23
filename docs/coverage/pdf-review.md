# PD-34. Annotation review history

Readers inspect the current state and complete ordered history of a managed highlight, underline, strike, ink drawing or visual stamp. Use the stable annotation ID from the document. Each annotation has its own stable thread ID. A new thread starts open. Each action preserves its own ID, display author, time from the supplied document context, previous and resulting states and any reply. Do not accept author, time or an existing entry as request fields. Treat imported attribution as document content without a verified identity.

Commenters may append a reply with replyAnnotation. Editors may also use reviewAnnotation to select a different state of open, accepted, rejected or resolved with an optional reply. Returning to any prior state adds a transition without removing earlier decisions. Reject a blank reply, invalid text, repeated state, missing annotation, stale revision, unsupported geometry or malformed thread. Restrict each message to 192 UTF-16 code units after trimming, a thread to 64 entries and a document to 1,024 entries. Treat text as inert data. Preserve author display names without adding service account identifiers.

Expose both operations with their roles through capability discovery. Fetch object with place pdf.reviews 1 to list threads on the first page including empty ones and follow next for subsequent threads. Keep history and message content out of the page-count snapshot. Use existing read, write, download, undo and retry policy. Deny cross-tenant requests, state changes by commenters including mixed edits, and any viewer edit. A refused batch leaves all threads unchanged.

Open the review in the editor, reply, make a decision and restore a prior state. Check the result in another viewer, after restart and in a downloaded PDF. Store each entry as a native reply linked by an indirect IRT reference to the same page's annotation. Preserve the original appearance, page text, links and unrelated annotations. Refuse malformed or dangling review references. Exercise the public PDF reader and draft, installed action client, HTTP, MCP and browser, including undo, redo, concurrency, failure and retry.

## Focused results

The specification at ccd5880a preceded five failing cases at 5c0508ce. The SDK did not list the required roles, the service refused discovery and the browser rejected the announced commands. The engine cases supply the two unmodified first failures. In the service test the foreign session initially reused the original request and the service rejected that combination as invalid before looking up the file. Case correction 55580619 retained the invalid request and added a valid independent request which returned not_found. This case supplies integration evidence only.

The clean product b249744d9570bb7d2323c838e41fc9e5686e4365 passed 106 PDF engine cases with 1,238 assertions and three browser cases with 37 assertions. Server and browser types, engine layers, lint and formatting passed. The server comparison used 20 suites in five groups with 43 cases and 1,885 assertions. The first invocation passed an invalid combined path and stopped at discovery. Each group below ran as four separate suite paths. The receipts bind 108 installed SDK, HTTP and MCP observations for each of PD-34 and both commands.

| Server PDF suites in file order | Passed | Assertions | Log SHA-256 |
| --- | ---: | ---: | --- |
| bookmarks, crop, history, image-summary | 7 | 311 | 158f0b82d697014ca2992edb62f51e2b1ff964171d8dfb70d510387aa4f76d40 |
| images, imported, ink-and-stamps, insertion | 10 | 490 | 76f4041c641f5af421887461797814fbe681f671f4a9ba32e6950d619b41eb33 |
| layers, link-regions, links, markup | 8 | 431 | 2921b4492f86126bab2f776218634a7fb45436d26961895a2692b6c793419b63 |
| navigation, pages, previews, reviews | 10 | 341 | 71700ff0daa4e6bcfcbedafa447b2f155f97b587961510d90f02b76ccbbbf746 |
| rotation, search, stories, tools | 8 | 312 | 3fc8c434510f275185f9b396f76dc14718cf564aa4fecd018bd1229b57222dc0 |

In a second synthetic trial, page one used the physical fixture with a crop, rotation, unit one and an internal link. Add a RECEIVED stamp dated 2024-02-29 at (1,38) sized 48 by 20. Save the page before and after a reply, acceptance, resolution and restoration of acceptance. Four native IRT replies referred to the stamp and three carried PDF review state changes. pdfinfo read both pages. With the crop box at 288 dpi, pdftocairo 25.07.0 produced identical decoded RGB SHA-256 4410764573dc9f13fa0431158b2951ea417a49f8be27799b1a73580db0081636. The final file SHA-256 was 4ee51169696bcdb889bf0da65bac78b12cb31137dab4c4b9c81748520771efa5.

All 50 focused records bind. Roadmap and action proof histories passed. The combined branch still needs its cross-folder fixture reader, supplementary command catalogue and historical atomic edit proof handling. Records stay partial. The importer accepts canonical managed replies on supported marks. Imported attribution remains unverified. This trial does not qualify third-party review edits, performance or release readiness.

## Reply ownership on undo

A commenter may undo their own annotation reply and redo their own undo. A different commenter may read and reply to the same thread. They may not undo the original reply or its undo, even when naming a valid change ID. The service already requires an editor to take back another person's comment. Apply that requirement before dispatching any recorded inverse and preserve existing editor authority. A refusal leaves the saved revision and the ordered review thread unchanged. Check this on a document with an existing managed annotation using two independent commenters and an editor.
