# DO-49 · Document publications and citations

Extend CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE and ACTION-FETCH. A publication has an immutable, case-sensitive source key, author, publication year, title, optional HTTP or HTTPS URL and a citation style of author-year or key. The source record lives in the document. A reference paragraph holds a tagged Word control with distinct, readable field controls for these details. Citation controls in one or more body paragraphs refer to the same key. Derive visible text and the single bibliography entry from the supplied record. Never reconstruct records by splitting human-readable text.

Preserve existing upsert requests. Adding a key requires a body destination. Repeated requests for an existing citation leave one marker in that paragraph. An update replaces every marker for the key and its entry together. Reject duplicate entries or ambiguous targets. Existing flattened citation and bibliography controls stay visible. Report them as legacy when structured data is unavailable. An explicit complete upsert upgrades a prior record. Do not silently infer a URL or a date. Treat punctuation and repeated text in names and titles as data.

Add an exclusive removal input consisting of `key` and `remove: true`. Delete only that key’s managed entry and citation controls. Preserve text, links, other citations and user-authored content. Remove empty generated reference lines and the generated heading only after the final reference disappears. Reject a missing key or a mixture of removal and upsert fields. Preserve authorization, stale-target checks, one-step undo, redo and idempotent retries. Avoid losing edits on another person’s branch.

Expose structured publications and citation keys on document content paragraphs for typed SDK, HTTP and MCP clients. The editor’s Publication citation dialog lists saved sources, fills the form from the chosen record and allows citing, updating and removing the chosen source. Include explicit confirmation of the scope of removal. Preserve the original permission checks. Generated controls remain standard WordprocessingML. Test independent inspection of DOCX parts, save and reopen, exact removal and undo with multiple sources sharing a paragraph, viewer and commenter refusal, authorized agent behavior, and browser changes. External native Word validation remains a separate qualification.

## Inspection and typed replies

A paragraph inspected as an object contains the same citation keys and publication records as a content paragraph, including legacy records. Advertise these fields and enforce the same contract on both fetch replies. A source key cannot contain spaces, publication years are positive, and legacy records contain only the key and the legacy marker. Reject malformed publication data even when a reply accepts unrelated extension fields.

## Using and verifying the feature

In Insert, choose Publication citation. Create a source with a short key or choose a saved source. Choose whether to cite it at the current paragraph or update existing citations only. Changing the details updates the bibliography and all citations with this key. Remove source shows the number of citations affected before confirmation. A concurrent revision requires reopening the dialog.

A document edit such as `{"edit":"setBibliographySource","key":"report","title":"Quarterly results","author":"A. Ng","year":2026,"citeAt":["paragraph 1","paragraph 2"]}` creates one source and two citations. Omit `citeAt` and resubmit all details to update. Send `{"edit":"setBibliographySource","key":"report","remove":true}` to remove the source. Fetch content or inspect a paragraph object to find `citations` and `publications`. The same payloads work over the installed action client, HTTP and MCP.

From base fa4ff413f, isolated f0de1105c reproduced omitted source metadata and refused removal. Commit 522302c8e supplied structured Word controls and atomic replacement and removal. Browser case 3ee6c60f5 found no saved source picker. Revision 1c7284bb5 passed the same case, including cancellation, reload and undo. Case 520b8eede found a malformed citation key accepted on object reads. Revision 5dd99bc73 applies the content contract to those objects.

Client run 7f36828e5 matched all 66 observations. The initial client trial expected a structured tool result from a read-only MCP delegation. The corrected test verifies the advertised read-only tool set and the exact protocol error for the absent edit tool. The installed and HTTP clients return an explicit permission refusal. Product authorization is unchanged.

This is focused development evidence. The controls are SDK-managed WordprocessingML, not Word's native source manager database. The older flattened form requires full publication details to upgrade. Native Word edits, performance, combined schema registration, broader regression checks and release qualification remain open.
