# PD-06 and CMD-PDF-SET-LINK-TARGET

## Existing internal page links

Expose the registered `setLinkTarget` editor command through the shared PDF provider without changing its draft schema or example. Accept the existing link ID, one-based destination page and revision. Validate the revision against the trusted service base, then resolve the destination to a stable page identity within the current batch. Preserve the source annotation ID and raw PDF rectangle across insertion, undo, redo and restart. Refuse missing IDs, invalid destinations, mismatched revisions and conflicting writes without partially applying a batch. Reject executable actions throughout.

A reader can inspect link targets using an object fetch with place `pdf.links 1` for the first page. The response includes the annotation ID, source page and dimensions, one-based target and clickable bounds in displayed points from the upper left. Restrict the hit region to the current crop and omit invisible links. Account for rotation and UserUnit. Bound results and use the existing continuation and revision checks. Do not expose PDF bytes in the browser snapshot.

The editor and viewer can activate the indicated area or focus a page link and use the keyboard to navigate. Reuse the existing history. Allow authorized editors to change a destination, then undo and redo it. Keep the links synchronized between two readers. Exercise installed client, HTTP, MCP and the PDF-enabled host worker with a hand-written imported document. Verify physical annotation and page references independently of the SDK reopen, including the unchanged original. Keep native and performance qualification separate.

Creation, named destinations and passive web addresses need a separate command because the existing command exclusively retargets imported page links. This first unit covers only existing internal targets.

## Focused internal destination verification

At `d7272576` the installed and HTTP service cases expected a discoverable operation and received a refusal. The browser host refused to start with an unavailable synthetic announcement. An intermediate run then exposed an unsupported tuple form in the service reply validator. The new reply uses four nonnegative coordinates with positive extents and the editor checks their individual positions.

At `25607d1cde18daf4d4d3e5a2f6de2852cfed32f1`, 81 engine tests, 20 service tests and ten browser tests passed with 1,582 assertions. The installed client, HTTP and MCP each matched 28 link observations. The selected page had a rotated crop and double units, one fully visible region, a clipped region and a third one outside the crop. The two browser roles used a pointer and keyboard on a live host with PDF worker support. Service cases checked rollback, permissions, stale revisions, the saved annotation and destination, insertion, restart, undo and redo.

The server and browser projects, 363 engine files, lint and formatting passed. All 23 source and test bindings matched. Eighteen mapped roadmap histories and ACTION-SESSION passed. Combined fixture handling, original command histories, separate command registration and the manifest type correction remain with integration. Native readers, performance, release qualification and the other PD-06 targets are separate work.

## Creation, named destinations and passive web addresses

The separately registered `setPdfLink` makes a single link when no ID is supplied and edits that exact annotation otherwise. Require a revision, one-based source page, integer PDF coordinate region with left, bottom, right and top, and one of three destination kinds. Keep the whole region inside the source crop. A page target has a valid page. A named target has a simple PDF name and optionally a page that defines or updates that shared destination. Omitting the page resolves an existing name. A web target contains a validated printable HTTP or HTTPS address without credentials. Treat it as passive data. Never open, fetch, embed or execute an address during inspection, editing or rendering.

The supported files have classic PDF objects, direct internal Fit destinations, a catalog Dests dictionary with simple ASCII names, or a single URI action with no additional actions. Explicitly refuse unknown actions, executable chains, credentials, control characters, malformed or missing destinations and invalid or excessive regions. Expose the address as text only on user inspection. Preserve the underlying page and annotation identities during page insertion, retargeting, save, retry, undo and redo. Keep the original four named PDF commands discoverable and retain their inputs.

Capture a failing SDK case and a failing service case before implementation. Test name reuse, shared updates, web annotation round trips and replacement with a page target, original bytes, denial and stale identity handling, bounded discovery, restart, link navigation and two browser roles. Use reserved synthetic domains and no external network. Test the saved PDF structure separately from a local reopen.

### Links and inserted pages in one PDF

For PD-06 and PD-19, creating a region and inserting a page in either order must give each object a distinct identity. A later insertion must preserve the destination page and source annotation even when all edits are still in a single unsaved draft. Undo and redo must reconstruct the same saved artifact. Through the service engine, removing the link from a newly inserted blank page must allow the original insertion to be undone while retaining the existing guard against deleting a populated page.

### Focused verification for PD-06 and CMD-PDF-SET-PDF-LINK

At `95458feb` the draft lacked `setPdfLink`, the service refused discovery and the browser host could not announce the command. A test-only correction at `e5752837` compared the branded annotation identity as text and reproduced both service discovery failures before the product change. The engine rejected the first implementation's acceptance of trailing whitespace in web addresses. The tested parser checks the supplied address before URL normalization.

At `016526ad`, two further assertions failed. Alternating links and new pages reused a PDF object number. Restoring an inserted page after removing its only annotation left extra whitespace in the empty resources dictionary. The repair at `f0f5d402` allocates both kinds from the same sequence and writes the original dictionary spelling. Both cases passed 27 assertions, including refusal to undo the page insertion while it still contained an annotation.

At `94e161cf044adba138bcd31e2cb994907409a028`, 86 PDF engine cases, 22 service cases and 11 browser cases passed with 1,742 assertions. The browser groups ran separately with four, four and three files. Installed SDK, HTTP and MCP each matched 24 new observations for region editing and 28 for internal links. The [comparison](evidence/pd-06-94e161cf-clients.json) records the revision and exact observations. Tests covered named destination reuse, movement, cropped geometry, passive web inspection without a viewer request, service isolation, revision mismatch, atomic rollback, immutable original, editable download, history and restart. Server and browser strict checks, the 367-file engine subset, lint and formatting passed.

The [discovery failure history](evidence/pd-06-discovery-history.json) preserves both observed service failures and the browser startup failure. The first service file changed in the type correction, and the second revision already contained the test titles. Neither can certify an immutable first failure. The browser host refused startup before the behavioral assertion. The linked failures cover the five unchanged engine cases. The green comparisons use the current service file.

All 24 PDF and session rows passed digest binding. Eighteen roadmap histories and ACTION-SESSION passed. The isolated branch still lacks combined support for registering separate command specifications, browser imports of server fixtures and the two earlier command histories referencing the changed atomic inventory. Keep these checks open through coordinator integration. Native comparison with an independent reader, performance and release qualification remain outstanding. Complex destination trees, arbitrary action chains and active web navigation are outside the supported passive link format.
