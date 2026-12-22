# PD-07 and CMD-PDF-SET-LAYER

## Shared layer controls

A PDF reader can inspect existing optional content groups through `fetch` with `what` set to `object` and `place` set to `pdf.layers`. Follow `next` with `after` for additional groups. Each object identifies a group, its name, position in the list, lock and independent screen and print choices. The order controls the group list. PDF stream order controls painting. Keep group contents and names out of the page-count snapshot. Continue to honor existing visibility during page rendering, preview, search and inspection.

An editor can issue `setLayer` with the exact group ID, the revision read and at least one of `view`, `print` or one-based `order`. A hidden group remains editable. Locked groups keep their visibility. Report an invalid position, missing group, stale revision, insufficient access or unsupported rewrite without committing a partial edit. Apply the same checks to the installed SDK, HTTP and MCP, including discovery, stable identity, retries, tenant boundaries, history and restart. Serve only on PDF-enabled hosts.

In the reader, display the ordered layer controls with separate screen and print checkboxes, move commands, visible lock status and a print preview. A viewer can inspect these choices without editing them. Other readers must receive updates without opening the file again. Verify a synthetic document with two independently adjustable groups and a locked group. Compare both rendering intents, inspect the saved order and visibility, reopen the download and check the original. Keep native reader and performance tests separate.

## PD-16 interaction while reloading the page

During the final layer checks at `b551d632`, the existing two-client rotation test missed the first click after zooming. A selected page that supports image editing must not present the clickable picture before the matching placement geometry arrives. Hold only the editor's authenticated object response while zooming, verify that the page waits, then release the response and select the expected image by its displayed position. Thumbnails and viewers continue to require only the picture. Preserve the existing rotation test and all pixel assertions.

## Focused evidence

The isolated cases at `9927abfd` found the typed command absent, service discovery refused and the browser unable to announce the operation. The [discovery history](evidence/pd-07-discovery-history.json) retains the original failures and two service reruns before the implementation at `cede0ccc`. The service examples needed a correction to match the shared opaque cursor contract. An unknown token triggers `changed_since`, while a content request for the object list triggers `invalid`. These edits prevent treating either service version as immutable first-failure evidence. The unchanged SDK test supplies that evidence.

The first live run revealed that checked controls reverted while the server applied an edit. The checkbox now shows a pending choice only while the host is waiting. The existing page-opening clients also detected that layer instructions shadowed the rendering example. Keeping the print option in the rendering guidance restored both clients. A delayed geometry case at `3f83ec15` showed one clickable editor picture before the needed metadata had arrived. Deferring display of the full editor picture until its geometry arrives fixed that case and the original rotation workflow.

All 87 PDF engine cases passed with 934 assertions on `b551d6329df0f59855e648a2d22c5b538f24c682`. The final change touched only the browser component and its new regression test. At `edc5d939dafeb96d657eee7065e5cc38437ebad2` all 24 service cases and 13 browser cases passed with 824 and 112 assertions. The [layer comparison](evidence/pd-07-edc5d939-clients.json) binds 27 observations for each of the installed SDK, HTTP and MCP. The fixture swapped two groups and kept a locked stamp. The saved order, print and screen images, hidden group settings, unchanged original, stale and forbidden writes, restart and history all matched.

Strict server and browser checks, the 367-file engine subset, lint, formatting and 25 digest bindings passed. Eighteen roadmap histories and ACTION-SESSION passed. Keep integration checks open for shared browser imports of server fixtures, the separate command specifications and the two historical command inventories. Independent native reader, physical printer, performance, full inventory and release gates remain unverified here.
