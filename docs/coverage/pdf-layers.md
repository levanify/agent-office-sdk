# PD-07 and CMD-PDF-SET-LAYER

## Shared layer controls

A PDF reader can inspect existing optional content groups through `fetch` with `what` set to `object` and `place` set to `pdf.layers`. Follow `next` with `after` for additional groups. Each object identifies a group, its name, position in the list, lock and independent screen and print choices. The order controls the group list. PDF stream order controls painting. Keep group contents and names out of the page-count snapshot. Continue to honor existing visibility during page rendering, preview, search and inspection.

An editor can issue `setLayer` with the exact group ID, the revision read and at least one of `view`, `print` or one-based `order`. A hidden group remains editable. Locked groups keep their visibility. Report an invalid position, missing group, stale revision, insufficient access or unsupported rewrite without committing a partial edit. Apply the same checks to the installed SDK, HTTP and MCP, including discovery, stable identity, retries, tenant boundaries, history and restart. Serve only on PDF-enabled hosts.

In the reader, display the ordered layer controls with separate screen and print checkboxes, move commands, visible lock status and a print preview. A viewer can inspect these choices without editing them. Other readers must receive updates without opening the file again. Verify a synthetic document with two independently adjustable groups and a locked group. Compare both rendering intents, inspect the saved order and visibility, reopen the download and check the original. Keep native reader and performance tests separate.

## PD-16 interaction while reloading the page

During the final layer checks at `b551d632`, the existing two-client rotation test missed the first click after zooming. A selected page that supports image editing must not present the clickable picture before the matching placement geometry arrives. Hold only the editor's authenticated object response while zooming, verify that the page waits, then release the response and select the expected image by its displayed position. Thumbnails and viewers continue to require only the picture. Preserve the existing rotation test and all pixel assertions.
