# PD-17 and PD-18. Reversible picture crops and paint order

These controls are for managed JPEG placements. Keep the original bitmap and all shared uses. A crop is a visible mask, never permanent removal. The UI and agent guidance must say that the full image can still be recovered.

An editor uses `imageCrop` with the stable placement ID in `object` and either a `clip` rectangle or null to remove the clip. Measure x and y from the original bitmap's top left in whole pixels. Require a positive width and height wholly inside that bitmap. Preserve the placement box, local rotation and page rotation. Inspect the current crop through `pdf.images 1` and return clipped hit geometry with the displayed page. Reject missing targets, unknown properties, unsupported pages, malformed clip data and stale changes. The saved page uses a scoped PDF clipping path around just that image. Reopening verifies the clip matches the stored placement and painting stream. A point outside the crop falls through to any visible picture behind it, including after page rotation or zoom.

An editor uses `imageOrder` with a nonempty unique list of placement IDs in `objects` and `position` set to front or back. Require the targets to be on the same managed page. Keep the selected pictures in their previous relative order and keep unselected pictures in theirs. Each picture and its graphics state, transforms and clip move as a unit. Read back the painting order from back to front. Display, thumbnails, print and saved PDF streams must use that same order. Never move imported, unrecognized operators or assets between pages.

Exercise both edits as local drafts and over the installed client, HTTP, MCP and editor. Check live updates with an independent viewer, permissions, discovery, malformed input, conflicting writes, retries, grouped rollback, restart, undo, redo, immutable originals and export. Verify the image stream survives crop changes, compare the physical printed sequence, and keep external reader and performance gates separate.

## Focused checks

The command tests in a6e67661 found neither registration. Both installed and transport comparisons saw a refusal instead of the expected discovery response. Browser startup correctly rejected the advertisement of capabilities missing from that build, before testing controls. On e7917892 the PDF engine passed 99 tests with 1,097 assertions. The service passed 37 tests with 1,480 assertions. Each of the installed client, HTTP and MCP matched all 34 picture observations. Four browser cases covering cropping, placement, rotation and history passed with 50 assertions. Additional focused checks covered strict engine dependencies, server and browser types, lint and formatting.

## Independent drawing check

Using Poppler 25.07.0 at 144 dpi, render the first page as binary RGB with pdftoppm. Take the blank 200 by 100 point fixture from positioned-text.cases.ts and the 12 by 16 pixel JPEG from insert-image.cases.ts. Use placement A at (40,30) sized 60 by 20 points and placement C at (50,20) sized 36 by 48 points. Draw each alone as a control. Draw A then C, cropping C to source pixels (3,0) sized 6 by 12, then send C to the back and draw again.

Sample column 2x and row 2y at whole points x from 52 to 84, y from 22 to 66. Omit columns with x within one point of 59 and 77, and rows with y within one point of 30, 50 and 56 to avoid edge antialiasing. In front, C must match its control inside its visible crop and A's control outside it. Behind A, C should only cover white space inside its crop. The two controls differ at 191 overlap points, 153 points where A shows through the crop, 205 uncovered white points and 102 points showing C beyond A. Every sample matched in both orders.

| Rendering | SHA-256 of PDF | SHA-256 of PPM |
| --- | --- | --- |
| A | `a848a57ec65a465cf73c60f92216bb3ca6588d9a3b9aeec128ec0e096f575fca` | `477035c2e45cf9bab514d5f9ede52f8055ddac3042b6a331749e9589fc667b8a` |
| C | `46018a92bf6261c9b90771c668a501533bc32d70ee9f9881e12a0d60422c5932` | `76cf0229372f04913e33a007ee6f6e564998a7b161f3589a0ed38613df38c5aa` |
| C clipped in front | `b82850ce8823df806ed834eb07dc4e02456fa6420b4eb9b3ad3d5b40c6641333` | `5a0c7fbead388962492e7ce25a462407020a422e3a8051e1688fe584b20fcc77` |
| C clipped behind | `d488e192aa38c7d2f971d7258b8a9314ea142e96f35f5658425af6a682c508c1` | `acead0d1fc05ab54651c74c0ce4ecaea922637cd81741f66665b4885385b7d67` |

This check covers the synthetic exported file with a local independent PDF renderer. Owner approval, broader native compatibility, performance and combined checks remain open. Imported artwork outside the managed JPEG format cannot be restacked or cropped.
