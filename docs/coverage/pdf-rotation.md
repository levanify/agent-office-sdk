# PD-16 and CMD-PDF-IMAGE-ROTATION

Editors and owners can select a placed PDF picture and set its absolute clockwise angle around its center. The placement belongs to one page. Other placements can share the JPEG and must stay unchanged. Ordinary page art without a managed placement stays read-only.

Use `imageRotation` with a managed object ID, finite degrees from −360 to 360, and origin `center`. Normalize equivalent turns into [0, 360) at six decimal places. Keep the box and JPEG. Compose the placement with the page rotation, crop and requested view. Reject missing targets, invalid input, stale writes to the same target and turns that would clip the image. Refusals leave the file and history intact.

The public reader exposes displayed placement geometry and hit testing. Clicks inside the rotated rectangle select the topmost image. A click in a former corner outside the rectangle clears selection. The editor also provides a keyboard selection and an angle control. A viewer can see the page and cannot submit a rotation. Web snapshots keep only the page count. A page object describes placements by ID, local angle and the six coefficients mapping a unit square into displayed points. It omits JPEG data, upload handles and source objects.

Compare installed client, HTTP and MCP using a synthetic upload and the published edit contract. Exercise command discovery, revision and targeted conflicts, identical retries, undo and reopening after restart. Reject cross-tenant access and writes on hosts without the PDF provider. Preserve existing download restrictions. A permitted editor can download the whole saved PDF, reopen its placements and separately obtain the unchanged original. A viewer can render a selected page without receiving the editable source.

Use independent literal geometry and PDF stream assertions in addition to reopening with the public reader. Verify the center, basis vectors, rendered change and hit targets on a rotated page and a normal page. Keep native reader verification, performance qualification and release approval independent.
