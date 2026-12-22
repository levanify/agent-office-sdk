# EAN-13 entry

## RT-09

The optional scalar profile supports a barcode field with symbology ean13. Discover the field and exact symbology through the served table schema. Preserve all 13 digits as text, including leading zeros, in edits, read results, exact filtering, undo, retry and a reopened records file. Reject non-digits, incomplete values and invalid check digits without changing the record. Keep the contact-only profile closed to this field.

Allow manual entry, a keyboard scanner and local decoding of a single EAN-13 code from a PNG or JPEG selected by the user. Offer a rear camera on devices that support capture. Decode in the browser, show a candidate and let the user accept it before changing the pending value. Do not upload the image or include it in the record. Reject malformed pictures, files above 12 MiB, images above 16 megapixels and invalid or ambiguous codes. Keep the existing pending value after a refusal. A viewer cannot capture or edit.

Exercise the image path with synthetic image files and independent signed-in browser sessions. Check a second user sees the complete identifier after save. Compare installed SDK, HTTP and MCP discovery, permissions, normalized strings, refusals, revisions, undo, redo and independent reopen. Track a physical scanner and a separate device as unverified until a native trial is available.

## Focused verification

The scalar provider refused the submitted barcode column at 45c32af9. At 38570735 the opt-in provider accepts EAN-13 and reports its symbology. The contact-only provider still refuses the exported file. The scanner examines bounded horizontal and vertical samples and requires agreement across at least two lines. It supports clear, upright or quarter-turned single barcodes with quiet margins. Skew, blur, uneven illumination or small bars can require another photo or manual entry.

The browser decoded a synthetic PNG beginning with two zeros and a quarter-turned JPEG. A second signed-in browser session saw the exact stored text, undo and redo. The browser retained pending input after a truncated image, oversized dimensions, invalid check digit and multiple codes. The [integration comparison](evidence/rt-09-38570735-integration.json) contains 18 matched observations per client. The clean focused run passed 19 tests in 11 files with 296 assertions. Engine, browser and server types, lint and formatting passed.

No physical camera, scanner or separate physical device was used. These trials, integrated schema and source verification, release performance and native evidence remain on hold.
