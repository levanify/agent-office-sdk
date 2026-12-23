# PDF field design comparison

PD-37 and CMD-PDF-FORM-FIELD share the isolated test at `e2946fed997b622013f64b4e27dd69adcfb752bc`. The original PDF editor draft lacked formField. The file case now creates repeated text, checkbox, choice and radio fields, preserves an existing link, fills every field, checks appearances and undoes the operations to the original bytes. Build `2877203abaff78e6377f7ab70a2b15deab54705d` also retains the existing AcroForm and split job cases.

## Reader comparison

Open placedPdf() from packages/checks/src/server/placed-pdf.cases.ts with shelfContext(). At revision zero add Name as a text field on pages 3 0 R and 4 0 R at the rectangles below. At revision one add Consent as a checkbox on 3 0 R before the fieldId returned for Name. Save this blank form. At revision two fill Name with Taylor and save the answered form. Both pages retain their picture placements.

Use Poppler 25.07.0 to open each PDF independently. Read each page's getFormWidgets() in order. For every FormWidget read its field's fully qualified name and its rectangle. The blank and answered files had the same results.

| Page | Position | Name | Left | Bottom | Right | Top |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | 1 | Consent | 20 | 24 | 40 | 44 |
| 1 | 2 | Name | 20 | 94 | 170 | 114 |
| 2 | 1 | Name | 20 | 8 | 170 | 28 |

PDF metadata retained page one at 90 degrees and page two upright. Neither output contained JavaScript. Layout-preserving extraction showed Taylor on both pages of the answered PDF.

Use pdftoppm in crop box, 72 dpi, grayscale mode on each page and compare the P5 sample bytes in the source, blank and answered files. On page one, use PDF y minus 20 for pixel x and PDF x minus 10 for pixel y. On the upright page use PDF x for pixel x and page height minus PDF y for pixel y. Use half-open rectangles. Creating the fields changed 72 samples in Consent and 332 in each Name rectangle. Answering changed 190 samples on the rotated page and 196 on page two. Both comparisons had zero changed samples outside the affected widgets.

| File | SHA-256 |
| --- | --- |
| Original | `753eb3695e25058f9adf92f0f07f3a48c81e3ac2def52f6f7fa9933ef227c0f9` |
| Blank form | `cc4721bb970ea6c29c5363416d33a84f12d24bbd3f1494bcc0000804efcab7e2` |
| Answered | `fcfff6a7178b0df510f305d3659503e3ec04e883492d8489f1a9f8d18a894b7c` |

## Integration and limits

The installed SDK, HTTP and MCP matched 20 authoring observations apiece, including creation, retry, duplicate name and geometry checks, cross-organisation isolation, viewer denial, stale edits, rollback, undo, redo, download and restart. The browser trial used local announcements. Its initial selection timed out looking up a wrapping label by exact text. The trial at `bd9764480` selects by exact accessible combobox name. Pressing Tab moved focus from Consent to Name in the editor before and after reload. The viewer saw Taylor live in a disabled control and had no Add field action.

Authoring supports insertion in annotation order. A conflicting explicit tab policy is refused. Reader inspection covers the saved order, appearance and values. Native desktop focus behavior, device and visual qualification, full regression gates, performance and owner approvals remain independent.
