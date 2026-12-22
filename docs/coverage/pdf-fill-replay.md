# Existing AcroForm answers and appearances

PD-36 and CMD-PDF-FILL have an isolated failure at `7d3d51e32eae7cf2a519eac44b4bf6938e16d6d1`. The classic two-page AcroForm document failed to expose fields. Build `9ac5c57779221e0c3e15c5114cbe199839645b57` opens that PDF, exposes a stable field identity, updates repeated answers with one operation and restores the original field and appearance objects on undo. It rejects writes to read-only controls, malformed ownership, embedded field actions and unsupported text. The client snapshot adds a single presence flag for documents with interactive fields. It carries no answers.

## Independent reader

Use formFile() from packages/pdf/src/file/fill.test.ts and formExample() from packages/checks/src/server/form-example.cases.ts. Open each as an editor with shelfContext(). Fill f_5g0R with After at revision zero. At revision one fill f_8g0R with West in the first PDF and High in the second. On the first document also set f_9g0R to true and f_10g0R to Small at revisions two and three. Save both drafts and reopen each with the SDK.

| Fixture | Original SHA-256 | Filled SHA-256 |
| --- | --- | --- |
| Existing shared appearance | `685d3983269225247bf5c8b35cad9b5ebd4128ee067179250019a3d9a4ff7939` | `7dbe92929168a1ab0f641c9e3721739af3759dc3b1ce84ada0fa937dbf1d4517` |
| New appearances, rotated second page | `d648b9b928089d619db8353170779c084dfbd200b787cf77bb1bb11127e94def` | `8f342eebb506360cb43dda3f1e596f12a3cf05f0086db33c7f12edb27aec542f` |

Poppler 25.07.0 identified all four files as AcroForms without JavaScript. Its layout text extraction showed After on both pages of both filled files. It retained the read-only values Before and Final. The editable choices changed from East to West and Medium to High. The second document retained its 90 degree rotation on page two.

Render each page separately with pdftoppm at 72 dpi using single-file grayscale mode. Compare the bytes after each P5 header. Use the widget rectangles as half-open intervals. For the upright pages convert the PDF y interval to image height minus top through image height minus bottom. For the clockwise page use PDF y for pixel x and PDF x for pixel y.

| File | Page | Changed grayscale samples |
| --- | --- | --- |
| First | 1 | Customer 246, Team 193, Agreed 87, Small 87, Large 86, Status 0 |
| First | 2 | Customer 246 |
| Second | 1 | Customer 295, Priority 269, Status 0 |
| Second | 2 | Customer 311 |

No samples outside these rectangles changed. On page one of the first file the read-only Status control initially used the same appearance object as both Customer widgets. Its pixels were identical after filling Customer. This local reader comparison does not qualify desktop interoperability or release performance.

## Other surfaces and limits

The installed SDK, HTTP and MCP matched 22 observations each, including operation discovery, paging, cross-organisation denial, read-only refusal, atomic rollback, stale edit rejection, retry, undo and redo, original download and server restart. The browser trial used a local announcement. It exercised a live editor and viewer, a disabled read-only control, a repeated text answer, undo and redo, and editor reload. Radio and checkbox appearance changes were verified in the file and independent reader trials.

The reader handles classic unencrypted files with named terminal fields, direct or indirect form dictionaries, merged widgets or one level of repeated children. Filling accepts single-line printable ASCII and Latin-1 letters and symbols supported by the appearance font. Imported buttons require normal on and off states. Existing page organisation restrictions still apply to forms. Files outside that boundary, including arbitrary nested field trees, password inputs, rich or multiline text, signature fields, XFA, embedded actions, unsupported scripts and text outside the font repertoire, are outside this result. Performance, production integration, native viewer trials, full release gates and owner approvals remain separate.
