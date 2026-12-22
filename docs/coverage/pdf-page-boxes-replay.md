# Independent PDF box comparison

Build `5fa9c96ac89a8d392511a79833cc67caf4310ed6` implements PD-25 and CMD-PDF-PAGE-BOXES. At `efcf9051302d3fcc86e059954107297d149c036a` the standalone draft lacked the pageBoxes method. The same test now reopens the changed file, checks drawing coordinates, exercises retry and a stale edit and verifies byte-exact restoration through undo and redo.

The editor test used a local announcement for the new command. It checked an invalid preview, a valid crop applied with the keyboard, live updates in a separate viewer, reload, and undo. The service suite compared 24 observations per installed SDK, HTTP and MCP client. It also checked rejection of an image-clipping crop without a partial write.

## Reproduce the independent check

Use `openPdf` on each synthetic fixture below. Open an editor draft, select page ID `3 0 R` at revision zero, and supply the media, crop and scale values below to `pageBoxes`. Save each document and inspect both pages using Poppler pdfinfo 25.07.0 with `-f 1 -l 2 -box`. Both files contained two pages. The first page remained rotated 90 degrees and the second remained upright. The independent reader reported these rectangles in PDF units.

| Fixture and page | Media | Crop | Requested scale |
| --- | --- | --- | --- |
| physical-page.cases.ts, pageBytes(2, false, true, true), first | 0 0 180 120 | 10 20 100 60 | 1.5 |
| Same file, second | 0 0 200 100 | 0 0 200 100 | Unchanged |
| placed-pdf.cases.ts, placedPdf(), first | 0 0 200 120 | 20 20 180 110 | 1 |
| Same file, second | 0 0 220 140 | 0 0 200 100 | Unchanged |

The output SHA-256 values were `7153317323ce9e8e038e5d3a5ecae028394314c10b4229048135328b57f000bf` and `4e7e56724d1780b41cbe13af151d49652a1773b8cee8bf1677e5e7a0818fdbd1`, respectively.

Poppler verified box coordinates and orientation only. The SDK renderer checked the first file's scaled 60 × 135 point drawing. Editable objects require integer coordinates and unit scale. Cropping hides content and cannot redact it. Wider renderer interoperability, performance, the combined build, command registration and owner approval remain separate qualifications.
