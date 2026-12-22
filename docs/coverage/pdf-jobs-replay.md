# PDF combination and splitting verification

Build `f0d739c24b69bd538fccd5899c2cfbd68dc249a0` covers PD-23 and PD-24. The first standalone method assertions at `49f314f5` and their repetitions after a static type correction at `987852a0aa2bac82e0fe552350fb37ad64068154` reported missing `combine` and `split` methods. The method tests changed type declarations after the first failure, so the historical gate excludes these method failures from the formal proof. Both IDs instead use the unchanged editor case from `65cd239e1390a4bc64d7f2957014c7b6286e3e5a`. The first service run rejected `pdfJob` and the first browser run found no editor button. Preview then exposed that DNS-only URL validation rejected local server addresses. The editor now accepts both HTTP and HTTPS URLs, including loopback addresses.

The service cases measured 21 observations on each of the installed SDK, HTTP and MCP. The deployed worker case also checks revocation and deletion, including loss of editor access on a secondary source. It retains the viewer requirement to choose a page for a rendered copy. The browser downloaded both a combined PDF and a ZIP and read the page orientation from each output. Inputs stayed at their original revision.

## Independent reader

Combine the first page of `placedPdf()` in `packages/checks/src/server/placed-pdf.cases.ts` and both pages of `pageBytes(1, true, true, true)` in `packages/pdf/src/file/physical-page.cases.ts`. Open the result and pass the first two IDs from `pageIndex()` to `pdf.split` as separate one-page partitions. Poppler pdfinfo 25.07.0 with `-box` read all three synthetic files. Its reported media and crop coordinates, in PDF order, matched these expectations.

| Page | Media | Crop | Clockwise degrees |
| --- | --- | --- | --- |
| Combined 1 and first split | 0 0 220 140 | 10 20 210 120 | 90 |
| Combined 2 and second split | 0 0 200 100 | 10 20 110 70 | 90 |
| Combined 3 | 0 0 200 100 | 0 0 200 100 | 0 |

| File | SHA-256 |
| --- | --- |
| Combined | ff15dfc7252f6e0f0190d71296805766a24b7d281be515f60e07c93a27da9eb7 |
| First split | 4b0e58f8f380762dd7bb40d5d0414ebe4ab6b1a932f21545db643299791289e0 |
| Second split | 306ee40aa3ea66fb76bb8bcba9ad90cd2c5a1a4ad0e6772d2bb2c0381ba39b8e |

## Remaining limits

The PDF reader supports a bounded subset. File jobs reject unsupported catalogs, active content, signatures, visible or interactive widgets, and optional content groups. Remapping fields is limited to hidden read-only plain text widgets. The reader trial covers page geometry only. Broader forms and interoperability, security and performance qualification, external reader review, central action registration and combined verification remain open.
