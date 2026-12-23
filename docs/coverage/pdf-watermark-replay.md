# PDF watermark comparison

PD-27 and CMD-PDF-WATERMARK have two retained pre-implementation failures. Both isolated tests at `8dec06b14` and `45d3c0afb` found no watermark method. The repeated case corrected literal PDF string matching and included the managed-image option in the input type. The implementation at `89cc38fbb` passed the corrected file case. A service trial then rejected a second layer alongside running text. The combined metadata exceeded 200 characters, the parser's bound for one PDF string.

The separate test at `b86574d2f` reproduced the same refusal with full-length running text, before applying a watermark. Build `715ef6275d4bb28a6e7a6638d7c5e262aac11ac9` writes larger metadata in bounded chunks and verifies canonical reconstruction. Small settings still use the original single string. The existing reader limits are unchanged. Full-length headers, two layers and moving the selected page now pass together. The earlier running text cases remain linked to their own first failures.

## Independent reads

Open two synthetic fixtures, `pageBytes(2, true, true, true)` and `placedPdf()`. In each editor draft, at revision zero, set the background for all pages to `DRAFT` at 0.2 opacity. At revision one set the foreground on page reference `3 0 R` to 0.55 opacity using label `REVIEW` for the text file and managed picture `i_B` for the second file. Save both and open each with the SDK. Both files report background and foreground on the first page and background alone on the second.

Poppler 25.07.0 read each file using pdfinfo, pdftotext with layout preservation and pdfimages in list mode. Both had a first page rotated 90 degrees and an upright second page. Each yielded DRAFT on both pages. The text fixture also yielded the original AB and REVIEW on page one. The picture fixture listed two uses of the 12 × 16 JPEG on page one and one on page two, all from object 7. The output SHA-256 digests were `aed158e27849ac6bb66493f87bc61d915ae0edfe2c83b7fa8bd60642b655ee5d` for text and `a7863a278ef5cec1629edc16d66e1d1421532324246d5b240d974870a0e30934` for pictures.

## Other checks and limits

The installed SDK, HTTP and MCP each matched 26 watermark and 23 running-text observations, including missing asset, mixed rollback, permission, retry, undo and restart. Two browser sessions exercised text preview, apply, changed opacity, viewer refresh, reload, removal and undo. The browser trial used a local announcement and did not exercise the picture picker. The picture option uses the full JPEG of an existing managed placement. Source cropping is not redaction. The browser warns when selecting a picture. Independent extraction and image counts do not qualify pixel rendering or native viewer behavior. External verification, performance, merged checks, central command registration and owner approval remain separate.
