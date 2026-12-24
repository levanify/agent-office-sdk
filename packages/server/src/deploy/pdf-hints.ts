import { isRefusal, type Refusal } from '@office/core'
import { pdfRender, pdfSearch, pdfThumbnail, type PdfSource } from '@office/pdf'
import { contentHints } from './pdf-content.ts'
import { drawingHints } from './pdf-drawings.ts'
import { formHints } from './pdf-forms.ts'
import { imageHints } from './pdf-images.ts'
import { runHints } from './pdf-imported.ts'
import { markupHints } from './pdf-markup.ts'
import { reviewHints } from './pdf-reviews.ts'

const simpleFileHints: readonly string[] = [
  runHints,
  'Use object with place pdf.text 1 to inspect a blank page or an editable story and its line metrics. Editors can use setTextBox for text, setTextStyle for glyph ranges, and setTextBounds for position and fit. Supply the current revision. Use points from the visible top left.',
  'Use object with place pdf.layers for ordered layer IDs and names, independent view and print choices and lock status. Follow next. Editors can use setLayer with id, revision and view, print or order.',
  'Use bates with all or selected pdf.pages IDs, prefix, start and padding. Labels follow current page order and stay with their pages. Continue on the next file at start plus the selected count.',
  'Use watermark on the background or foreground of all or selected pdf.pages IDs, with opacity 0.01 to 1 and asset {text} or {image} from pictures. A null asset on all pages clears one layer.',
  'Use pageFurniture to set a header and footer on all pages or selected pdf.pages IDs. Use {page} for the current number and {pages} for the count. Clear both strings to remove.',
  imageHints,
  'Fetch a page object for managed image IDs and geometry. Editors can use imageRotation with object, absolute clockwise angle from -360 to 360 and origin center. Download the current PDF without a place to keep editable placements.',
]

export function readingHints(source: PdfSource, revision: number): readonly string[] | Refusal {
  const example = pdfRender({ page: 1 })
  if (isRefusal(example)) return example
  const search = pdfSearch({
    query: 'example',
    pageRange: { first: 1, last: source.reader.count },
    options: { caseSensitive: false },
  })
  if (isRefusal(search)) return search
  const preview = pdfThumbnail({ page: 1, size: 90 })
  if (isRefusal(preview)) return preview
  return [
    ...(source.content === undefined ? simpleFileHints : [contentHints]),
    'Find selectable text using pdf.search with query and optional pageRange and options. Read the match text and glyph quadrilaterals in displayed points, following next for more results. Add the file ID to ' +
      JSON.stringify(search),
    formHints,
    'Use object with place pdf.destinations for named PDF pages. Editors can setPdfLink with revision, page, region in PDF coordinates, optional existing id, and destination of kind page, named or web. For named links provide a name and optionally the page to define. A web address is only text.',
    'Use object with place pdf.links 1 for visible links on page 1. Follow next. Editors can setLinkTarget with link id, current revision and one-based target page.',
    'Read ordered bookmarks using object with place pdf.bookmarks. Follow next for all entries. Editors can use setBookmarks with the current revision and entries of title, one-based page and zero-based depth.',
    'Editors can download format pdf with pdfJob. Use action pdf.combine with name, revision, optional ordered pages from pdf.pages and files of id, revision and optional pages. Use pdf.split with name, revision, output pdf or zip and named partitions of name and distinct pages. Each file requires editor access. Read pdfOutput to trace each output page and check omitted links.',
    'Editors can use pageBoxes with ids from pdf.pages, media and crop rectangles in left, bottom, right, top PDF coordinates and scale for points per user unit. Cropping does not redact content.',
    'Read object at pdf.pages before editing. Follow next for page IDs, orientation, crop and references. Editors can rotatePages with ids and absolute clockwise angle, movePages with ids and before or null, and deletePages with ids and destinationPolicy set to reject or an object with redirect set to a surviving page ID.',
    'Editors can use insertPage with after set to a page ID or null for the beginning. Supply size with integer width and height in points, and rotation of 0, 90, 180 or 270 degrees.',
    markupHints,
    drawingHints,
    reviewHints,
    'Viewers can fetch pdf.render. For print preview set intent to print. Use a page number, optional scale (up to 16) and region (x, y, width, height in displayed points). Use object with the same place for dimensions, matrix and warnings. Add the file ID to ' +
      JSON.stringify(example),
    'Viewers can fetch pdf.thumbnails. Choose the page and the maximum long edge in pixels from 1 through 512. Use places for several selections. Add the file ID to ' +
      JSON.stringify(preview),
    'Editors can start a private pdf.navigate session. Use the current revision and add the file ID and change ID. Use inspect, poll or resume with the session ID. Supply the current sequence to set a new view, go back, go forward or close. To zoom around a point add both position in PDF coordinates and anchor in screen coordinates to view. ' +
      JSON.stringify({
        command: { action: 'pdf.navigate', step: 'start', revision: revision, view: { page: 1, zoom: 1 } },
      }),
  ]
}
