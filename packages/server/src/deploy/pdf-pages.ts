import { pagesMark, readFields, formDifferences, formSummary, formHints } from './pdf-forms.ts'
import { pages } from './pdf-rendition.ts'
import { readReviews, reviewHints, reviewMark, reviewSummary, reviewDifferences } from './pdf-reviews.ts'
import { drawingHints, drawingDifferences, drawingSummary, drawingMark, readDrawings } from './pdf-drawings.ts'
import { readMarkup, markupHints, markupDifferences, markupSummary } from './pdf-markup.ts'
import { readImages, imageSummary, imageDifferences, imageHints } from './pdf-images.ts'
import { runAddress, runMark, readImported, runSummary, runDifferences, runHints } from './pdf-imported.ts'
import { readStory, storySummary, storyDifferences } from './pdf-stories.ts'
import { arrangementSummary, arrangementDifferences, readPageIndex } from './pdf-arrangement.ts'
import { readLayers, layerSummary, layerDifferences } from './pdf-layers.ts'
import { readLinks, readNames, changedLinks, linkSummary } from './pdf-links.ts'
import { defineType, isRefusal, placeFrom, refuse, type Refusal, type Place } from '@office/core'
import type { FontBook } from '@office/draw'
import {
  restorePages,
  openPdf,
  openPdfSource,
  pdfCommands,
  insertPage,
  setBookmarks,
  type PdfSource,
  type Pdfium,
  pageManifest,
  pdfPageAt,
  pdfRender,
  pdfThumbnail,
  pdfSearch,
  searchAt,
} from '@office/pdf'
import { serve, type Served } from '../artifacts/open-file.ts'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
import { printOfContent } from '../store/together/transaction.ts'

function address(page: number) {
  return placeFrom('page ' + page)
}
function placeOf({ reader, managed }: PdfSource, place: string) {
  if (place.startsWith('r_')) return runAddress(reader, place)
  if (place.startsWith('p_')) {
    const index = managed?.targets.findIndex((id) => id === place) ?? -1
    return index < 0 ? undefined : address(index + 1)
  }
  if (place === 'pdf.fields' || (place.startsWith('f_') && reader.fields().some((f) => f.fieldId === place)))
    return placeFrom('pdf.fields')
  if (place === 'pdfPages' || place === 'pdf.pages') return placeFrom('pdf.pages')
  if (
    place === 'pdf.layers' ||
    place === 'pdfLayerConfiguration' ||
    reader.layers().some((layer) => layer.id === place)
  )
    return placeFrom('pdf.layers')
  if (place === 'pdfOutline' || place === 'pdf.bookmarks') return placeFrom('pdf.bookmarks')
  const markup = [...reader.annotations(), ...reader.markup()].find((item) => item.id === String(place))
  if (markup !== undefined) return address(markup.page)
  const image = reader.images().find((item) => item.id === String(place))
  if (image !== undefined) return address(image.page)
  const link = reader.pdfLinks().find((item) => item.id === place)
  if (link !== undefined) return address(link.page)
  const request = pdfPageAt(place)
  return isRefusal(request) || request.page > reader.count ? undefined : address(request.page)
}
function mark({ reader }: PdfSource, place: Place) {
  if (String(place).startsWith('pdf.reviews ')) return reviewMark(reader, String(place))
  if (String(place).startsWith('a_') || String(place).startsWith('pdf.annotations '))
    return drawingMark(reader, String(place))
  if (String(place).startsWith('k_'))
    return printOfContent(reader.markup().find((item) => item.id === String(place)) ?? null)
  if (String(place).startsWith('pdf.markup '))
    return printOfContent(reader.markup().filter((item) => 'pdf.markup ' + item.page === String(place)))
  if (String(place).startsWith('r_')) return runMark(reader, String(place))
  if (String(place).startsWith('p_'))
    return printOfContent(reader.textBoxes().find((item) => String(item.id) === String(place)) ?? null)
  if (String(place) === 'pdfPages') return pagesMark(reader)
  if (String(place) === 'pdfLayerConfiguration') return printOfContent(reader.layers())
  if (String(place).startsWith('g_')) {
    const layer = reader.layers().find((item) => item.id === String(place))
    return layer === undefined ? undefined : printOfContent(layer)
  }
  if (String(place) === 'pdfNames') return printOfContent(reader.namedDestinations())
  if (String(place) === 'pdfOutline' || String(place) === 'pdf.bookmarks') return printOfContent(reader.bookmarks())
  const image = reader.images().find((item) => item.id === String(place))
  if (image !== undefined) return printOfContent(image)
  const link = reader.pdfLinks().find((item) => item.id === String(place))
  if (link !== undefined) return printOfContent(link)
  const request = pdfPageAt(place)
  if (isRefusal(request)) return undefined
  const view = reader.navigate({ page: request.page, zoom: 1 })
  return isRefusal(view)
    ? undefined
    : printOfContent([view.id, view.frame, view.matrix, reader.images().filter((item) => item.page === request.page)])
}
function changedPages(
  { reader, pageOrder }: PdfSource,
  include: (id: string) => boolean,
  action: 'Inserted' | 'Removed',
) {
  return (pageOrder?.targets ?? []).flatMap((id, i) => {
    if (!include(id)) return []
    const page = reader.navigate({ page: i + 1, zoom: 1 })
    return isRefusal(page) ? [] : [{ place: address(i + 1), category: insertPage.name, detail: action + ' ' + page.id }]
  })
}
function searchPage(source: PdfSource, ask: ReadAsk, place: string): ReadPart | Refusal {
  if (ask.what !== 'object') return refuse('invalid', 'Use a PDF search request with object')
  const request = searchAt(place)
  if (isRefusal(request)) return request
  const matches = source.reader.search(request)
  if (isRefusal(matches)) return matches
  const start = Number(ask.after ?? 0)
  if (
    !Number.isSafeInteger(start) ||
    start < 0 ||
    (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= matches.length))
  )
    return refuse('invalid', 'Use a PDF search continuation')
  const end = Math.min(matches.length, start + ask.limit, start + Math.max(1, Math.floor(1000 / request.query.length)))
  const objects = [],
    marks = new Map<Place, string>()
  for (const { id, page, text, quads } of matches.slice(start, end)) {
    const view = source.reader.navigate({ page, zoom: 1 })
    if (isRefusal(view)) return view
    const at = address(page)
    const fingerprint = mark(source, at)
    if (fingerprint !== undefined) marks.set(at, fingerprint)
    objects.push({
      id,
      place: at,
      kind: 'match',
      pdf: {
        page,
        width: view.frame.width,
        height: view.frame.height,
        matrix: view.matrix,
        warnings: [],
        match: { text, quads },
      },
    })
  }
  return { objects, marks, ...(end < matches.length ? { next: String(end) } : {}) }
}
function bookmarks({ reader }: PdfSource, ask: ReadAsk): ReadPart | Refusal {
  if (ask.what !== 'object') return refuse('invalid', 'Read PDF bookmarks with object')
  const entries = reader.bookmarks()
  if (isRefusal(entries)) return entries
  const start = Number(ask.after ?? 0)
  if (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= entries.length))
    return refuse('invalid', 'Use a PDF bookmark continuation')
  const end = Math.min(entries.length, start + ask.limit, start + 64)
  const objects = []
  for (const { page, title, depth } of entries.slice(start, end)) {
    const view = reader.navigate({ page, zoom: 1 })
    if (isRefusal(view)) return view
    objects.push({
      id: view.id,
      place: address(page),
      kind: 'bookmark',
      pdf: {
        page,
        width: view.frame.width,
        height: view.frame.height,
        matrix: view.matrix,
        warnings: [],
        bookmark: { title, depth },
      },
    })
  }
  return {
    objects,
    marks: new Map([[placeFrom('pdfOutline'), printOfContent(entries)]]),
    ...(end < entries.length ? { next: String(end) } : {}),
  }
}
function read(source: PdfSource, ask: ReadAsk): ReadPart | Refusal {
  if (ask.find !== undefined || ask.duplicates !== undefined || ask.split !== undefined || ask.filterView !== undefined)
    return refuse('invalid', 'Use spreadsheet filters on a spreadsheet')
  if (ask.what === 'comments' || ask.what === 'trace')
    return refuse('unsupported', 'Read the PDF outline, a page object or a picture')
  if (ask.place?.startsWith('pdf.runs ') || ask.place?.startsWith('pdf.replace '))
    return readImported(source.reader, ask, ask.place)
  if (ask.place?.startsWith('pdf.reviews ')) return readReviews(source.reader, ask, ask.place)
  if (ask.place?.startsWith('pdf.annotations ')) return readDrawings(source.reader, ask, ask.place)
  if (ask.place?.startsWith('pdf.markup ')) return readMarkup(source.reader, ask, ask.place)
  if (ask.place?.startsWith('pdf.images ')) return readImages(source, ask, ask.place)
  if (ask.place?.startsWith('pdf.text ')) return readStory(source, ask, ask.place)
  if (ask.place === 'pdf.pages') return readPageIndex(source.reader, ask)
  if (ask.place === 'pdf.fields') return readFields(source.reader, ask)
  if (ask.place === 'pdf.layers') return readLayers(source.reader, ask)
  if (ask.place === 'pdf.destinations') return readNames(source.reader, ask)
  if (ask.place?.startsWith('pdf.links ')) return readLinks(source.reader, ask, ask.place)
  if (ask.place === 'pdf.bookmarks') return bookmarks(source, ask)
  if (ask.place?.startsWith('pdf.search ')) return searchPage(source, ask, ask.place)
  const { reader } = source
  const wanted = ask.place === undefined ? undefined : pdfPageAt(ask.place)
  if (isRefusal(wanted)) return wanted
  if (wanted !== undefined && wanted.page > reader.count) return refuse('invalid', 'Choose a page from the outline')
  const total = wanted === undefined ? reader.count : 1
  const start = Number(ask.after ?? 0)
  if (!Number.isSafeInteger(start) || start < 0 || start >= total)
    return refuse('invalid', 'Use a PDF outline continuation')
  const end = Math.min(total, start + ask.limit)
  const marks = new Map<Place, string>()
  const items = []
  for (let i = start; i < end; i++) {
    const page = wanted?.page ?? i + 1
    const place = address(page)
    const view = reader.navigate({ page, zoom: 1 })
    if (isRefusal(view)) return view
    marks.set(
      place,
      printOfContent([view.id, view.frame, view.matrix, reader.images().filter((item) => item.page === page)]),
    )
    items.push({ id: view.id, place, title: 'Page ' + page })
  }
  const more = { marks, ...(end < total ? { next: String(end) } : {}) }
  if (ask.what === 'outline') {
    const example = pdfRender({ page: 1 })
    if (isRefusal(example)) return example
    const search = pdfSearch({
      query: 'example',
      pageRange: { first: 1, last: reader.count },
      options: { caseSensitive: false },
    })
    if (isRefusal(search)) return search
    const preview = pdfThumbnail({ page: 1, size: 90 })
    if (isRefusal(preview)) return preview
    return {
      ...more,
      outline: items,
      notes: [
        'Find selectable text using pdf.search with query and optional pageRange and options. Read the match text and glyph quadrilaterals in displayed points, following next for more results. Add the file ID to ' +
          JSON.stringify(search),
        runHints,
        formHints,
        'Use object with place pdf.text 1 to inspect a blank page or an editable story and its line metrics. Editors can use setTextBox for text, setTextStyle for glyph ranges, and setTextBounds for position and fit. Supply the current revision. Use points from the visible top left.',
        'Use object with place pdf.layers for ordered layer IDs and names, independent view and print choices and lock status. Follow next. Editors can use setLayer with id, revision and view, print or order.',
        'Use object with place pdf.destinations for named PDF pages. Editors can setPdfLink with revision, page, region in PDF coordinates, optional existing id, and destination of kind page, named or web. For named links provide a name and optionally the page to define. A web address is only text.',
        'Use object with place pdf.links 1 for visible links on page 1. Follow next. Editors can setLinkTarget with link id, current revision and one-based target page.',
        'Read ordered bookmarks using object with place pdf.bookmarks. Follow next for all entries. Editors can use setBookmarks with the current revision and entries of title, one-based page and zero-based depth.',
        'Editors can download format pdf with pdfJob. Use action pdf.combine with name, revision, optional ordered pages from pdf.pages and files of id, revision and optional pages. Use pdf.split with name, revision, output pdf or zip and named partitions of name and distinct pages. Each file requires editor access. Read pdfOutput to trace each output page and check omitted links.',
        'Use bates with all or selected pdf.pages IDs, prefix, start and padding. Labels follow current page order and stay with their pages. Continue on the next file at start plus the selected count.',
        'Use watermark on the background or foreground of all or selected pdf.pages IDs, with opacity 0.01 to 1 and asset {text} or {image} from pictures. A null asset on all pages clears one layer.',
        'Use pageFurniture to set a header and footer on all pages or selected pdf.pages IDs. Use {page} for the current number and {pages} for the count. Clear both strings to remove.',
        'Editors can use pageBoxes with ids from pdf.pages, media and crop rectangles in left, bottom, right, top PDF coordinates and scale for points per user unit. Cropping does not redact content.',
        'Read object at pdf.pages before editing. Follow next for page IDs, orientation, crop and references. Editors can rotatePages with ids and absolute clockwise angle, movePages with ids and before or null, and deletePages with ids and destinationPolicy set to reject or an object with redirect set to a surviving page ID.',
        'Editors can use insertPage with after set to a page ID or null for the beginning. Supply size with integer width and height in points, and rotation of 0, 90, 180 or 270 degrees.',
        imageHints,
        markupHints,
        drawingHints,
        reviewHints,
        'Fetch a page object for managed image IDs and geometry. Editors can use imageRotation with object, absolute clockwise angle from -360 to 360 and origin center. Download the current PDF without a place to keep editable placements.',
        'Viewers can fetch pdf.render. For print preview set intent to print. Use a page number, optional scale (up to 16) and region (x, y, width, height in displayed points). Use object with the same place for dimensions, matrix and warnings. Add the file ID to ' +
          JSON.stringify(example),
        'Viewers can fetch pdf.thumbnails. Choose the page and the maximum long edge in pixels from 1 through 512. Use places for several selections. Add the file ID to ' +
          JSON.stringify(preview),
        'Editors can start a private pdf.navigate session. Use the current revision and add the file ID and change ID. Use inspect, poll or resume with the session ID. Supply the current sequence to set a new view, go back, go forward or close. To zoom around a point add both position in PDF coordinates and anchor in screen coordinates to view. ' +
          JSON.stringify({
            command: { action: 'pdf.navigate', step: 'start', revision: ask.revision ?? 0, view: { page: 1, zoom: 1 } },
          }),
      ],
    }
  }
  const text = items.map(({ id, place, title }) => ({ id, place, text: title, kind: 'page' }))
  if (ask.what === 'content') return { ...more, text }
  if (wanted === undefined) return { ...more, objects: text }
  const rendered = 'size' in wanted ? reader.thumbnail(wanted) : reader.render(wanted)
  if (isRefusal(rendered)) return rendered
  const {
    drawing: { width, height, notExact },
    matrix,
  } = rendered
  const pdf = {
    page: wanted.page,
    width,
    height,
    matrix,
    warnings: notExact,
    ...(rendered.images.length === 0 ? {} : { images: rendered.images }),
  }
  return { ...more, objects: text.map((item) => ({ ...item, place: ask.place ?? item.place, pdf })) }
}

export function pdfPages(fonts?: FontBook, pdfium?: Pdfium): Served<'pdf'> {
  const face = (bold: boolean) => fonts?.face({ family: 'Liberation Mono', bold, italic: false })
  const inspect = (bytes: Uint8Array) => openPdf(bytes, face(false), face(true), pdfium)
  const core = defineType<PdfSource, PdfSource>()({
    name: 'pdf',
    edits: pdfCommands,
    inverses: [restorePages],
    empty: () => {
      throw Error('Open an uploaded PDF')
    },
    open: (snapshot) => {
      const opened = openPdfSource(snapshot, face(false), face(true), pdfium)
      if (isRefusal(opened)) throw Error(opened.message)
      return opened
    },
    save: (source) => source.copy(),
    checkpoint: (source) => source.checkpoint(),
    overlaps: (_, a, b) => a === b,
    settle: () => undefined,
    putResults: () => undefined,
  })
  const provider = serve({
    name: 'pdf',
    core,
    common: pdfCommands.map((command) => command.name),
    read,
    pages,
    placeOf,
    shownAt: placeOf,
    marks: (source) => (place) => mark(source, place),
    searchEntries: () => [],
    differences: (before, after) => {
      const prior = new Set<string>(before.pageOrder?.targets)
      return [
        ...changedPages(after, (id) => !prior.has(id), 'Inserted'),
        ...formDifferences(before.reader, after.reader),
        ...arrangementDifferences(before.reader, after.reader),
        ...markupDifferences(before.reader, after.reader),
        ...drawingDifferences(before.reader, after.reader),
        ...reviewDifferences(before.reader, after.reader),
        ...imageDifferences(before.reader, after.reader),
        ...changedLinks(before, after),
        ...layerDifferences(before.reader, after.reader),
        ...storyDifferences(before.reader, after.reader),
        ...runDifferences(before.reader, after.reader),
        ...(printOfContent(before.reader.bookmarks()) === printOfContent(after.reader.bookmarks())
          ? []
          : [{ place: placeFrom('pdf.bookmarks'), category: setBookmarks.name, detail: 'Updated PDF bookmarks' }]),
      ]
    },
    changed: (source, recorded, { most }) => {
      const { reader } = source
      const written = new Set(recorded.touched.flatMap((t) => ('writes' in t ? [String(t.writes)] : [])))
      const inserted = new Set(
        recorded.touched.flatMap((t) => ('writes' in t && t.what === 'existence' ? [String(t.writes)] : [])),
      )
      const pages = changedPages(source, (id) => inserted.has(id), 'Inserted').map(({ place, detail }) => ({
        place,
        shownAt: place,
        text: detail,
        wrote: true as const,
      }))
      const changed = [
        ...formSummary(reader, recorded),
        ...arrangementSummary(recorded, reader.count),
        ...pages,
        ...markupSummary(reader, recorded),
        ...drawingSummary(reader, recorded),
        ...reviewSummary(reader, recorded),
        ...imageSummary(reader, written, recorded),
        ...storySummary(source, recorded),
        ...runSummary(reader, written),
        ...reader
          .layers()
          .filter((item) => written.has(item.id))
          .map(layerSummary),
        ...reader
          .pdfLinks()
          .filter((link) => written.has(link.id))
          .map(linkSummary),
      ]
      if (written.has('pdfOutline')) {
        const entries = reader.bookmarks()
        if (!isRefusal(entries))
          changed.push({
            place: placeFrom('pdfOutline'),
            shownAt: placeFrom('pdf.bookmarks'),
            text: entries.length + (entries.length === 1 ? ' bookmark' : ' bookmarks'),
            wrote: true,
          })
      }
      return {
        places: changed.slice(0, most),
        errors: [],
        notWritten: new Set<string>(),
        notes: changed.length > most ? ['More PDF objects changed'] : [],
      }
    },
    snapshotFor: (source) => source.copy(),
    pdfBates: (source) => source.furniture?.bates?.map((item) => item.label) ?? [],
    pdfViewport: ({ reader }, request) => reader.navigate(request),
    clientSnapshot: (source) => pageManifest(source.reader.count, source.reader.fields().length > 0),
    copy: (source) => source.copy(),
    guarded: () => [],
    withoutNumbers: () => [],
    changeFor: () => 'open it again',
  })
  return {
    ...provider,
    endings: ['pdf'],
    readOffice: (bytes, name) => {
      if (!name.toLowerCase().endsWith('.pdf')) return refuse('invalid', 'Choose a .pdf file')
      const reader = inspect(bytes)
      return isRefusal(reader) ? reader : { snapshot: bytes, notes: [] }
    },
  }
}
