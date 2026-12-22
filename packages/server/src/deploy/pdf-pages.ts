import { defineType, isRefusal, placeFrom, refuse, type Refusal, type Place } from '@office/core'
import type { FontBook, Pages } from '@office/draw'
import { openPdf, pageManifest, pdfPageAt, pdfRender, pdfThumbnail, type PdfReader, type Rendition } from '@office/pdf'
import { serve, type Served } from '../artifacts/open-file.ts'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
import { printOfContent } from '../store/together/transaction.ts'

interface Source {
  readonly reader: PdfReader
  readonly copy: () => Uint8Array
}
function selected(reader: PdfReader, place: string | undefined): Rendition | Refusal {
  if (place === undefined && reader.count !== 1) return refuse('invalid', 'Choose a PDF page from the outline')
  const request = pdfPageAt(place ?? 'page 1')
  if (isRefusal(request)) return request
  if (!('size' in request)) return reader.render(request)
  const rendered = reader.thumbnail(request)
  if (isRefusal(rendered)) return rendered
  const { drawing } = rendered
  return {
    ...rendered,
    drawing: {
      ...drawing,
      width: drawing.width / 2,
      height: drawing.height / 2,
      instructions: [{ kind: 'group', matrix: [0.5, 0, 0, 0.5, 0, 0], inside: drawing.instructions }],
    },
  }
}
function address(page: number) {
  return placeFrom('page ' + page)
}
function placeOf({ reader }: Source, place: string) {
  const request = pdfPageAt(place)
  return isRefusal(request) || request.page > reader.count ? undefined : address(request.page)
}
function mark({ reader }: Source, place: Place) {
  const request = pdfPageAt(place)
  if (isRefusal(request)) return undefined
  const view = reader.navigate({ page: request.page, zoom: 1 })
  return isRefusal(view) ? undefined : printOfContent([view.id, view.frame, view.matrix])
}
function read(source: Source, ask: ReadAsk): ReadPart | Refusal {
  if (ask.find !== undefined || ask.duplicates !== undefined || ask.split !== undefined || ask.filterView !== undefined)
    return refuse('invalid', 'Use spreadsheet filters on a spreadsheet')
  if (ask.what === 'comments' || ask.what === 'trace')
    return refuse('unsupported', 'Read the PDF outline, a page object or a picture')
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
    marks.set(place, printOfContent([view.id, view.frame, view.matrix]))
    items.push({ id: view.id, place, title: 'Page ' + page })
  }
  const more = { marks, ...(end < total ? { next: String(end) } : {}) }
  if (ask.what === 'outline') {
    const example = pdfRender({ page: 1 })
    if (isRefusal(example)) return example
    const preview = pdfThumbnail({ page: 1, size: 90 })
    if (isRefusal(preview)) return preview
    return {
      ...more,
      outline: items,
      notes: [
        'Viewers can fetch pdf.render. Use a page number, optional scale (up to 16) and region (x, y, width, height in displayed points). Use object with the same place for dimensions, matrix and warnings. Add the file ID to ' +
          JSON.stringify(example),
        'Viewers can fetch pdf.thumbnails. Choose the page and the maximum long edge in pixels from 1 through 512. Use places for several selections. Add the file ID to ' +
          JSON.stringify(preview),
        'Editors can start a private pdf.navigate session. Use the current revision and add the file ID and change ID. Use inspect, poll or resume with the session ID. Supply the current sequence to set a new view, go back, go forward or close. To zoom around a point add both position in PDF coordinates and anchor in screen coordinates to view. ' +
          JSON.stringify({
            command: { action: 'pdf.navigate', step: 'start', revision: 0, view: { page: 1, zoom: 1 } },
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
  const pdf = { page: wanted.page, width, height, matrix, warnings: notExact }
  return { ...more, objects: text.map((item) => ({ ...item, place: ask.place ?? item.place, pdf })) }
}

function pages({ reader }: Source, place: string | undefined): Pages | Refusal {
  const rendered = selected(reader, place)
  if (isRefusal(rendered)) return rendered
  return {
    count: 1,
    page: (index) => (index === 0 ? rendered.drawing : undefined),
    media: (key) => rendered.media.get(key),
  }
}

export function pdfPages(fonts?: FontBook): Served<'pdf'> {
  const face = (bold: boolean) => fonts?.face({ family: 'Liberation Mono', bold, italic: false })
  const inspect = (bytes: Uint8Array) => openPdf(bytes, face(false), face(true))
  const core = defineType<Source, Source>()({
    name: 'pdf',
    edits: [],
    inverses: [],
    empty: () => {
      throw Error('Open an uploaded PDF')
    },
    open: (snapshot) => {
      const bytes = new Uint8Array(snapshot)
      const reader = inspect(bytes)
      if (isRefusal(reader)) throw Error(reader.message)
      return { reader, copy: () => bytes.slice() }
    },
    save: (source) => source.copy(),
    overlaps: (_, a, b) => a === b,
    settle: () => undefined,
    putResults: () => undefined,
  })
  const provider = serve({
    name: 'pdf',
    core,
    common: [],
    read,
    pages,
    placeOf,
    shownAt: placeOf,
    marks: (source) => (place) => mark(source, place),
    searchEntries: () => [],
    differences: () => [],
    changed: () => ({ places: [], errors: [], notWritten: new Set<string>(), notes: [] }),
    snapshotFor: (source) => source.copy(),
    pdfViewport: ({ reader }, request) => reader.navigate(request),
    clientSnapshot: (source) => pageManifest(source.reader.count),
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
