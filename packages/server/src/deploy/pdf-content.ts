import { isRefusal, ownData, placeFrom, refuse, type PdfReply, type Recorded, type Refusal } from '@office/core'
import {
  addPagePicture,
  addPageText,
  editPagePictures,
  editPageText,
  replacePageText,
  type PdfReader,
  type PdfSource,
} from '@office/pdf'
import { Schema } from 'effect'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
import { printOfContent } from '../store/together/transaction.ts'

export const contentHints =
  'Use object with place pdf.content 1 for every line of text and every picture on page 1, with IDs, boxes in points from the visible top left, fonts, sizes and colors. Follow next. Editors can use editPageText with revision, page and lines of id plus text, font, size, color, bold, italic, x or y to rewrite, restyle or move lines, and an empty text to delete one. Lines with the same paragraph belong together: send paragraphs of lines plus text, width or align to rewrite them and wrap again. Use addPageText with page, x, y, width and text for new wrapped text. For a scan, add the words you recognise with invisible true, so that people can search and select them. Use replacePageText with query and replacement to replace words across pages. Use addPagePicture with page, box and an uploaded JPEG or PNG as asset. Use editPagePictures with page and pictures of id plus box, angle, crop, order, asset or remove. IDs change after an edit, so read the page again.'

type Page = NonNullable<ReturnType<NonNullable<PdfSource['content']>['read']>>

const lookOf = ({ text, box, font, size, color, bold, italic, angle }: Page['lines'][number]) => ({
  text,
  box: { ...box },
  font,
  size,
  color,
  bold,
  italic,
  angle,
})
const placeOf = ({ box, pixels, angle }: Page['pictures'][number]) => ({
  box: { ...box },
  pixels: { ...pixels },
  angle,
})

export function readContent({ reader, content }: PdfSource, ask: ReadAsk, place: string): ReadPart | Refusal {
  const page = Number(place.slice('pdf.content '.length))
  if (ask.what !== 'object' || !/^pdf\.content [1-9][0-9]*$/.test(place) || page > reader.count)
    return refuse('invalid', 'Use object with pdf.content and a page number')
  const found = content?.read(page)
  if (found === undefined)
    return refuse('unsupported', 'Use pdf.runs, pdf.text and pdf.images for the content of this PDF')
  const view = reader.navigate({ page, zoom: 1 })
  if (isRefusal(view)) return view
  const sheet = { page, width: view.frame.width, height: view.frame.height, matrix: view.matrix, warnings: [] }
  const items: { readonly id: string; readonly kind: string; readonly pdf: PdfReply }[] = [
    ...found.lines.map((line) => ({
      id: line.id,
      kind: 'line',
      pdf: { ...sheet, line: { ...lookOf(line), paragraph: line.paragraph } },
    })),
    ...found.pictures.map((picture) => ({
      id: picture.id,
      kind: 'picture',
      pdf: { ...sheet, picture: placeOf(picture) },
    })),
  ]
  const start = Number(ask.after ?? 0)
  if (
    !Number.isSafeInteger(start) ||
    start < 0 ||
    (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= items.length))
  )
    return refuse('invalid', 'Use the next PDF content cursor')
  const end = Math.min(start + ask.limit, items.length)
  return {
    objects: items.slice(start, end).map((item) => ({ ...item, place })),
    marks: new Map([[placeFrom('page ' + page), printOfContent(found)]]),
    ...(end < items.length ? { next: String(end) } : {}),
  }
}

const verbs: ReadonlyMap<string, string> = new Map([
  [editPageText.name, 'Changed text'],
  [addPageText.name, 'Added text'],
  [replacePageText.name, 'Replaced text'],
  [addPagePicture.name, 'Added a picture'],
  [editPagePictures.name, 'Changed pictures'],
])
const readChangedPages = ownData(Schema.Struct({ edits: Schema.Array(Schema.Struct({ page: Schema.String })) }))

export function contentSummary(reader: PdfReader, recorded: Recorded) {
  return recorded.edits.flatMap(({ edit, recorded: step }) => {
    const verb = verbs.get(edit)
    if (verb === undefined) return []
    const ids = new Set(readChangedPages(step).edits.map((item) => item.page))
    return Array.from({ length: reader.count }, (_, i) => i + 1).flatMap((page) => {
      const view = reader.navigate({ page, zoom: 1 })
      if (isRefusal(view) || !ids.has(view.id)) return []
      const at = placeFrom('page ' + page)
      return [{ place: at, shownAt: at, text: `${verb} on page ${page}`, wrote: true as const }]
    })
  })
}

export function contentDifferences(before: PdfSource, after: PdfSource) {
  const read = ({ reader, content }: PdfSource) =>
    content === undefined
      ? []
      : Array.from({ length: reader.count }, (_, i) => content.read(i + 1)).filter((page) => page !== undefined)
  const seen = ({ lines, pictures }: Page) => printOfContent([lines.map(lookOf), pictures.map(placeOf)])
  const old = new Map(read(before).map((page) => [page.page, seen(page)]))
  return read(after).flatMap((page, i) => {
    const was = old.get(page.page)
    return was === undefined || was === seen(page)
      ? []
      : [{ place: placeFrom('page ' + (i + 1)), category: editPageText.name, detail: 'Changed text or pictures' }]
  })
}
