import { isRefusal, ownData, placeFrom, refuse, type Recorded, type Refusal } from '@office/core'
import { type PdfReader, type PdfMarkup, highlight, underline, strike } from '@office/pdf'
import { Schema } from 'effect'
import { printOfContent } from '../store/together/transaction.ts'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'

export const markupHints =
  'Read pdf.markup 1 with object for saved annotations on page 1. Follow next. Editors use highlight, underline or strike with revision, page and quads from one current search match, or letters of start and count from pdf.letters 1, whose rows give the text and count of letters before each row. Use removeAnnotation with revision and id to take a mark, drawing or stamp away. Set color like #FFFF00 for highlight. For the others set style to color and thickness from 0.25 to 4 points.'
export function readMarkup(reader: PdfReader, ask: ReadAsk, place: string): ReadPart | Refusal {
  const page = Number(place.slice('pdf.markup '.length))
  if (ask.what !== 'object' || !/^pdf\.markup [1-9][0-9]*$/.test(place) || page > reader.count)
    return refuse('invalid', 'Choose a PDF page such as pdf.markup 1')
  const items = reader.markup().filter((item) => item.page === page)
  const start = Number(ask.after ?? 0)
  if (
    !Number.isSafeInteger(start) ||
    start < 0 ||
    (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= items.length))
  )
    return refuse('invalid', 'Use the next PDF markup cursor')
  const view = reader.navigate({ page, zoom: 1 })
  if (isRefusal(view)) return view
  const end = Math.min(items.length, start + ask.limit, start + 24)
  return {
    objects: items.slice(start, end).map(({ id, page, ...markup }) => ({
      id,
      place,
      kind: 'annotation',
      pdf: { page, width: view.frame.width, height: view.frame.height, matrix: view.matrix, warnings: [], markup },
    })),
    marks: new Map([[placeFrom(place), printOfContent(items)]]),
    ...(end < items.length ? { next: String(end) } : {}),
  }
}
const readEvent = ownData(
  Schema.Struct({
    mark: Schema.Struct({
      id: Schema.String,
      kind: Schema.Literals(['highlight', 'underline', 'strike']),
      target: Schema.String,
    }),
    after: Schema.Boolean,
  }),
)
export function markupSummary(reader: PdfReader, recorded: Recorded) {
  return recorded.edits.flatMap((entry) => {
    if (entry.edit !== highlight.name && entry.edit !== underline.name && entry.edit !== strike.name) return []
    const { mark, after } = readEvent(entry.recorded)
    const page = reader.markup().find((item) => item.id === mark.id)?.page
    return [
      {
        place: placeFrom(mark.id),
        shownAt: placeFrom(page === undefined ? mark.target : 'page ' + page),
        wrote: true as const,
        text: (after ? 'Applied ' : 'Removed ') + mark.kind,
      },
    ]
  })
}
function detail(item: PdfMarkup, verb: string) {
  return {
    place: placeFrom('page ' + item.page),
    category: item.kind,
    detail: verb + ' ' + item.kind + ' across ' + item.quads.length + ' glyphs',
  }
}
export function markupDifferences(before: PdfReader, after: PdfReader) {
  const old = new Map(before.markup().map((item) => [item.id, item]))
  const changes = []
  for (const item of after.markup()) {
    const prior = old.get(item.id)
    if (JSON.stringify(prior) !== JSON.stringify(item))
      changes.push(detail(item, prior === undefined ? 'Applied' : 'Changed'))
    old.delete(item.id)
  }
  return [...changes, ...[...old.values()].map((item) => detail(item, 'Removed'))]
}
