import { isRefusal, ownData, placeFrom, refuse, type Recorded, type Refusal } from '@office/core'
import type { PdfReader, PdfAnnotation } from '@office/pdf'
import { Schema } from 'effect'
import { printOfContent } from '../store/together/transaction.ts'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
export const drawingHints =
  'Use object with pdf.annotations 1 for the ink and visual stamps on page 1. Follow next. Editors can use ink with paths of x, y and pressure from zero to one, and stroke with color and width. Use stamp with template DRAFT, PAID or RECEIVED, an explicit calendar date and box. This is visual only, never a signature. Supply revision and page with points from the top left. Give the existing id to revise an annotation.'
export function drawingMark(reader: PdfReader, place: string) {
  const items = reader.annotations()
  return printOfContent(
    place.startsWith('a_')
      ? (items.find((item) => item.id === place) ?? null)
      : items.filter((item) => 'pdf.annotations ' + item.page === place),
  )
}
export function readDrawings(reader: PdfReader, ask: ReadAsk, place: string): ReadPart | Refusal {
  const page = Number(place.slice('pdf.annotations '.length))
  if (ask.what !== 'object' || !/^pdf\.annotations [1-9][0-9]*$/.test(place) || page > reader.count)
    return refuse('invalid', 'Choose a PDF page such as pdf.annotations 1')
  const items = reader.annotations().filter((item) => item.page === page)
  const start = Number(ask.after ?? 0)
  if (
    !Number.isSafeInteger(start) ||
    start < 0 ||
    (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= items.length))
  )
    return refuse('invalid', 'Use the next PDF annotation cursor')
  const view = reader.navigate({ page, zoom: 1 })
  if (isRefusal(view)) return view
  const end = Math.min(items.length, start + ask.limit, start + 2)
  return {
    objects: items.slice(start, end).map(({ id, page, ...annotation }) => ({
      id,
      place,
      kind: 'annotation',
      pdf: { page, width: view.frame.width, height: view.frame.height, matrix: view.matrix, warnings: [], annotation },
    })),
    marks: new Map([[placeFrom(place), printOfContent(items)]]),
    ...(end < items.length ? { next: String(end) } : {}),
  }
}
const readEvent = ownData(
  Schema.Struct({
    id: Schema.String,
    target: Schema.String,
    after: Schema.NullOr(Schema.Struct({ kind: Schema.String })),
  }),
)
export function drawingSummary(reader: PdfReader, recorded: Recorded) {
  return recorded.edits.flatMap((entry) => {
    if (entry.edit !== 'ink' && entry.edit !== 'stamp') return []
    const { id, target, after } = readEvent(entry.recorded)
    const page = reader.annotations().find((item) => item.id === id)?.page
    return [
      {
        place: placeFrom(id),
        shownAt: placeFrom(page === undefined ? target : 'page ' + page),
        wrote: true as const,
        text: (after === null ? 'Removed ' : 'Saved ') + entry.edit,
      },
    ]
  })
}
function detail(item: PdfAnnotation, verb: string) {
  return { place: placeFrom('page ' + item.page), category: item.kind, detail: verb + ' ' + item.kind + ' ' + item.id }
}
export function drawingDifferences(before: PdfReader, after: PdfReader) {
  const old = new Map(before.annotations().map((item) => [item.id, item]))
  const changes = []
  for (const item of after.annotations()) {
    const prior = old.get(item.id)
    if (JSON.stringify(prior) !== JSON.stringify(item))
      changes.push(detail(item, prior === undefined ? 'Applied' : 'Changed'))
    old.delete(item.id)
  }
  return [...changes, ...[...old.values()].map((item) => detail(item, 'Removed'))]
}
