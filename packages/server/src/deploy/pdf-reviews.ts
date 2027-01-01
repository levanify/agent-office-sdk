import { isRefusal, ownData, placeFrom, refuse, type Recorded, type Refusal } from '@office/core'
import type { PdfReader } from '@office/pdf'
import { Schema } from 'effect'
import { printOfContent } from '../store/together/transaction.ts'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'

export const reviewHints =
  'Fetch object with pdf.reviews 1 for page one, then follow next. Read annotation and state. Commenters use replyAnnotation with revision, annotation and reply. Editors can use reviewAnnotation with revision, annotation, a different state (open, accepted, rejected or resolved) and an optional reply. Revert a decision by selecting its former state. Imported authors are unverified.'
function threads(reader: PdfReader, place: string) {
  return reader.reviews().filter((thread) => 'pdf.reviews ' + thread.page === place)
}
export function reviewMark(reader: PdfReader, place: string) {
  return printOfContent(threads(reader, place))
}
export function readReviews(reader: PdfReader, ask: ReadAsk, place: string): ReadPart | Refusal {
  const page = Number(place.slice('pdf.reviews '.length))
  if (ask.what !== 'object' || !/^pdf\.reviews [1-9][0-9]*$/.test(place) || page > reader.count)
    return refuse('invalid', 'Choose a review page such as pdf.reviews 1')
  const items = threads(reader, place)
  const start = Number(ask.after ?? 0)
  if (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= items.length))
    return refuse('invalid', 'Use the next review cursor')
  const view = reader.navigate({ page, zoom: 1 })
  if (isRefusal(view)) return view
  const end = Math.min(items.length, start + ask.limit, start + 4)
  return {
    objects: items.slice(start, end).map(({ page, ...review }) => ({
      id: review.thread,
      place,
      kind: 'review',
      pdf: { page, width: view.frame.width, height: view.frame.height, matrix: view.matrix, warnings: [], review },
    })),
    marks: new Map([[placeFrom(place), printOfContent(items)]]),
    ...(end < items.length ? { next: String(end) } : {}),
  }
}
const readEvent = ownData(
  Schema.Struct({ entry: Schema.Struct({ annotation: Schema.String }), adding: Schema.Boolean }),
)
export function reviewSummary(reader: PdfReader, recorded: Recorded) {
  const items = new Map(reader.reviews().map((item) => [item.annotation, item.page]))
  return recorded.edits.flatMap(({ edit, recorded }) => {
    if (edit !== 'replyAnnotation' && edit !== 'reviewAnnotation') return []
    const { entry, adding } = readEvent(recorded)
    const page = items.get(entry.annotation)
    return [
      {
        place: placeFrom(entry.annotation),
        shownAt: placeFrom(page === undefined ? entry.annotation : 'page ' + page),
        wrote: true as const,
        text: (adding ? 'Saved ' : 'Undid ') + edit,
      },
    ]
  })
}
export function reviewDifferences(before: PdfReader, after: PdfReader) {
  const prior = new Map(before.reviews().map((t) => [t.thread, t]))
  const changes = []
  for (const item of after.reviews()) {
    const old = prior.get(item.thread)
    prior.delete(item.thread)
    if (JSON.stringify(old?.entries ?? []) !== JSON.stringify(item.entries))
      changes.push({
        place: placeFrom('page ' + item.page),
        category: 'review',
        detail: 'Updated review of ' + item.annotation + ' · ' + item.state,
      })
  }
  for (const item of prior.values())
    if (item.entries.length > 0)
      changes.push({
        place: placeFrom('page ' + item.page),
        category: 'review',
        detail: 'Removed review of ' + item.annotation,
      })
  return changes
}
