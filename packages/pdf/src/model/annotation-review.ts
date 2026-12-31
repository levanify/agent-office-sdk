import {
  isLocalTime,
  readAs,
  Amount,
  lastingId,
  lastingText,
  placeOf,
  record,
  refuse,
  type Context,
} from '@office/core'
import { Result, Schema } from 'effect'
import { Target } from './outline.ts'
import type { Marks } from './markup.ts'
import type { Figures } from './page-drawing.ts'

const key = Schema.String.check(Schema.isPattern(/^[ak]_[1-9][0-9]{0,8}$/))
const address = Object.freeze({ revision: Schema.Natural, annotation: key })
const reply = Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(192))
const state = Schema.Literals(['open', 'accepted', 'rejected', 'resolved'])
export const ReplyAnnotation = record({ ...address, reply })
export type ReplyAnnotation = typeof ReplyAnnotation.Encoded
export const ReviewAnnotation = record({ ...address, state, reply: Schema.optional(reply) })
export type ReviewAnnotation = typeof ReviewAnnotation.Encoded
const valid = (value: string) => value.isWellFormed() && value.trim() !== '' && !/\p{Cc}/u.test(value)
const author = lastingText('PdfReviewer', 192).check(Schema.makeFilter(valid))
const message = lastingText('PdfReply', 192).check(Schema.makeFilter(valid))
const identifier = Schema.Union([lastingId('PdfMarkup', 'k_'), lastingId('PdfDrawing', 'a_')])
export const ReviewEntry = record({
  id: lastingId('PdfReviewEntry', 'v_').check(Schema.makeFilter((id) => id.length <= 96)),
  annotation: key.pipe(Schema.decodeTo(identifier)),
  target: Target,
  position: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(64)).pipe(Schema.decodeTo(Amount)),
  author,
  at: Schema.String.check(isLocalTime).pipe(Schema.decodeTo(lastingText('PdfReviewTime', 40))),
  before: state,
  state,
  reply: Schema.optional(message),
})
export type ReviewEntry = typeof ReviewEntry.Type
export const ReviewChange = record({ entry: ReviewEntry, adding: Schema.Boolean })
export type ReviewChange = typeof ReviewChange.Type
export interface StoredReview {
  readonly entry: ReviewEntry
  readonly annotation?: string
  readonly appearance?: string
}
export type Reviews = ReadonlyMap<string, StoredReview>
export interface ReviewState {
  readonly review?: {
    readonly entries: Reviews
    readonly marks: Marks
    readonly figures: Figures
    readonly supports: (change: ReviewChange) => boolean
    readonly apply: (change: ReviewChange) => void
  }
}
export interface PdfReview {
  readonly thread: string
  readonly annotation: string
  readonly page: number
  readonly kind: 'highlight' | 'underline' | 'strike' | 'stamp' | 'ink'
  readonly state: ReviewEntry['state']
  readonly entries: readonly Pick<ReviewEntry, 'id' | 'author' | 'at' | 'before' | 'state' | 'reply'>[]
}
export function threads(
  marks: Marks,
  figures: Figures,
  entries: Reviews,
  targets: readonly ReviewEntry['target'][],
): readonly PdfReview[] {
  const pages = new Map(targets.map((id, i) => [id, i + 1]))
  const grouped = new Map<string, ReviewEntry[]>()
  for (const { entry } of entries.values()) {
    const row = grouped.get(entry.annotation) ?? []
    row.push(entry)
    grouped.set(entry.annotation, row)
  }
  const annotations = [
    ...[...figures.values()].map(({ figure }) => figure),
    ...[...marks.values()].map(({ mark }) => mark),
  ]
  return annotations.flatMap(({ id, kind, target }) => {
    const page = pages.get(target)
    if (page === undefined) return []
    const history = grouped.get(id) ?? []
    return [
      {
        thread: 't_' + id.replace('_', ''),
        annotation: id,
        page,
        kind,
        state: history.at(-1)?.state ?? 'open',
        entries: history.map(({ id, author, at, before, state, reply }) => ({
          id,
          author,
          at,
          before,
          state,
          ...(reply === undefined ? {} : { reply }),
        })),
      },
    ]
  })
}
const history = (entries: Reviews, id: string) =>
  [...entries.values()].filter(({ entry }) => entry.annotation === id).map(({ entry }) => entry)
function anchor(source: Pick<NonNullable<ReviewState['review']>, 'marks' | 'figures'>, id: string) {
  return source.marks.get(id)?.mark ?? source.figures.get(id)?.figure
}
export function resolveReview({ review }: ReviewState, input: ReplyAnnotation | ReviewAnnotation, context: Context) {
  if (review === undefined) {
    context.leaveToServer?.()
    return refuse('invalid', 'Open this PDF before reviewing its annotations')
  }
  if (input.revision !== context.baseRevision)
    return refuse('changed_since', 'Read this version before reviewing the PDF')
  const root = anchor(review, input.annotation)
  if (root === undefined) return refuse('deleted', 'Choose an existing PDF annotation')
  const entries = history(review.entries, input.annotation)
  if (entries.length >= 64 || review.entries.size >= 1024)
    return refuse('unsupported', 'The PDF review history is full')
  const before = entries.at(-1)?.state ?? 'open'
  if ('state' in input && input.state === before) return refuse('invalid', 'Choose a different state or send a reply')
  const entry = readAs(ReviewEntry, {
    id: 'v_' + root.id.replace('_', '') + 'r' + (entries.length + 1) + 'x' + context.ids.next(),
    annotation: root.id,
    target: root.target,
    position: entries.length + 1,
    author: context.authorName ?? context.author,
    at: context.now,
    before,
    state: 'state' in input ? input.state : before,
    ...(input.reply === undefined ? {} : { reply: input.reply }),
  })
  if (Result.isFailure(entry)) return refuse('invalid', 'Use a valid review author, time and reply')
  return { entry: entry.success, adding: true }
}
export function validAppend(
  source: Pick<NonNullable<ReviewState['review']>, 'marks' | 'figures' | 'entries'>,
  item: ReviewEntry,
) {
  const { entries } = source
  const row = history(entries, item.annotation)
  return (
    !entries.has(item.id) &&
    entries.size < 1024 &&
    item.position === row.length + 1 &&
    (row.at(-1)?.state ?? 'open') === item.before &&
    (item.state !== item.before || item.reply !== undefined) &&
    anchor(source, item.annotation)?.target === item.target
  )
}
export function checkReview({ review }: ReviewState, change: ReviewChange, decision: boolean) {
  const { entry, adding } = change
  if ((entry.before !== entry.state) !== decision || (!decision && entry.reply === undefined))
    return refuse('invalid', 'Use the correct command to change a review state')
  if (review === undefined || anchor(review, entry.annotation)?.target !== entry.target)
    return refuse('deleted', 'Select an annotation on its original page')
  if (
    adding
      ? !validAppend(review, entry)
      : JSON.stringify(history(review.entries, entry.annotation).at(-1)) !== JSON.stringify(entry)
  )
    return refuse('changed_since', 'Read this review thread again')
  if (!review.supports(change)) return refuse('unsupported', 'Cannot save this review on the original page')
  return undefined
}
export function reviewed(entries: Reviews, { entry, adding }: ReviewChange): Reviews {
  const next = new Map(entries)
  if (adding) next.set(entry.id, { entry })
  else next.delete(entry.id)
  return next
}
export function reviewTouches(_state: ReviewState, { entry }: ReviewChange) {
  return [
    { writes: placeOf(entry.annotation), what: 'content' },
    { uses: placeOf(entry.target), what: 'existence' },
  ] as const
}
