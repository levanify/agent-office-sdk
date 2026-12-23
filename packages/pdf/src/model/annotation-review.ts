import { Amount, lastingId, lastingText, placeOf, record, refuse, type Context } from '@office/core'
import { z } from 'zod'
import { Target } from './outline.ts'
import type { Marks } from './markup.ts'
import type { Figures } from './page-drawing.ts'

const key = z.string().regex(/^[ak]_[1-9][0-9]{0,8}$/)
const address = Object.freeze({ revision: z.int().nonnegative(), annotation: key })
const reply = z.string().trim().min(1).max(192)
const state = z.enum(['open', 'accepted', 'rejected', 'resolved'])
export const ReplyAnnotation = record({ ...address, reply })
export type ReplyAnnotation = z.input<typeof ReplyAnnotation>
export const ReviewAnnotation = record({ ...address, state, reply: reply.optional() })
export type ReviewAnnotation = z.input<typeof ReviewAnnotation>
const valid = (value: string) => value.isWellFormed() && value.trim() !== '' && !/\p{Cc}/u.test(value)
const author = lastingText('PdfReviewer', 192).refine(valid)
const message = lastingText('PdfReply', 192).refine(valid)
const identifier = z.union([lastingId('PdfMarkup', 'k_'), lastingId('PdfDrawing', 'a_')])
export const ReviewEntry = record({
  id: lastingId('PdfReviewEntry', 'v_').refine((id) => id.length <= 96),
  annotation: z.pipe(key, identifier),
  target: Target,
  position: z.pipe(z.int().positive().max(64), Amount),
  author,
  at: z.pipe(z.string().datetime({ local: true, offset: true }), lastingText('PdfReviewTime', 40)),
  before: state,
  state,
  reply: message.optional(),
})
export type ReviewEntry = z.infer<typeof ReviewEntry>
export const ReviewChange = record({ entry: ReviewEntry, adding: z.boolean() })
export type ReviewChange = z.infer<typeof ReviewChange>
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
  const entry = ReviewEntry.safeParse({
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
  if (!entry.success) return refuse('invalid', 'Use a valid review author, time and reply')
  return { entry: entry.data, adding: true }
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
