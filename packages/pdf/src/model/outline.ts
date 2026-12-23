import {
  Amount,
  lastingId,
  lastingText,
  placeFrom,
  placeOf,
  record,
  refuse,
  type NonEmpty,
  type Touch,
} from '@office/core'
import { z } from 'zod'

const validTitle = (value: string): boolean => value.isWellFormed() && value.trim() !== '' && !/\p{Cc}/u.test(value)
const Title = lastingText('BookmarkTitle', 200).refine(validTitle)
export const Target = lastingId('PdfPage', 'p_')
const depth = z.int().min(0).max(15)
const entry = record({ title: z.string().max(200).refine(validTitle), page: z.int().positive(), depth })
export type Bookmark = z.infer<typeof entry>
export const Bookmarks = z.array(entry).max(512).readonly()
export const SetBookmarks = record({ revision: z.int().nonnegative(), entries: Bookmarks })
export type SetBookmarks = z.infer<typeof SetBookmarks>
export const Outline = z
  .array(record({ title: Title, target: Target, depth: z.pipe(depth, Amount) }))
  .max(512)
  .readonly()
export type Outline = z.infer<typeof Outline>
export const Replacement = record({ before: Outline, after: Outline })
export type Replacement = z.infer<typeof Replacement>
export const pageId = (ref: string) => Target.parse('p_' + ref.replace(' ', 'g').replace(' ', ''))
export interface OutlineReader {
  readonly targets: readonly z.infer<typeof Target>[]
  readonly outline: Outline
}
export interface OutlineState {
  readonly bookmarks?:
    | (OutlineReader & {
        readonly supports: (change: Replacement) => boolean
        readonly apply: (change: Replacement) => void
      })
    | undefined
}
export function destinations(targets: OutlineReader['targets'], entries: readonly Bookmark[]): Outline | undefined {
  const result = Outline.safeParse(
    entries.map(({ title, page, depth }) => ({ title, target: targets[page - 1], depth })),
  )
  return result.success ? result.data : undefined
}
export interface OutlineWriter extends OutlineReader {
  readonly replace: (outline: Outline) => void
}

export const same = (a: Outline, b: Outline): boolean =>
  a.length === b.length &&
  a.every(
    ({ title, target, depth: level }, i) => title === b[i]?.title && target === b[i].target && level === b[i].depth,
  )

export function check(state: OutlineReader, { before, after }: Replacement) {
  if (!same(state.outline, before)) return refuse('changed_since', 'The outline has changed')
  const ids = new Set(state.targets)
  let limit = 0
  for (const item of after) {
    if (!ids.has(item.target)) return refuse('deleted', 'A bookmark page no longer exists')
    if (item.depth > limit) return refuse('invalid', 'A child bookmark needs a parent')
    limit = item.depth + 1
  }
  return undefined
}
export function touches(_state: OutlineReader | OutlineState, { after }: Replacement): NonEmpty<Touch> {
  const targets = new Set(after.map((entry) => entry.target))
  return [
    { writes: placeFrom('pdfOutline'), what: 'content' },
    ...Array.from(targets, (target): Touch => ({ uses: placeOf(target), what: 'existence' })),
  ]
}
