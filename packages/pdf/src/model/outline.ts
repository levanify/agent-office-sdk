import {
  readAs,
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
import { Result, Schema } from 'effect'

const validTitle = (value: string): boolean => value.isWellFormed() && value.trim() !== '' && !/\p{Cc}/u.test(value)
const Title = lastingText('BookmarkTitle', 200).check(Schema.makeFilter(validTitle))
export const Target = lastingId('PdfPage', 'p_')
const depth = Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(15))
const entry = record({
  title: Schema.String.check(Schema.isMaxLength(200), Schema.makeFilter(validTitle)),
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  depth,
})
export type Bookmark = typeof entry.Type
export const Bookmarks = Schema.Array(entry).check(Schema.isMaxLength(512))
export const SetBookmarks = record({ revision: Schema.Natural, entries: Bookmarks })
export type SetBookmarks = typeof SetBookmarks.Type
export const Outline = Schema.Array(
  record({ title: Title, target: Target, depth: depth.pipe(Schema.decodeTo(Amount)) }),
).check(Schema.isMaxLength(512))
export type Outline = typeof Outline.Type
export const Replacement = record({ before: Outline, after: Outline })
export type Replacement = typeof Replacement.Type
export const pageId = (ref: string) => Schema.decodeUnknownSync(Target)('p_' + ref.replace(' ', 'g').replace(' ', ''))
export interface OutlineReader {
  readonly targets: readonly (typeof Target.Type)[]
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
  const result = readAs(
    Outline,
    entries.map(({ title, page, depth }) => ({ title, target: targets[page - 1], depth })),
  )
  return Result.isSuccess(result) ? result.success : undefined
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
