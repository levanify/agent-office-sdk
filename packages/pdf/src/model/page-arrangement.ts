import type { Design } from './widget-design.ts'
import type { ContentStep } from './page-content.ts'
import type { FillChange, FormField } from './form-field.ts'
import {
  oneBy,
  taking,
  readAs,
  Amount,
  lastingText,
  record,
  refuse,
  isRefusal,
  placeFrom,
  type Refusal,
  type Context,
  type Touch,
  type NonEmpty,
} from '@office/core'
import { Result, Schema } from 'effect'

const id = Schema.String.check(Schema.isPattern(/^[1-9][0-9]{0,4} 0 R$/))
const ids = Schema.Array(id).check(Schema.isMinLength(1), Schema.isMaxLength(1000))
const box = Schema.Array(
  Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-1000000), Schema.isLessThanOrEqualTo(1000000)),
).check(Schema.isBetweenLength(4, 4))
const physical = taking({
  ids,
  media: box,
  crop: box,
  scale: Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(75000)),
})
export const Boxes = physical
const turn = taking({ ids, angle: Schema.Literals([0, 90, 180, 270]) })
const move = taking({ ids, before: Schema.NullOr(id) })
const remove = taking({
  ids,
  destinationPolicy: Schema.Union([Schema.Literal('reject'), taking({ redirect: id })]),
})
export const Turn = turn,
  Move = move,
  Remove = remove
export const ArrangementCommand = oneBy('edit', [
  taking({ ...physical.fields, edit: Schema.Literal('pageBoxes') }),
  taking({ ...turn.fields, edit: Schema.Literal('rotatePages') }),
  taking({ ...move.fields, edit: Schema.Literal('movePages') }),
  taking({ ...remove.fields, edit: Schema.Literal('deletePages') }),
])
const revision = Schema.Natural
export const PageBoxes = taking({ ...physical.fields, revision })
export type PageBoxes = typeof PageBoxes.Encoded
export const RotatePages = taking({ ...turn.fields, revision }),
  MovePages = taking({ ...move.fields, revision }),
  DeletePages = taking({ ...remove.fields, revision })
export type RotatePages = typeof RotatePages.Encoded
export type MovePages = typeof MovePages.Encoded
export type DeletePages = typeof DeletePages.Encoded
export type Arrangement = PageBoxes | RotatePages | MovePages | DeletePages

const reference = lastingText('PageReference', 10, /^[1-9][0-9]{0,4} 0 R$/)
const identity = record({ id: reference, angle: Amount })
const saved = Object.freeze({
  ids: Schema.Array(reference).check(Schema.isMinLength(1), Schema.isMaxLength(1000)),
  prior: Schema.Array(identity).check(Schema.isMinLength(1), Schema.isMaxLength(10000)),
})
const dimensions = Schema.Array(Amount).check(Schema.isBetweenLength(4, 4))
export const Boxed = record({ ...saved, media: dimensions, crop: dimensions, scale: Amount })
export type Boxed = typeof Boxed.Type
export const Turned = record({
  ...saved,
  angle: Schema.Int.check(
    Schema.isGreaterThanOrEqualTo(0),
    Schema.isLessThanOrEqualTo(270),
    Schema.isMultipleOf(90),
  ).pipe(Schema.decodeTo(Amount)),
})
export const Moved = record({ ...saved, before: Schema.NullOr(reference) })
export const Removed = record({ ...saved, redirect: Schema.NullOr(reference) })
export type PageChange = Boxed | typeof Turned.Type | typeof Moved.Type | typeof Removed.Type
const data = Schema.NullOr(lastingText('PageDictionaryBytes', 24_000_000, /^[a-zA-Z0-9+/]*={0,2}$/))
export const PagePatch = record({
  parts: Schema.Array(record({ number: Amount, from: data, to: data })).check(Schema.isMaxLength(50000)),
})
export type PagePatch = typeof PagePatch.Type
export type Transition = PageChange | PagePatch | FillChange | Design | ContentStep
import type { VisibleStamp } from './watermark.ts'
import type { Running } from './page-furniture.ts'
export interface PageEntry {
  readonly bates?: string | undefined
  readonly watermarks?: readonly VisibleStamp[] | undefined
  readonly running?: Running | undefined
  readonly id: string
  readonly page: number
  readonly media?: readonly number[] | undefined
  readonly crop: readonly number[]
  readonly unit: number
  readonly angle: number
  readonly bookmarks: readonly number[]
  readonly links: readonly string[]
  readonly destinations: readonly string[]
  readonly fields: 'none' | 'unsupported'
}
export interface ArrangementState {
  readonly arrangement?: {
    readonly fields: () => readonly FormField[]
    readonly pages: () => readonly PageEntry[] | Refusal
    readonly check: (step: Transition) => Refusal | undefined
    readonly apply: (step: Transition) => PagePatch
  }
}
export const invalid = () =>
  refuse('invalid', 'Choose distinct PDF pages and a valid destination outside the selection')
export const stale = () => refuse('changed_since', 'Read the current PDF page order before editing')
export function identify(state: ArrangementState, context: Context) {
  if (state.arrangement === undefined) {
    context.leaveToServer?.()
    return refuse('invalid', 'Arrange pages on the server with the original PDF')
  }
  const pages = state.arrangement.pages()
  if (isRefusal(pages) || pages.some((page) => Result.isFailure(readAs(id, page.id))))
    return refuse('unsupported', 'Use PDF pages with current generation-zero object references')
  return pages
}
export function arrangeTouches(): NonEmpty<Touch> {
  return [{ writes: placeFrom('pdfPages'), what: 'content' }]
}
export const arrangementReasons = ['invalid', 'deleted', 'changed_since', 'unsupported'] as const
export function checkArrangement(state: ArrangementState, step: Transition) {
  if (state.arrangement === undefined) return invalid()
  return pageProblem(state.arrangement.check(step))
}
export function pageProblem(error: Refusal | undefined) {
  if (error === undefined) return undefined
  if (error.refused === 'changed_since' || error.refused === 'deleted' || error.refused === 'invalid')
    return refuse(error.refused, error.message)
  return refuse('unsupported', error.message)
}
