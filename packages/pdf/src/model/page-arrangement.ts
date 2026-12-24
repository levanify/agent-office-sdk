import type { Design } from './widget-design.ts'
import type { ContentStep } from './page-content.ts'
import type { FillChange, FormField } from './form-field.ts'
import {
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
import { z } from 'zod'

const id = z.string().regex(/^[1-9][0-9]{0,4} 0 R$/)
const ids = z.array(id).min(1).max(1000).readonly()
const box = z.array(z.number().min(-1000000).max(1000000)).length(4).readonly()
const physical = z.strictObject({ ids, media: box, crop: box, scale: z.number().positive().max(75000) })
export const Boxes = physical.readonly()
const turn = z.strictObject({ ids, angle: z.literal([0, 90, 180, 270]) })
const move = z.strictObject({ ids, before: id.nullable() })
const remove = z.strictObject({
  ids,
  destinationPolicy: z.union([z.literal('reject'), z.strictObject({ redirect: id })]),
})
export const Turn = turn.readonly(),
  Move = move.readonly(),
  Remove = remove.readonly()
export const ArrangementCommand = z.discriminatedUnion('edit', [
  physical.extend({ edit: z.literal('pageBoxes') }),
  turn.extend({ edit: z.literal('rotatePages') }),
  move.extend({ edit: z.literal('movePages') }),
  remove.extend({ edit: z.literal('deletePages') }),
])
const revision = z.int().nonnegative()
export const PageBoxes = physical.extend({ revision })
export type PageBoxes = z.input<typeof PageBoxes>
export const RotatePages = turn.extend({ revision }),
  MovePages = move.extend({ revision }),
  DeletePages = remove.extend({ revision })
export type RotatePages = z.input<typeof RotatePages>
export type MovePages = z.input<typeof MovePages>
export type DeletePages = z.input<typeof DeletePages>
export type Arrangement = PageBoxes | RotatePages | MovePages | DeletePages

const reference = lastingText('PageReference', 10, /^[1-9][0-9]{0,4} 0 R$/)
const identity = record({ id: reference, angle: Amount })
const saved = Object.freeze({
  ids: z.array(reference).min(1).max(1000).readonly(),
  prior: z.array(identity).min(1).max(10000).readonly(),
})
const dimensions = z.array(Amount).length(4).readonly()
export const Boxed = record({ ...saved, media: dimensions, crop: dimensions, scale: Amount })
export type Boxed = z.output<typeof Boxed>
export const Turned = record({ ...saved, angle: z.pipe(z.int().min(0).max(270).multipleOf(90), Amount) })
export const Moved = record({ ...saved, before: reference.nullable() })
export const Removed = record({ ...saved, redirect: reference.nullable() })
export type PageChange = Boxed | z.output<typeof Turned> | z.output<typeof Moved> | z.output<typeof Removed>
const data = lastingText('PageDictionaryBytes', 24_000_000, /^[a-zA-Z0-9+/]*={0,2}$/).nullable()
export const PagePatch = record({
  parts: z
    .array(record({ number: Amount, from: data, to: data }))
    .max(50000)
    .readonly(),
})
export type PagePatch = z.output<typeof PagePatch>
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
  if (isRefusal(pages) || pages.some((page) => !id.safeParse(page.id).success))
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
