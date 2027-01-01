import {
  listOf,
  taking,
  Amount,
  lastingId,
  lastingText,
  record,
  refuse,
  placeOf,
  isRefusal,
  type Refusal,
  type Context,
  ownData,
} from '@office/core'
import { Schema } from 'effect'
import type { Glyph, Quad } from './glyph.ts'
import { Target } from './outline.ts'

const selection = Object.freeze({
  revision: Schema.Natural,
  page: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(10000)),
  quads: Schema.optional(
    listOf(listOf(Schema.Finite).check(Schema.isBetweenLength(8, 8))).check(
      Schema.isMinLength(1),
      Schema.isMaxLength(256),
    ),
  ),
  letters: Schema.optional(
    taking({
      start: Schema.Natural,
      count: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(256)),
    }),
  ),
})
const color = Schema.String.check(Schema.isPattern(/^#[0-9A-Fa-f]{6}$/))
const thickness = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.25), Schema.isLessThanOrEqualTo(4))
const style = record({ color, thickness })
export const Highlight = record({ ...selection, color })
export type Highlight = typeof Highlight.Encoded
export const LineMark = record({ ...selection, style })
export type LineMark = typeof LineMark.Encoded
const MarkId = lastingId('PdfMarkup', 'k_').check(Schema.makeFilter((value) => value.length <= 64))
export const Mark = record({
  id: MarkId,
  target: Target,
  kind: Schema.Literals(['highlight', 'underline', 'strike']),
  start: Schema.Natural.check(Schema.isLessThanOrEqualTo(99999)).pipe(Schema.decodeTo(Amount)),
  count: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(256)).pipe(Schema.decodeTo(Amount)),
  color: color.pipe(Schema.decodeTo(lastingText('PdfMarkupColor', 7))),
  thickness: Schema.optional(thickness.pipe(Schema.decodeTo(Amount))),
})
const readMark = ownData(Mark)
export type Mark = typeof Mark.Type
export const MarkUpdate = record({ mark: Mark, before: Schema.Boolean, after: Schema.Boolean })
export type MarkUpdate = typeof MarkUpdate.Type
export interface VisibleGlyph extends Glyph {
  readonly baseline: number
  readonly quad: Quad
}
export interface PdfMarkup {
  readonly id: string
  readonly page: number
  readonly kind: Mark['kind']
  readonly color: string
  readonly thickness?: number
  readonly quads: readonly Quad[]
}
export interface Marked {
  readonly mark: Mark
  readonly glyphs: readonly VisibleGlyph[]
  readonly annotation?: string
  readonly appearance?: string
}
export type Marks = ReadonlyMap<string, Marked>
export interface Marking {
  readonly entries: Marks
  readonly targets: readonly Mark['target'][]
  readonly glyphs: (target: Mark['target']) => readonly (VisibleGlyph | undefined)[] | Refusal
  readonly supports: (change: MarkUpdate) => boolean
  readonly apply: (change: MarkUpdate) => void
}
export interface MarkupState {
  readonly marking?: Marking
}
export function visibleMarks(items: Marks, targets: Marking['targets']): readonly PdfMarkup[] {
  const pages = new Map(targets.map((id, i) => [id, i + 1]))
  return [...items.values()].map(({ mark, glyphs }) => ({
    id: mark.id,
    kind: mark.kind,
    page: pages.get(mark.target) ?? 0,
    color: mark.color,
    ...(mark.thickness === undefined ? {} : { thickness: mark.thickness }),
    quads: glyphs.map((g) => g.quad),
  }))
}
interface Run {
  readonly start: number
  readonly count: number
}
type Glyphs = readonly (VisibleGlyph | undefined)[]
function runOf(glyphs: Glyphs, quads: readonly (readonly number[])[]): Run | undefined {
  if (quads.length === 0) return undefined
  const start = glyphs.findIndex((_, i) =>
    quads.every((points, j) => glyphs[i + j]?.quad.every((value, n) => value === points[n]) === true),
  )
  return start < 0 ? undefined : { start, count: quads.length }
}
function isVisible(glyphs: Glyphs, { start, count }: Run): boolean {
  const run = glyphs.slice(start, start + count)
  return run.length === count && !run.includes(undefined)
}
export function resolveMarkup(
  { marking: state }: MarkupState,
  input: Highlight | LineMark,
  kind: Mark['kind'],
  context: Context,
) {
  if (state === undefined) {
    context.leaveToServer?.()
    return refuse('invalid', 'Use the original PDF to mark text')
  }
  if (input.revision !== context.baseRevision) return refuse('changed_since', 'Use the PDF revision you searched')
  const target = state.targets[input.page - 1]
  if (target === undefined) return refuse('deleted', 'The selected PDF page is unavailable')
  const glyphs = state.glyphs(target)
  if (isRefusal(glyphs)) return refuse('unsupported', 'Select supported visible text')
  const chosen = input.letters ?? runOf(glyphs, input.quads ?? [])
  if (chosen === undefined || !isVisible(glyphs, chosen))
    return refuse('invalid', 'Select visible adjacent glyphs from one PDF search result or from pdf.letters')
  const { start, count } = chosen
  const choice = 'style' in input ? input.style : { color: input.color }
  const duplicate = [...state.entries.values()].find(
    ({ mark }) =>
      mark.target === target &&
      mark.start === start &&
      mark.count === count &&
      mark.kind === kind &&
      mark.color === choice.color &&
      mark.thickness === ('style' in input ? input.style.thickness : undefined),
  )
  if (duplicate !== undefined) return { mark: duplicate.mark, before: true, after: true }
  let n = state.entries.size + 1
  while (state.entries.has('k_' + n)) n++
  const mark = readMark({ id: 'k_' + n, target, kind, start, count, ...choice })
  return { mark, before: false, after: true }
}
export function checkMarkup({ marking: state }: MarkupState, update: MarkUpdate) {
  const { mark, before } = update
  if (state === undefined || !state.targets.includes(mark.target))
    return refuse('deleted', 'The selected page is unavailable')
  const current = state.entries.get(mark.id)
  if (
    before !== (current !== undefined) ||
    (current !== undefined && JSON.stringify(current.mark) !== JSON.stringify(mark))
  )
    return refuse('changed_since', 'The selected mark changed')
  if ((mark.kind === 'highlight') !== (mark.thickness === undefined))
    return refuse('invalid', 'Supply the style for this kind of mark')
  const entries = [...state.entries.values()]
  if (!before && (entries.length >= 512 || entries.reduce<number>((sum, v) => sum + v.mark.count, mark.count) > 16384))
    return refuse('unsupported', 'Reduce the number of marks or selected glyphs')
  return state.supports(update) ? undefined : refuse('unsupported', 'Cannot save this PDF mark safely')
}
export function markupTouches(_state: MarkupState, { mark }: MarkUpdate) {
  return [
    { writes: placeOf(mark.id), what: 'existence' },
    { writes: placeOf(mark.target), what: 'content' },
  ] as const
}
export function markedPage(items: Marks, id: Mark['target']) {
  return [...items.values()].some((item) => item.mark.target === id)
}
export function markHeight(mark: Mark, g: VisibleGlyph) {
  return mark.kind === 'underline' ? g.baseline - (g.baseline - g.bottom) / 2 : (g.top + g.bottom) / 2
}
