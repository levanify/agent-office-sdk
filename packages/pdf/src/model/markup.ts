import {
  Amount,
  lastingId,
  lastingText,
  record,
  refuse,
  placeOf,
  isRefusal,
  type Refusal,
  type Context,
} from '@office/core'
import { z } from 'zod'
import type { Glyph, Quad } from './glyph.ts'
import { Target } from './outline.ts'

const selection = Object.freeze({
  revision: z.int().nonnegative(),
  page: z.int().positive().max(10000),
  quads: z.array(z.array(z.number()).length(8).readonly()).min(1).max(256).readonly(),
})
const color = z.string().regex(/^#[0-9A-Fa-f]{6}$/)
const thickness = z.number().min(0.25).max(4)
const style = z.strictObject({ color, thickness }).readonly()
export const Highlight = z.strictObject({ ...selection, color }).readonly()
export type Highlight = z.input<typeof Highlight>
export const LineMark = z.strictObject({ ...selection, style }).readonly()
export type LineMark = z.input<typeof LineMark>
const MarkId = lastingId('PdfMarkup', 'k_').refine((value) => value.length <= 64)
export const Mark = record({
  id: MarkId,
  target: Target,
  kind: z.enum(['highlight', 'underline', 'strike']),
  start: z.pipe(z.int().nonnegative().max(99999), Amount),
  count: z.pipe(z.int().positive().max(256), Amount),
  color: z.pipe(color, lastingText('PdfMarkupColor', 7)),
  thickness: z.pipe(thickness, Amount).optional(),
})
export type Mark = z.infer<typeof Mark>
export const MarkUpdate = record({ mark: Mark, before: z.boolean(), after: z.boolean() })
export type MarkUpdate = z.infer<typeof MarkUpdate>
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
  const start = glyphs.findIndex(
    (g, i) =>
      g !== undefined &&
      input.quads.every((points, j) => {
        const current = glyphs[i + j]
        return current !== undefined && current.quad.every((value, n) => value === points[n])
      }),
  )
  if (start < 0) return refuse('invalid', 'Select visible adjacent glyphs from one PDF search result')
  const choice = 'style' in input ? input.style : { color: input.color }
  const duplicate = [...state.entries.values()].find(
    ({ mark }) =>
      mark.target === target &&
      mark.start === start &&
      mark.count === input.quads.length &&
      mark.kind === kind &&
      mark.color === choice.color &&
      mark.thickness === ('style' in input ? input.style.thickness : undefined),
  )
  if (duplicate !== undefined) return { mark: duplicate.mark, before: true, after: true }
  let n = state.entries.size + 1
  while (state.entries.has('k_' + n)) n++
  const mark = Mark.parse({ id: 'k_' + n, target, kind, start, count: input.quads.length, ...choice })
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
