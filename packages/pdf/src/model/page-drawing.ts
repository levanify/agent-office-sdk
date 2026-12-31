import {
  oneBy,
  isCalendarDate,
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
import { dimensions, type PageSpace } from './page-space.ts'

const key = Schema.String.check(Schema.isPattern(/^a_[1-9][0-9]{0,8}$/))
const id = key.pipe(Schema.decodeTo(lastingId('PdfDrawing', 'a_')))
const coordinate = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1000000))
const origin = Object.freeze({ x: coordinate, y: coordinate })
const address = Object.freeze({
  revision: Schema.Natural,
  page: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(10000)),
  id: Schema.optional(key),
})
const pressure = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1))
const color = Schema.String.check(Schema.isPattern(/^#[0-9A-Fa-f]{6}$/))
const width = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.25), Schema.isLessThanOrEqualTo(12))
export const template = Schema.Literals(['DRAFT', 'PAID', 'RECEIVED'])
const point = record({ ...origin, pressure })
export const stroke = record({ color, width })
export const box = record({
  ...origin,
  width: coordinate.check(Schema.isGreaterThanOrEqualTo(48)),
  height: coordinate.check(Schema.isGreaterThanOrEqualTo(18)),
})
export const penPaths = Schema.Array(Schema.Array(point).check(Schema.isMinLength(2), Schema.isMaxLength(512))).check(
  Schema.isMinLength(1),
  Schema.isMaxLength(16),
)
export const Ink = record({
  ...address,
  paths: penPaths,
  stroke,
})
export type Ink = typeof Ink.Encoded
export const Stamp = record({ ...address, template, date: Schema.String.check(isCalendarDate), box })
export type Stamp = typeof Stamp.Encoded
const distance = coordinate.pipe(Schema.decodeTo(Amount))
const sample = record({ x: distance, y: distance, pressure: pressure.pipe(Schema.decodeTo(Amount)) })
const frame = record({
  x: distance,
  y: distance,
  width: coordinate.check(Schema.isGreaterThanOrEqualTo(48)).pipe(Schema.decodeTo(Amount)),
  height: coordinate.check(Schema.isGreaterThanOrEqualTo(18)).pipe(Schema.decodeTo(Amount)),
})
const pen = record({
  color: color.pipe(Schema.decodeTo(lastingText('PdfInkColor', 7))),
  width: width.pipe(Schema.decodeTo(Amount)),
})
const paths = Schema.Array(Schema.Array(sample).check(Schema.isMinLength(2), Schema.isMaxLength(512))).check(
  Schema.isMinLength(1),
  Schema.isMaxLength(16),
)
const sheet = record({ left: Amount, bottom: Amount, right: Amount, top: Amount, unit: Amount, angle: Amount })
const saved = Object.freeze({ id, target: Target, sheet })
export const Figure = oneBy('kind', [
  record({ ...saved, kind: Schema.Literal('ink'), paths, stroke: pen }),
  record({
    ...saved,
    kind: Schema.Literal('stamp'),
    template,
    date: Schema.String.check(isCalendarDate).pipe(Schema.decodeTo(lastingText('StampDate', 10))),
    box: frame,
  }),
])
export type Figure = typeof Figure.Type
export const FigureEdit = record({ id, target: Target, before: Schema.NullOr(Figure), after: Schema.NullOr(Figure) })
export type FigureEdit = typeof FigureEdit.Type
export interface DrawingEntry {
  readonly figure: Figure
  readonly annotation?: string
  readonly appearance?: string
}
export type Figures = ReadonlyMap<string, DrawingEntry>
export interface DrawingState {
  readonly drawings?: {
    readonly entries: Figures
    readonly targets: readonly Figure['target'][]
    readonly pages: ReadonlyMap<Figure['target'], PageSpace>
    readonly supports: (change: FigureEdit) => boolean
    readonly apply: (change: FigureEdit) => void
  }
}
export function fits(figure: Figure) {
  const { width, height } = dimensions(figure.sheet)
  if (figure.kind === 'stamp')
    return figure.box.x + figure.box.width <= width && figure.box.y + figure.box.height <= height
  const margin = figure.stroke.width / 2
  return (
    figure.paths.reduce((n, row) => n + row.length, 0) <= 2048 &&
    figure.paths.every(
      ([first, ...more]) =>
        first !== undefined &&
        more.some((p) => p.x !== first.x || p.y !== first.y) &&
        [first, ...more].every(
          (p) => p.x >= margin && p.y >= margin && p.x <= width - margin && p.y <= height - margin,
        ),
    )
  )
}
export function resolveFigure({ drawings }: DrawingState, input: Ink | Stamp, context: Context) {
  if (drawings === undefined) {
    context.leaveToServer?.()
    return refuse('invalid', 'Open the original PDF to draw')
  }
  if (context.baseRevision !== input.revision)
    return refuse('changed_since', 'Read this revision before adding a drawing')
  const { page, id } = input
  const properties =
    'paths' in input
      ? { paths: input.paths, stroke: input.stroke }
      : { template: input.template, date: input.date, box: input.box }
  const target = drawings.targets[page - 1]
  if (target === undefined) return refuse('deleted', 'Select an existing PDF page')
  const space = drawings.pages.get(target)
  if (space === undefined) return refuse('unsupported', 'Save and open this page before drawing')
  const before = id === undefined ? null : drawings.entries.get(id)?.figure
  if (before === undefined) return refuse('deleted', 'That annotation is unavailable')
  const kind = 'paths' in properties ? 'ink' : 'stamp'
  if (before !== null && (before.kind !== kind || before.target !== target))
    return refuse('invalid', 'Use the original page and annotation kind')
  let index = 1
  while (drawings.entries.has('a_' + index)) index++
  const { left, bottom, right, top, angle, unit } = space
  const after = readAs(Figure, {
    ...properties,
    kind,
    id: id ?? 'a_' + index,
    target,
    sheet: { left, bottom, right, top, angle, unit },
  })
  if (Result.isFailure(after) || !fits(after.success))
    return refuse('invalid', 'Keep each pen stroke and stamp within the page and sample limits')
  return { id: after.success.id, target, before, after: after.success }
}
export function updatedFigures(entries: Figures, update: FigureEdit) {
  const result = new Map(entries)
  if (update.after !== null) result.set(update.after.id, { ...entries.get(update.after.id), figure: update.after })
  else if (update.before !== null) result.delete(update.before.id)
  return result
}
export function checkFigure({ drawings }: DrawingState, edit: FigureEdit, kind: Figure['kind']) {
  const value = edit.after ?? edit.before
  if (
    value === null ||
    value.target !== edit.target ||
    value.id !== edit.id ||
    value.kind !== kind ||
    (edit.before !== null &&
      (edit.before.kind !== kind || value.id !== edit.before.id || value.target !== edit.before.target))
  )
    return refuse('invalid', 'Use the saved annotation identity')
  if (drawings === undefined || !drawings.targets.includes(value.target))
    return refuse('deleted', 'Select a saved PDF page')
  if (JSON.stringify(drawings.entries.get(value.id)?.figure ?? null) !== JSON.stringify(edit.before))
    return refuse('changed_since', 'Read this annotation again')
  if (!fits(value)) return refuse('invalid', 'Supply a drawing within the visible page')
  if (!bounded(updatedFigures(drawings.entries, edit)) || !drawings.supports(edit))
    return refuse('unsupported', 'This drawing cannot be saved within PDF limits')
  return undefined
}
export function bounded(entries: Figures) {
  let count = 0
  for (const { figure } of entries.values())
    if (figure.kind === 'ink') for (const row of figure.paths) count += row.length
  return entries.size <= 256 && count <= 16384
}
export function drawingTouches(_state: DrawingState, edit: FigureEdit) {
  return [
    { writes: placeOf(edit.id), what: 'content' },
    { writes: placeOf(edit.target), what: 'content' },
  ] as const
}
