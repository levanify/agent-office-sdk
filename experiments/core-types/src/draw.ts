// Shared by several artifact types. An edit here names only what it needs.
import { Schema } from 'effect'
import { Amount, UserText, counting, defineEdit, each, lastingId, neverHappens, placeOf, record, refuse, undoWith, type Edit, type NonEmpty, type Refusal } from './core.ts'
import { element, filePart, type FilePart } from './ooxml.ts'

export const TextBoxId = lastingId('TextBoxId', 't_')
export type TextBoxId = typeof TextBoxId.Type
/** Anything that contains text boxes: a slide deck, a document, a whiteboard. */
export interface HasText { readonly textOf: (id: TextBoxId) => UserText | undefined }
export interface WritesText extends HasText { readonly setText: (id: TextBoxId, text: UserText) => UserText }

const boxText = record({ box: TextBoxId, text: UserText })
type BoxText = typeof boxText.Type
export const setText: Edit<HasText, WritesText, 'setText', BoxText, BoxText> = defineEdit<HasText, WritesText>()({
  name: 'setText', version: 1, role: 'editor', input: boxText, stored: boxText, refuses: ['deleted'],
  resolve: (_state, input) => input,
  check: (state, edit) => state.textOf(edit.box) === undefined ? refuse('deleted', 'The text box is not there any more') : undefined,
  touches: (_state, edit) => [{ writes: placeOf(edit.box), what: 'content' }],
  apply: (state, edit) => undoWith(setText, { box: edit.box, text: state.setText(edit.box, edit.text) }),   // setting gives back the old text
  example: { box: Schema.decodeUnknownSync(TextBoxId)('t_1'), text: Schema.decodeUnknownSync(UserText)('Revenue') },
})

// ---------------------------------------------------------------- charts
export interface Series { readonly name: UserText; readonly points: NonEmpty<Amount | null> }
/** How Office knows a series. It is given once and kept when the order changes, because labels and colours refer to it. A number is never given again, not even after its series has gone. */
export const SeriesNumber = counting('SeriesNumber')
export type SeriesNumber = typeof SeriesNumber.Type
type Numbered<S> = S & { readonly number: SeriesNumber }
/** A series of a chart that is there already has its number. A new one has none yet. */
type Known = Series & { readonly number?: SeriesNumber }
/** Bars or lines that share a pair of axes. A secondary axis exists only because a group uses it. */
export interface PlotGroup<S = Series> { readonly kind: 'bar' | 'line'; readonly axes: 'primary' | 'secondary'; readonly series: NonEmpty<S> }
/** Points with their own place on both axes, so two series can have different dates, and different numbers of points. */
export interface Dots { readonly name: UserText; readonly points: NonEmpty<{ readonly x: Amount; readonly y: Amount }> }
/** Each kind has only what it needs. A pie has no axes, and a scatter has no categories. */
type Plan = { readonly kind: 'axes'; readonly groups: NonEmpty<PlotGroup<Numbered<Series>>> } | { readonly kind: 'scatter'; readonly series: NonEmpty<Numbered<Dots>> } | { readonly kind: 'pie'; readonly slices: Numbered<Series> }
/** A checked chart. Nobody outside can reach what is in it, so it is still as it was checked when it is written. `readonly` alone would not do: it can be taken off without a cast. */
class CheckedChart { readonly #plan: Plan; readonly #next: number; constructor(plan: Plan, next: number) { this.#plan = copy(plan); this.#next = next }
  static plan(chart: CheckedChart): Plan { return chart.#plan }
  static next(chart: CheckedChart): number { return chart.#next } }
export type Chart = CheckedChart
/** A copy, with the next number that a new series would get. That is saved with the chart. Changing the copy changes nothing. */
export const readChart = (chart: Chart): { readonly plan: Plan; readonly next: number } => ({ plan: copy(CheckedChart.plan(chart)), next: CheckedChart.next(chart) })
function copy(plan: Plan): Plan {
  const line = (s: Numbered<Series>): Numbered<Series> => ({ name: s.name, points: each(s.points, (p) => p), number: s.number })
  switch (plan.kind) {
    case 'axes': return { kind: 'axes', groups: each(plan.groups, (g) => ({ kind: g.kind, axes: g.axes, series: each(g.series, line) })) }
    case 'scatter': return { kind: 'scatter', series: each(plan.series, (s) => ({ name: s.name, points: each(s.points, ({ x, y }) => ({ x, y })), number: s.number })) }
    case 'pie': return { kind: 'pie', slices: line(plan.slices) }
    default: return neverHappens(plan)
  }
}
type Wrong = 'no_primary_axis' | 'different_lengths'
const count = (from: number) => { let next = from; return { take: () => Schema.decodeUnknownSync(SeriesNumber)(next++), next: () => next } }
export const makeChart = (groups: NonEmpty<PlotGroup>): Chart | Refusal<Wrong> => build(groups, 0)
/** The same chart with other series. A number only means something in the chart that gave it, so this is the only place that takes one. */
export function changeChart(chart: Chart, groups: NonEmpty<PlotGroup<Known>>): Chart | Refusal<Wrong | 'same_number' | 'unknown_number'> {
  const known = groups.flatMap((g) => g.series.flatMap((s) => s.number ?? [])), next = CheckedChart.next(chart)
  if (new Set(known).size < known.length) return refuse('same_number', 'Two series have the same number')
  if (known.some((n) => n >= next)) return refuse('unknown_number', 'This chart never gave out that number')
  return build(groups, next)
}
function build(groups: NonEmpty<PlotGroup<Known>>, from: number): Chart | Refusal<Wrong> {
  const numbers = count(from)
  if (!groups.some((g) => g.axes === 'primary')) return refuse('no_primary_axis', 'A chart needs a group on the primary axes')
  if (new Set(groups.flatMap((g) => g.series.map((s) => s.points.length))).size > 1) return refuse('different_lengths', 'Every series needs the same number of points')
  return new CheckedChart({ kind: 'axes', groups: each(groups, (g) => ({ kind: g.kind, axes: g.axes, series: each(g.series, (s) => ({ ...s, number: s.number ?? numbers.take() })) })) }, numbers.next())
}
export function makeScatter(series: NonEmpty<Dots>): Chart { const numbers = count(0); return new CheckedChart({ kind: 'scatter', series: each(series, (s) => ({ ...s, number: numbers.take() })) }, numbers.next()) }
export const makePie = (slices: Series): Chart => new CheckedChart({ kind: 'pie', slices: { ...slices, number: Schema.decodeUnknownSync(SeriesNumber)(0) } }, 1)
/** The only function that makes a chart's file part. It writes each series with its own number and its place in the order, and the axes that the groups need. */
export function writeChart(chart: Chart): FilePart {
  const plan = CheckedChart.plan(chart)
  let order = 0; const ser = (s: { readonly number: SeriesNumber }) => element('c:ser', element('c:idx', String(s.number)), element('c:order', String(order++)))
  const inside = () => {
    switch (plan.kind) {
      case 'axes': return plan.groups.map((g) => element(`c:${g.kind}Chart`, ...g.series.map(ser)))
      case 'scatter': return [element('c:scatterChart', ...plan.series.map(ser))]
      case 'pie': return [element('c:pieChart', ser(plan.slices))]
      default: return neverHappens(plan)
    }
  }
  return filePart('xl/charts/chart1.xml', element('c:chartSpace', ...inside()))
}
