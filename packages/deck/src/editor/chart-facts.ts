import { chartSays, nameOf, openChart, plainChartKinds, shownSeries, type Chart } from '@office/draw'
import type { DeckReader } from '../model/deck.ts'

type Cell = string | number | null
export interface GridOfChart { readonly kind: 'table' | 'dots'; readonly heads: readonly string[]; readonly rows: readonly (readonly string[])[]; readonly fixedHeads: boolean }
export interface SeriesFacts { readonly name: string; readonly kind: string; readonly axis: 'first' | 'second'; readonly smooth: boolean; readonly labels: readonly string[] }
export interface AxisFacts { readonly least: number | undefined; readonly most: number | undefined; readonly every: number | undefined; readonly log: boolean; readonly title: string; readonly format: string; readonly shown: boolean; readonly grid: boolean; readonly backwards: boolean; readonly unit: number | undefined; readonly labels: 'next' | 'low' | 'high' | 'none' }
export interface ChartFacts {
  readonly editable: boolean
  readonly why: string
  readonly kind: string
  readonly finance: string | undefined
  readonly title: string
  readonly notes: readonly string[]
  readonly legend: 'right' | 'left' | 'top' | 'bottom' | 'corner' | 'none'
  readonly table: boolean
  readonly blanks: 'gap' | 'zero' | 'joined'
  readonly gap: number | undefined
  readonly series: readonly SeriesFacts[]
  readonly axes: Readonly<Partial<Record<AxisName, AxisFacts>>>
  readonly grid: GridOfChart
  readonly totals: readonly string[]
  readonly growth: { readonly from: string; readonly to: string } | undefined
  readonly points: readonly string[]
  readonly linked: boolean
}
export const axisNames = ['labels', 'values', 'second_values'] as const
export type AxisName = (typeof axisNames)[number]
const said = (value: Cell | undefined): string => (value === null || value === undefined ? '' : String(value))
const nothing = { editable: false, kind: '', finance: undefined, title: '', notes: [], legend: 'none', table: false, blanks: 'gap', gap: undefined, series: [], axes: {}, grid: { kind: 'table', heads: [], rows: [], fixedHeads: true }, totals: [], growth: undefined, points: [], linked: false } as const
type Axis = NonNullable<Extract<Chart['spec']['plot'], { readonly kind: 'axes' }>['second']>['y']
const axisFacts = (a: Axis): AxisFacts => ({ least: a.least, most: a.most, every: a.every, log: a.log !== undefined, title: a.title?.text ?? '', format: a.format?.code ?? '', shown: !a.hidden, grid: a.grid !== undefined, backwards: a.backwards, unit: a.unit?.size, labels: a.labels })

export function gridOfChart({ spec }: Chart): GridOfChart {
  const { plot, finance } = spec
  if (plot.kind === 'dots') return { kind: 'dots', fixedHeads: true, heads: ['Series', 'x', 'y', ...(plot.sized ? ['Size'] : []), 'Label'], rows: plot.series.flatMap((s, n) => s.keys.map((_, i) => [nameOf(s, n), said(s.x.values[i]), said(s.y.values[i]), ...(plot.sized ? [said(s.size?.values[i])] : []), said(s.labels?.cells?.texts[i])])) }
  const { levels } = plot.rows.labels, inner = levels[0], label = (i: number): string => said(inner?.[i]), make = (columns: readonly { readonly name: string; readonly values: readonly Cell[] }[], fixedHeads: boolean): GridOfChart => ({ kind: 'table', fixedHeads, heads: ['', ...columns.map((c) => c.name)], rows: plot.rows.keys.map((_, i) => [label(i), ...columns.map((c) => said(c.values[i]))]) })
  if (finance?.kind === 'bridge') return make([{ name: 'Step', values: finance.steps.values }], true)
  if (finance?.kind === 'football_field') return make([{ name: 'Low', values: finance.low.values }, ...(finance.middle === undefined ? [] : [{ name: 'Middle', values: finance.middle.values }]), { name: 'High', values: finance.high.values }], true)
  return make(shownSeries(spec).map((s, i) => ({ name: nameOf(s, i), values: 'keys' in s ? s.y.values : s.values.values })), false)
}
export const readCell = (text: string): Cell => { const plain = text.trim(), n = Number(plain.replace(/(?<=\d),(?=\d{3}\b)/g, '').replace(/%$/, '')); return plain === '' ? null : Number.isFinite(n) ? (plain.endsWith('%') ? n / 100 : n) : plain }
export function dataOfGrid({ kind, heads, rows }: GridOfChart): Readonly<Record<string, unknown>> {
  const filled = rows.filter((r) => r.some((c) => c.trim() !== ''))
  if (kind === 'table') return { labels: filled.map((r) => r[0] ?? ''), series: heads.slice(1).map((name, i) => ({ name, values: filled.map((r) => readCell(r[i + 1] ?? '')) })) }
  const sized = heads.length > 4, names = [...new Set(filled.map((r) => r[0] ?? ''))]
  return { points: names.map((name) => { const own = filled.filter((r) => (r[0] ?? '') === name), texts = own.map((r) => { const t = (r.at(-1) ?? '').trim(); return t === '' ? null : t }); return { name, x: own.map((r) => readCell(r[1] ?? '')), y: own.map((r) => readCell(r[2] ?? '')), ...(sized ? { size: own.map((r) => readCell(r[3] ?? '')) } : {}), ...(texts.some((t) => t !== null) ? { texts } : {}) } }) }
}
function kindOf({ plot }: Chart['spec']): string {
  if (plot.kind === 'dots') return plot.sized ? 'bubble' : 'scatter'
  if (plot.kind !== 'axes') return plot.kind === 'pie' ? 'pie' : 'doughnut'
  const [g] = plot.groups, name = `${g.stack === 'none' ? '' : `${g.stack}_`}${g.kind}`
  return plot.groups.length > 1 ? 'mixed' : plainChartKinds.find((k) => k === name) ?? 'mixed'
}
export function chartFacts(deck: DeckReader, at: string): ChartFacts | undefined {
  const files = deck.charts.files(at), opened = files === undefined ? undefined : openChart(files)
  if (opened === undefined) return undefined
  if (opened.kind === 'kept') return { ...nothing, why: opened.why }
  const { chart } = opened, { spec } = chart, { plot, finance, legend } = spec, says = chartSays(chart), names = plot.kind === 'dots' ? [] : says.rows.map((r) => r[0] ?? ''), label = (key: number): string => (plot.kind === 'dots' ? '' : names[plot.rows.keys.indexOf(key)] ?? '')
  const groupOf = (number: number): { readonly kind: string; readonly on: 'first' | 'second' } => { const g = plot.kind === 'axes' ? plot.groups.find((one) => one.series.some((s) => s.number === number)) : undefined; return { kind: g?.kind ?? '', on: g?.on ?? 'first' } }
  return {
    editable: true, why: '', kind: kindOf(spec), finance: finance?.kind, title: spec.title?.text ?? '', notes: says.notes, legend: legend?.side ?? 'none', table: spec.table !== undefined, blanks: spec.blanks, gap: plot.kind === 'axes' ? plot.groups.find((g) => g.kind === 'column' || g.kind === 'bar')?.gap : undefined,
    series: shownSeries(spec).map((s, i) => { const { kind, on } = groupOf(s.number); return { name: nameOf(s, i), kind, axis: on, smooth: s.smooth, labels: s.labels?.gone === true ? [] : s.labels?.shows ?? [] } }),
    axes: plot.kind === 'axes' || plot.kind === 'dots' ? { labels: axisFacts(plot.first.x), values: axisFacts(plot.first.y), ...(plot.kind === 'axes' && plot.second !== undefined ? { second_values: axisFacts(plot.second.y) } : {}) } : {},
    grid: gridOfChart(chart), totals: finance?.kind === 'bridge' ? finance.totals.map(label) : [], growth: finance?.kind === 'growth' ? { from: label(finance.fromRow), to: label(finance.toRow) } : undefined, points: names, linked: deck.margin.links.some((l) => l.at === at || l.at.startsWith(`${at}/`)),
  }
}
