import { each } from '@office/core'
import { linesOf, rowsOf } from './chart.ts'
import type { Axes, ChartSpec, NumberLook } from './chart-spec.ts'

const followed = (look: NumberLook | undefined, before: string | undefined, now: string | undefined): NumberLook | undefined => (look?.linked === true && now !== undefined && now !== before && look.code === before ? { ...look, code: now } : look)
const formatOn = (spec: ChartSpec, on: 'first' | 'second'): string | undefined => (spec.plot.kind === 'axes' ? spec.plot.groups.find((g) => g.on === on)?.series[0].values.format : undefined)
export function withFollowedFormats(before: ChartSpec, spec: ChartSpec): ChartSpec {
  const { plot } = spec, was = new Map(linesOf(before).map((l) => [l.number, l.values.format])), rows = rowsOf(before)
  if (plot.kind !== 'axes') return spec
  const axes = (a: Axes, on: 'first' | 'second'): Axes => ({ x: { ...a.x, format: followed(a.x.format, rows?.labels.format ?? 'General', plot.rows.labels.format) }, y: { ...a.y, format: followed(a.y.format, formatOn(before, on), formatOn(spec, on)) } })
  const groups = each(plot.groups, (g) => ({ ...g, series: each(g.series, (s) => (s.labels === undefined ? s : { ...s, labels: { ...s.labels, format: followed(s.labels.format, was.get(s.number), s.values.format) } })) }))
  const changed = plot.groups.flatMap((g) => g.series).some((s) => was.has(s.number) && was.get(s.number) !== s.values.format) || rows?.labels.format !== plot.rows.labels.format
  return changed ? { ...spec, plot: { ...plot, groups, first: axes(plot.first, 'first'), second: plot.second === undefined ? undefined : axes(plot.second, 'second') } } : spec
}
