import { child, type Element } from '@office/ooxml'
import { valueOf } from './assembled.ts'
import { linesOf } from './chart.ts'
import type { Axis, ChartSpec } from './chart-spec.ts'
import { innerLayout } from './defaults.ts'
import { extentOf, numberScale } from './scale.ts'

const measured = (layout: Element | undefined): boolean => valueOf(child(layout, 'c:manualLayout'), 'c:w') !== undefined && valueOf(child(layout, 'c:manualLayout'), 'c:h') !== undefined
function roomy(axis: Axis, values: readonly number[]): Axis {
  const extent = extentOf(values)
  if (extent === undefined || (axis.least !== undefined && axis.most !== undefined && axis.least <= extent.least && axis.most >= extent.most)) return axis
  const scale = numberScale({ ...axis, least: undefined, most: undefined, every: undefined }, axis.log === undefined ? { least: Math.min(0, extent.least), most: extent.most + (extent.most - Math.min(0, extent.least)) * 0.12 } : extent, 6)
  return { ...axis, least: scale.least, most: scale.most }
}
export function withRoomForGrowth(spec: ChartSpec): ChartSpec {
  const { plot, finance } = spec
  if (finance?.kind !== 'growth' || plot.kind !== 'axes') return spec
  const values = linesOf(spec).flatMap((l) => l.values.values.filter((v) => typeof v === 'number')), legend = spec.legend !== undefined
  return { ...spec, layout: measured(spec.layout) ? spec.layout : innerLayout(0.1, spec.title === undefined ? 0.06 : 0.18, 0.86, (spec.title === undefined ? 0.8 : 0.68) - (legend ? 0.08 : 0)), plot: { ...plot, first: { ...plot.first, y: roomy(plot.first.y, values) } } }
}
