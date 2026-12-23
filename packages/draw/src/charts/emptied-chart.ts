import { each } from '@office/core'
import type { ChartSpec, Line } from './chart-spec.ts'

const without = (s: Line): Line => ({
  ...s,
  values: { ...s.values, values: s.values.values.map(() => null) },
  labels: undefined,
})
export function emptied(spec: ChartSpec): ChartSpec {
  const { plot } = spec
  switch (plot.kind) {
    case 'axes':
      return {
        ...spec,
        finance: undefined,
        plot: { ...plot, groups: each(plot.groups, (g) => ({ ...g, series: each(g.series, without) })) },
      }
    case 'dots':
      return {
        ...spec,
        plot: {
          ...plot,
          series: each(plot.series, (s) => ({
            ...s,
            y: { ...s.y, values: s.y.values.map(() => null) },
            labels: undefined,
          })),
        },
      }
    case 'pie':
      return { ...spec, plot: { ...plot, shown: without(plot.shown), notShown: plot.notShown.map(without) } }
    case 'rings':
    case 'blocks':
      return { ...spec, finance: undefined, plot: { ...plot, series: each(plot.series, without) } }
  }
}
