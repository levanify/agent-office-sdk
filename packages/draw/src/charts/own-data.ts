import { each, isRefusal } from '@office/core'
import { makeChart, type Chart } from './chart.ts'
import type { ChartSpec, Line, Plot } from './chart-spec.ts'
import { withoutPlaces } from './table-place.ts'

const shared = (line: Line): Line => ({ ...line, ownLabels: undefined })
function oneTable(plot: Plot): Plot {
  switch (plot.kind) {
    case 'axes':
      return { ...plot, groups: each(plot.groups, (g) => ({ ...g, series: each(g.series, shared) })) }
    case 'pie':
      return { ...plot, shown: shared(plot.shown), notShown: plot.notShown.map(shared) }
    case 'rings':
    case 'blocks':
      return { ...plot, series: each(plot.series, shared) }
    case 'dots':
      return plot
  }
}
export function ownData(chart: Chart): Chart {
  const { spec } = chart
  if (spec.source.kind === 'table') return chart
  const next: ChartSpec = {
      ...spec,
      plot: oneTable(withoutPlaces(spec.plot)),
      source: { kind: 'table', sheet: 'Sheet1', row: 1, column: 1 },
    },
    made = makeChart(next)
  return isRefusal(made) ? chart : made
}
