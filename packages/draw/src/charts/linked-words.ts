import type { Link } from '../model/margin.ts'
import { openChart, type ChartFiles } from './chart-files.ts'
import { chartSays } from './chart-says.ts'
import { shownSeries } from './find-in-chart.ts'

const most = 12
export const inShort = (all: readonly string[]): string =>
  `${all.slice(0, most).join(', ')}${all.length > most ? ` and ${all.length - most} more` : ''}`
export function linkedWords(files: ChartFiles | undefined, { feeds }: Link): string {
  const opened = files === undefined ? undefined : openChart(files)
  if (opened === undefined || opened.kind === 'kept' || feeds === undefined) return ''
  const { spec } = opened.chart,
    { finance } = spec,
    { columns, rows } = chartSays(opened.chart),
    isDots = spec.plot.kind === 'dots',
    shown = shownSeries(spec).map((s) => s.number)
  const column = (n: number): number =>
      finance?.kind === 'bridge' || finance?.kind === 'gauge'
        ? 0
        : finance?.kind === 'football_field'
          ? ((finance.middle === undefined ? [0, 1] : [0, 2, 1])[n] ?? -1)
          : shown.indexOf(n),
    fed = isDots
      ? []
      : feeds.series
          .map(column)
          .filter((at) => at >= 0)
          .map((at) => at + 1),
    pick = (at: readonly number[]): string => inShort(rows.flatMap((r) => at.map((i) => r[i] ?? '')))
  switch (feeds.part) {
    case 'table':
      return isDots ? pick([2, 3]) : pick([0, ...fed])
    case 'columns':
      return pick(fed)
    case 'values':
      return pick(fed)
    case 'labels':
    case 'outer':
      return pick([0])
    case 'name':
      return feeds.names?.join(', ') ?? columns.filter((_, i) => fed.includes(i)).join(', ')
    case 'x':
      return pick([2])
    case 'y':
      return pick([3])
    case 'size':
      return pick([4])
    case 'ids':
      return inShort(feeds.names ?? [])
    case 'texts':
      return pick([1])
  }
}
