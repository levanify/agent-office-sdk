import type { Link } from '../model/margin.ts'
import { openChart, type ChartFiles } from './chart-files.ts'
import { chartSays } from './chart-says.ts'

const most = 12
export const inShort = (all: readonly string[]): string => `${all.slice(0, most).join(', ')}${all.length > most ? ` and ${all.length - most} more` : ''}`
export function linkedWords(files: ChartFiles | undefined, { feeds }: Link): string {
  const opened = files === undefined ? undefined : openChart(files)
  if (opened === undefined || opened.kind === 'kept' || feeds === undefined) return ''
  const { columns, rows } = chartSays(opened.chart), isDots = opened.chart.spec.plot.kind === 'dots', fed = isDots ? [] : feeds.series.map((n) => n + 1), pick = (at: readonly number[]): string => inShort(rows.flatMap((r) => at.map((i) => r[i] ?? '')))
  switch (feeds.part) {
    case 'table': return isDots ? pick([2, 3]) : pick([0, ...fed])
    case 'columns': return pick(fed)
    case 'values': return pick(fed)
    case 'labels': case 'outer': return pick([0])
    case 'name': return feeds.names?.join(', ') ?? columns.filter((_, i) => fed.includes(i)).join(', ')
    case 'x': return pick([2])
    case 'y': return pick([3])
    case 'size': return pick([4])
    case 'texts': return pick([1])
  }
}
