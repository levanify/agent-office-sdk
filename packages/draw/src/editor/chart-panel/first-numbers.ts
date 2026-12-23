import type { ChartKind } from '../../charts/chart-kinds.data.ts'
import { firstNumbers } from './chart-kinds.data.ts'

const beginsWith: Readonly<Partial<Record<ChartKind, keyof typeof firstNumbers>>> = {
  bridge: 'bridge',
  football_field: 'football_field',
  gauge: 'gauge',
  candlestick: 'candlestick',
  high_low_close: 'high_low_close',
  scatter: 'points',
  bubble: 'bubbles',
  pie: 'one',
  doughnut: 'one',
  growth_line: 'one',
  funnel: 'funnel',
  treemap: 'one',
  sunburst: 'one',
}
export const firstNumbersOf = (kind: ChartKind): (typeof firstNumbers)[keyof typeof firstNumbers] =>
  firstNumbers[beginsWith[kind] ?? 'table']
