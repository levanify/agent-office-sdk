import { refuse, type Refusal } from '@office/core'
import { blockKindOf } from './block-rules.ts'
import type { Drawn } from './chart-rules.data.ts'
import { drawnAs, type Wrong } from './chart.ts'
import type { GroupKind, Plot, RowLabels, Stack } from './chart-spec.ts'
import { isNumber, type NewDots } from './new-data.ts'
export const plainChartKinds = [
  'column',
  'stacked_column',
  'percent_column',
  'bar',
  'stacked_bar',
  'percent_bar',
  'line',
  'area',
  'stacked_area',
  'percent_area',
  'pie',
  'doughnut',
  'radar',
  'filled_radar',
  'funnel',
  'treemap',
  'sunburst',
  'candlestick',
  'high_low_close',
  'scatter',
  'bubble',
] as const
export type PlainKind = (typeof plainChartKinds)[number]
export const onAxes: Readonly<Partial<Record<PlainKind, readonly [GroupKind, Stack]>>> = {
  column: ['column', 'none'],
  stacked_column: ['column', 'stacked'],
  percent_column: ['column', 'percent'],
  bar: ['bar', 'none'],
  stacked_bar: ['bar', 'stacked'],
  percent_bar: ['bar', 'percent'],
  line: ['line', 'none'],
  area: ['area', 'none'],
  stacked_area: ['area', 'stacked'],
  percent_area: ['area', 'percent'],
  radar: ['radar', 'none'],
  filled_radar: ['filled_radar', 'none'],
  candlestick: ['candlestick', 'none'],
  high_low_close: ['high_low_close', 'none'],
}
export function drawnFor(kind: PlainKind): Drawn {
  const to = onAxes[kind]
  if (to !== undefined) return drawnAs({ kind: to[0], stack: to[1] })
  return blockKindOf(kind) ?? (kind === 'pie' ? 'pie' : 'rings')
}
export interface KindChange {
  readonly linkedSteps?: boolean | undefined
  readonly kind: PlainKind
  readonly dots?: readonly NewDots[] | undefined
  readonly labels?: RowLabels | undefined
  readonly mayLose?: boolean | undefined
}
export const wouldLose = (pieces: readonly string[], may: boolean | undefined): Refusal<Wrong> | undefined =>
  pieces.length === 0 || may === true
    ? undefined
    : refuse(
        'would_lose',
        `${[...new Set(pieces)].join(' and ')} would be lost, because the new kind has none. Send "mayLose": true if they may go`,
      )

export function sharedX(plot: Extract<Plot, { readonly kind: 'dots' }>): boolean {
  const first = plot.series[0].x.values
  return plot.series.every(({ x }) => x.values.length === first.length && x.values.every((v, i) => v === first[i]))
}
export function canSwitchPoints(plot: Plot): boolean {
  if (plot.kind === 'dots') return !plot.sized && sharedX(plot)
  return (
    plot.kind === 'axes' && plot.rows.labels.kind === 'numbers' && plot.rows.labels.levels[0]?.some(isNumber) === true
  )
}
