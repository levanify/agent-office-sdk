import type { ChartKind } from '@office/draw'

export const chartKindNames = {
  column: 'Columns', stacked_column: 'Stacked columns', percent_column: 'Columns, each 100%', bar: 'Bars', stacked_bar: 'Stacked bars', percent_bar: 'Bars, each 100%', line: 'Lines', area: 'Area', stacked_area: 'Stacked area', percent_area: 'Area, each 100%',
  pie: 'Pie', doughnut: 'Ring', scatter: 'Points', bubble: 'Bubbles', combo: 'Columns with a line', bridge: 'Bridge', football_field: 'Football field', stacked_with_totals: 'Stacked columns with totals', growth_line: 'Line with growth',
} as const satisfies Readonly<Record<ChartKind, string>>
export const firstNumbers = {
  table: { labels: ['2023', '2024', '2025'], series: [{ name: 'Series 1', values: [10, 14, 19] }, { name: 'Series 2', values: [6, 7, 9] }] }, one: { labels: ['2023', '2024', '2025'], series: [{ name: 'Series 1', values: [10, 14, 19] }] },
  bridge: { labels: ['Start', 'Up', 'Down', 'End'], series: [{ name: 'Step', values: [100, 30, -12, 118] }] }, football_field: { labels: ['Method 1', 'Method 2', 'Method 3'], series: [{ name: 'Low', values: [40, 45, 38] }, { name: 'High', values: [60, 72, 66] }] },
  points: { points: [{ name: 'Series 1', x: [1, 2, 3, 4], y: [4, 7, 5, 9] }] }, bubbles: { points: [{ name: 'Series 1', x: [1, 2, 3, 4], y: [4, 7, 5, 9], size: [10, 24, 16, 30] }] },
} as const
export const firstNumbersOf = (kind: ChartKind): (typeof firstNumbers)[keyof typeof firstNumbers] => (kind === 'bridge' || kind === 'football_field' ? firstNumbers[kind] : kind === 'scatter' ? firstNumbers.points : kind === 'bubble' ? firstNumbers.bubbles : kind === 'pie' || kind === 'doughnut' || kind === 'growth_line' ? firstNumbers.one : firstNumbers.table)
