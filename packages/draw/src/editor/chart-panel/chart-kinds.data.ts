import type { ChartKind } from '../../charts/chart-kinds.data.ts'

export const chartKindNames: Readonly<Record<ChartKind, string>> = {
  column: 'Columns',
  stacked_column: 'Stacked columns',
  percent_column: 'Columns, each 100%',
  bar: 'Bars',
  stacked_bar: 'Stacked bars',
  percent_bar: 'Bars, each 100%',
  line: 'Lines',
  area: 'Area',
  stacked_area: 'Stacked area',
  percent_area: 'Area, each 100%',
  pie: 'Pie',
  doughnut: 'Ring',
  radar: 'Radar',
  filled_radar: 'Filled radar',
  funnel: 'Funnel',
  treemap: 'Treemap',
  sunburst: 'Sunburst',
  candlestick: 'Candlestick',
  high_low_close: 'High, low and close',
  scatter: 'Points',
  bubble: 'Bubbles',
  combo: 'Columns with a line',
  bridge: 'Bridge',
  football_field: 'Football field',
  stacked_with_totals: 'Stacked columns with totals',
  growth_line: 'Line with growth',
  gauge: 'Gauge',
}
export const firstNumbers = {
  table: {
    labels: ['2023', '2024', '2025'],
    series: [
      { name: 'Series 1', values: [10, 14, 19] },
      { name: 'Series 2', values: [6, 7, 9] },
    ],
  },
  one: { labels: ['2023', '2024', '2025'], series: [{ name: 'Series 1', values: [10, 14, 19] }] },
  funnel: { labels: ['Visits', 'Baskets', 'Orders'], series: [{ name: 'Series 1', values: [19, 14, 10] }] },
  bridge: { labels: ['Start', 'Up', 'Down', 'End'], series: [{ name: 'Step', values: [100, 30, -12, 118] }] },
  football_field: {
    labels: ['Method 1', 'Method 2', 'Method 3'],
    series: [
      { name: 'Low', values: [40, 45, 38] },
      { name: 'High', values: [60, 72, 66] },
    ],
  },
  gauge: {
    labels: ['Score', 'Low', 'Fair', 'Good', 'Maximum'],
    series: [{ name: 'Score', values: [72, 0, 50, 80, 100] }],
  },
  points: { points: [{ name: 'Series 1', x: [1, 2, 3, 4], y: [4, 7, 5, 9] }] },
  bubbles: { points: [{ name: 'Series 1', x: [1, 2, 3, 4], y: [4, 7, 5, 9], size: [10, 24, 16, 30] }] },
  candlestick: {
    labels: [46_027, 46_028, 46_029, 46_030, 46_031],
    labelFormat: 'd mmm',
    series: [
      { name: 'Open', values: [100, 104, 103, 108, 106] },
      { name: 'High', values: [106, 107, 110, 111, 109] },
      { name: 'Low', values: [98, 101, 102, 104, 103] },
      { name: 'Close', values: [104, 103, 108, 106, 108] },
    ],
  },
  high_low_close: {
    labels: [46_027, 46_028, 46_029, 46_030, 46_031],
    labelFormat: 'd mmm',
    series: [
      { name: 'High', values: [106, 107, 110, 111, 109] },
      { name: 'Low', values: [98, 101, 102, 104, 103] },
      { name: 'Close', values: [104, 103, 108, 106, 108] },
    ],
  },
} as const
