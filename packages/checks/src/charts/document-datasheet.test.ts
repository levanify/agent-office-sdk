import { chartKinds, type ChartKind } from '@office/draw'
import { OfficePackage, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'
function valuesFor(kind: ChartKind, value: number) {
  const labels = ['Year one', 'Year two', 'Year three']
  const series = [
    { name: 'Revenue', values: [25, value, 80] },
    { name: 'Spend', values: [4, 7, 28] },
  ]
  switch (kind) {
    case 'bubble':
    case 'scatter':
      return {
        points: [
          { name: 'Region', x: [25, 42, 54], y: [10, value, 62], ...(kind === 'bubble' ? { size: [8, 49, 16] } : {}) },
        ],
      }
    case 'pie':
    case 'doughnut':
    case 'growth_line':
    case 'funnel':
    case 'treemap':
    case 'sunburst':
      return { labels, series: series.slice(0, 1) }
    case 'bridge':
      return { labels: ['Open', 'Sales', 'Close'], series: [{ name: 'Step', values: [50, value, 50 + value] }] }
    case 'gauge':
      return { labels: ['Score', 'Minimum', 'Maximum'], series: [{ name: 'Score', values: [value, 0, 90] }] }
    case 'football_field':
      return {
        labels,
        series: [
          { name: 'Low', values: [12, value, 38] },
          { name: 'High', values: [87, 90, 98] },
        ],
      }
    case 'candlestick':
    case 'high_low_close':
      return {
        labels,
        series: [
          ...(kind === 'candlestick' ? [{ name: 'Open', values: [25, value, 80] }] : []),
          { name: 'High', values: [90, 91, 98] },
          { name: 'Low', values: [4, 7, 28] },
          { name: 'Close', values: [30, value, 60] },
        ],
      }
    case 'area':
    case 'bar':
    case 'column':
    case 'combo':
    case 'line':
    case 'percent_area':
    case 'percent_bar':
    case 'percent_column':
    case 'radar':
    case 'filled_radar':
    case 'stacked_area':
    case 'stacked_bar':
    case 'stacked_column':
    case 'stacked_with_totals':
      return { labels, series }
  }
}
it('H03 H09 changes the underlying numbers in every Word chart family and reopens each embedded workbook [cap:DO-41]', () => {
  expect(chartKinds).toHaveLength(27)
  for (const kind of chartKinds) {
    const work = chartIn.text({ kind, data: valuesFor(kind, 37), title: 'Sales by segment' })
    const type = work.says().kind
    const returned = work.again()
    returned.run('setChartData', { data: valuesFor(kind, 52) })
    const updated = returned.again(),
      { xml, workbook } = updated.files()
    expect(updated.says().kind, kind).toBe(type)
    expect(updated.says().title, kind).toBe('Sales by segment')
    if (!workbook) throw Error('Missing embedded data for ' + kind)
    const book = OfficePackage.open(workbook)
    const worksheet = book.paths
      .filter((path) => /^xl\/worksheets\/sheet\d+\.xml$/.test(path))
      .map((path) => book.text(path))
      .join('')
    for (const stored of [writeXml(xml, false), worksheet]) {
      expect(stored, kind).toContain('>52<')
      expect(stored, kind).not.toContain('>37<')
      if (kind === 'bubble') expect(stored).toContain('>49<')
      if (kind === 'football_field') expect(stored).toContain('>90<')
    }
  }
})
