import { editThrough, inverseThrough, type Through } from '@office/core'
import { addSeries, moveSeries, putChartBack, removeSeries, restoreChart, setAxis, setChartData, setChartStyle, setChartText, setFinanceParts, setSeries, type HasCharts, type WritesCharts } from '@office/draw'
import { chartsRead, chartsWritten } from '../model/charts.ts'
import type { Doc, DocReader } from '../model/doc.ts'
import type { Where } from '../model/targets.ts'

export const inCharts: Readonly<Through<DocReader, Doc, HasCharts<Where>, WritesCharts<Where>>> = { read: chartsRead, write: chartsWritten }
const chart = 'chart 1', labels = ['2023', '2024', '2025'] as const
export const chartEdits = () => [
  editThrough(setChartData, inCharts, { chart, data: { labels: [...labels], series: [{ name: 'Revenue', values: [100, 112, 131] }] } }),
  editThrough(addSeries, inCharts, { chart, data: { series: [{ name: 'Margin', values: [12, 14, 17] }] } }),
  editThrough(removeSeries, inCharts, { chart, series: 'Margin' }),
  editThrough(moveSeries, inCharts, { chart, series: 'Margin', to: 1 }),
  editThrough(setSeries, inCharts, { chart, series: 'Margin', kind: 'line', axis: 'second', colour: { theme: 'accent2' } }),
  editThrough(setAxis, inCharts, { chart, axis: 'values', least: 0, most: 400, format: '#,##0' }),
  editThrough(setFinanceParts, inCharts, { chart, totals: ['2023', '2025'] }),
  editThrough(setChartText, inCharts, { chart, title: 'Revenue grew by a third in two years', legend: 'bottom' }),
  editThrough(setChartStyle, inCharts, { chart, colours: [{ theme: 'accent1' }, { theme: 'accent2' }], gap: 60 }),
] as const
export const chartInverses = () => [inverseThrough(putChartBack, inCharts), inverseThrough(restoreChart, inCharts)] as const
