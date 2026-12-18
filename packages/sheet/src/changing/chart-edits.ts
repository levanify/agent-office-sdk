import { editThrough, inverseThrough, type Through } from '@office/core'
import {
  addChart, addSeries, copyChart, moveSeries, putChartBack, removeSeries, restoreChart, setAxis, setChartData, setChartStyle, setChartText, setFinanceParts, setSeries, type HasCharts, type WritesCharts,
} from '@office/draw'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { chartsEdited, chartsWritten } from './book-charts.ts'

const through: Readonly<Through<WorkbookReader, Workbook, HasCharts<string>, WritesCharts<string>>> = { read: chartsEdited, write: chartsWritten }
const chart = 'Revenue!Chart 1'
export const chartEdits = () => [
  editThrough(addChart, through, { on: 'Revenue!H2', kind: 'column', title: 'Revenue grew every year', data: { range: 'Revenue!A1:D6' } }),
  editThrough(setChartData, through, { chart, data: { range: 'Revenue!A1:E6' } }),
  editThrough(addSeries, through, { chart, data: { series: [{ name: '=Revenue!E1', values: 'Revenue!E2:E6' }] } }),
  editThrough(removeSeries, through, { chart, series: 'Devices' }),
  editThrough(moveSeries, through, { chart, series: 'Services', to: 1 }),
  editThrough(setSeries, through, { chart, series: 'Margin', kind: 'line', axis: 'second', colour: { theme: 'accent2' } }),
  editThrough(setAxis, through, { chart, axis: 'values', least: 0, most: 400, format: '#,##0' }),
  editThrough(setFinanceParts, through, { chart: 'Revenue!Bridge', totals: ['2024', '2025'] }),
  editThrough(setChartText, through, { chart, title: 'Cloud now makes more than half of revenue', legend: 'bottom' }),
  editThrough(setChartStyle, through, { chart, colours: [{ theme: 'accent1' }, { theme: 'accent2' }], gap: 60 }),
  editThrough(copyChart, through, { chart, to: 'Revenue!H20' }),
] as const
export const chartInverses = () => [inverseThrough(putChartBack, through), inverseThrough(restoreChart, through)] as const
