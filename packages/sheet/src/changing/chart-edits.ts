import { z } from 'zod'
import { isRefusal, refuse, editThrough, inverseThrough, type Through, type Edit } from '@office/core'
import {
  ChartInput,
  type ChartHere,
  addSeries,
  copyChart,
  moveSeries,
  putChartBack,
  removeSeries,
  restoreChart,
  setAxis,
  setChartData,
  setChartStyle,
  setChartText,
  setFinanceParts,
  SeriesInput,
  SeriesErrors,
  type ChartStep,
  type HasCharts,
  type WritesCharts,
} from '@office/draw'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { chartsEdited, chartsWritten } from './book-charts.ts'

const through: Readonly<Through<WorkbookReader, Workbook, HasCharts<string>, WritesCharts<string>>> = {
  read: chartsEdited,
  write: chartsWritten,
}
const independent: Readonly<Through<WorkbookReader, Workbook, HasCharts<string>, WritesCharts<string>>> = {
  write: chartsWritten,
  read: (book) => {
    const file = chartsEdited(book)
    return {
      ...file,
      charts: {
        ...file.charts,
        find: (address) => {
          const id = file.charts.find(address)
          if (isRefusal(id)) return id
          if (book.sheets.some((s) => s.parts.pivots?.some((p) => String(p.chart) === id)))
            return refuse('invalid', 'Detach this chart from the pivot before changing its source or series')
          return id
        },
      },
    }
  },
}
const chart = 'Revenue!Chart 1'
const Range = z
  .string()
  .min(1)
  .max(2_000)
  .describe('One row or column with a nonnegative error amount per point, such as Revenue!B2:B6')
const paired = z.strictObject({ plusRange: Range, minusRange: Range })
export const SheetSeriesInput = z.strictObject({
  ...SeriesInput.shape,
  errors: z
    .union([...SeriesErrors.options, paired])
    .nullable()
    .optional(),
})
export const SheetChartInput = z.strictObject({
  ...ChartInput.shape,
  snapshotBox: z
    .strictObject({ median: z.enum(['include', 'exclude']) })
    .optional()
    .describe(
      'Static box and whisker using scatter series. Give one local sample in data.series. Include or exclude the median in odd halves.',
    ),
})
export const chartEdits = (
  addChart: Edit<HasCharts<string>, WritesCharts<string>, 'addChart', z.infer<typeof SheetChartInput>, ChartHere>,
  setSeries: Edit<HasCharts, WritesCharts, 'setSeries', z.infer<typeof SheetSeriesInput>, ChartStep>,
) =>
  [
    editThrough(addChart, through, {
      on: 'Revenue!H2',
      kind: 'column',
      title: 'Revenue grew every year',
      data: { range: 'Revenue!A1:D6' },
    }),
    editThrough(setChartData, independent, { chart, data: { range: 'Revenue!A1:E6' } }),
    editThrough(addSeries, independent, {
      chart,
      data: { series: [{ name: '=Revenue!E1', values: 'Revenue!E2:E6' }] },
    }),
    editThrough(removeSeries, independent, { chart, series: 'Devices' }),
    editThrough(moveSeries, independent, { chart, series: 'Services', to: 1 }),
    editThrough(setSeries, through, {
      chart,
      series: 'Margin',
      kind: 'line',
      axis: 'second',
      colour: { theme: 'accent2' },
    }),
    editThrough(setAxis, through, { chart, axis: 'values', least: 0, most: 400, format: '#,##0' }),
    editThrough(setFinanceParts, through, { chart: 'Revenue!Bridge', totals: ['2024', '2025'] }),
    editThrough(setChartText, through, { chart, title: 'Cloud now makes more than half of revenue', legend: 'bottom' }),
    editThrough(setChartStyle, through, { chart, colours: [{ theme: 'accent1' }, { theme: 'accent2' }], gap: 60 }),
    editThrough(copyChart, through, { chart, to: 'Revenue!H20' }),
  ] as const
export const chartInverses = () =>
  [inverseThrough(putChartBack, through), inverseThrough(restoreChart, through)] as const
