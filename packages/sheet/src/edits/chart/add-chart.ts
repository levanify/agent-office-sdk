import { defineEdit } from '@office/core'
import { addedChart, asNewChart, chartReasons, type HasCharts, type WritesCharts } from '@office/draw'
import { SheetChartInput } from '../../changing/chart-edits.ts'

export const addChart = defineEdit<HasCharts<string>, WritesCharts<string>>()({
  ...asNewChart,
  name: 'addChart',
  refuses: chartReasons,
  says: 'Create an editable chart from cells or values. Use snapshotBins for frequencies or Pareto.',
  input: SheetChartInput,
  resolve: (file, { on, position, ...made }, context) =>
    addedChart(file, file.charts.seat({ on, name: made.name, ...position }, context), made, context),
  example: {
    on: 'Revenue!H2',
    kind: 'scatter',
    snapshotBox: { median: 'exclude' },
    data: { series: [{ values: 'Revenue!B2:B20' }] },
  },
})
