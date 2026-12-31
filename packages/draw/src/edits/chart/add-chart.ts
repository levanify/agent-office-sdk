import { Schema } from 'effect'
import { taking, defineEdit } from '@office/core'
import { chartReasons } from '../../charts/chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { ChartPlace } from '../../changing/chart-words.ts'
import { addedChart, ChartMade } from '../../changing/charts-made.ts'
import { asNewChart } from './restore-chart.ts'

export const ChartInput = taking({
  on: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
    description: 'Slide or top left cell',
  }),
  ...ChartMade.fields,
  position: Schema.optional(ChartPlace),
})
export const addChart = defineEdit<HasCharts<string>, WritesCharts<string>>()({
  ...asNewChart,
  name: 'addChart',
  refuses: chartReasons,
  says: 'Chart cells or values. Use snapshotBins for frequencies or Pareto.',
  input: ChartInput,
  resolve: (file, { on, position, ...made }, context) =>
    addedChart(file, file.charts.seat({ on, name: made.name, ...position }, context), made, context),
  example: {
    on: 'Slide 1',
    kind: 'column',
    title: 'Revenue grew every year',
    data: { labels: ['2023', '2024', '2025'], series: [{ name: 'Revenue', values: [100, 112, 131] }] },
  },
})
