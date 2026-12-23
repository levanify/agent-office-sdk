import { defineEdit } from '@office/core'
import {
  addedChart,
  asNewChart,
  chartReasons,
  ChartMade,
  ChartSize,
  type HasCharts,
  type WritesCharts,
} from '@office/draw'
import { z } from 'zod'
import { Where } from '../../model/targets.ts'

export const addChart = defineEdit<HasCharts<Where>, WritesCharts<Where>>()({
  ...asNewChart,
  name: 'addChart',
  refuses: chartReasons,
  says: 'Adds a chart that needs no further styling. Finance charts are: bridge, football_field, stacked_with_totals, growth_line, combo, and scatter with a text for each point',
  input: z.strictObject({
    where: Where,
    ...ChartMade.shape,
    ...ChartSize.shape,
  }),
  resolve: (file, { where, width, height, ...made }, context) =>
    addedChart(file, file.charts.seat({ on: where, name: made.name, width, height }, context), made, context),
  example: {
    where: 'end',
    kind: 'column',
    title: 'Revenue grew every year',
    data: { labels: ['2023', '2024', '2025'], series: [{ name: 'Revenue', values: [100, 112, 131] }] },
  },
})
