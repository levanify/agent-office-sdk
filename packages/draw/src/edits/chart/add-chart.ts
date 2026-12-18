import { z } from 'zod'
import { defineEdit } from '@office/core'
import { chartReasons } from '../../charts/chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { ChartPlace } from '../../changing/chart-words.ts'
import { addedChart, ChartMade } from '../../changing/charts-made.ts'
import { asNewChart } from './restore-chart.ts'

export const addChart = defineEdit<HasCharts<string>, WritesCharts<string>>()({
  ...asNewChart, name: 'addChart', refuses: chartReasons,
  says: 'Adds a chart that looks finished without further styling. Finance charts are: bridge, football_field, stacked_with_totals, growth_line, combo, and scatter with a text for each point',
  input: z.strictObject({
    on: z.string().min(1).max(2_000).describe('Where it goes, such as "Slide 3", or "Revenue!H2" for the cell at its top left'), ...ChartMade.shape, position: ChartPlace.optional(),
  }),
  resolve: (file, { on, position, ...made }, context) => addedChart(file, file.charts.seat({ on, name: made.name, ...position }, context), made, context),
  example: { on: 'Slide 1', kind: 'column', title: 'Revenue grew every year', data: { labels: ['2023', '2024', '2025'], series: [{ name: 'Revenue', values: [100, 112, 131] }] } },
})
