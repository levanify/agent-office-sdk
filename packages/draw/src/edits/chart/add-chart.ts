import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import { saveChart, storedChart } from '../../charts/chart-files.ts'
import { chartReasons } from '../../charts/chart.ts'
import { keyNamed } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { chartKinds, newChart } from '../../charts/new-chart.ts'
import { ChartSource, gather } from '../../changing/chart-source.ts'
import { newLinks } from '../../changing/chart-step.ts'
import { PointRef } from '../../changing/chart-words.ts'
import { asNewChart } from './restore-chart.ts'

export const addChart = defineEdit<HasCharts, WritesCharts>()({
  ...asNewChart, name: 'addChart', refuses: chartReasons,
  says: 'Adds a chart that looks finished without further styling. Finance charts are: bridge, football_field, stacked_with_totals, growth_line, combo, and scatter with a text for each point',
  input: z.strictObject({
    on: z.string().min(1).max(2_000).describe('Where it goes, such as "Slide 3", or "Revenue!H2" for the cell at its top left'), kind: z.enum(chartKinds), data: ChartSource, title: z.string().max(2_000).optional().describe('Say what the chart shows, such as "Revenue doubled in four years"'),
    name: z.string().min(1).max(200).optional(), x: z.number().optional(), y: z.number().optional(), width: z.number().min(20).max(5_000).optional().describe('In points'), height: z.number().min(20).max(5_000).optional(),
    totals: z.array(PointRef).max(1_000).optional().describe('For a bridge, the bars that are totals. Without it, the first and the last'),
  }),
  resolve: (file, input, context) => {
    const seat = file.charts.seat(input, context)
    if (isRefusal(seat)) return seat
    const gathered = gather(file.charts, context, input.data, seat.at)
    if (isRefusal(gathered)) return gathered
    const { data } = gathered, totals: number[] = []
    if (data.kind === 'table') for (const wanted of input.totals ?? []) {
      const count = data.series[0]?.values.values.length ?? 0, at = keyNamed(Array.from({ length: count }, (_, i) => i), data.labels, wanted)
      if (isRefusal(at)) return at
      totals.push(at)
    }
    const source = file.kind === 'sheet' ? { kind: 'placed' } as const : { kind: 'table', sheet: 'Sheet1', row: 1, column: 1 } as const
    const chart = newChart({ kind: input.kind, data, title: input.title, source, totals: input.totals === undefined ? undefined : [...new Set(totals)].sort((a, b) => a - b) }, file.charts.house(seat.at))
    return isRefusal(chart) ? chart : { seat, chart: storedChart(file.charts.fresh(saveChart(chart))), links: newLinks(gathered.links) }
  },
  example: { on: 'Slide 1', kind: 'column', title: 'Revenue grew every year', data: { labels: ['2023', '2024', '2025'], series: [{ name: 'Revenue', values: [100, 112, 131] }] } },
})
