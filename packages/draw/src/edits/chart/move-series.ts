import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import { withSeriesAt } from '../../charts/change-series.ts'
import { chartReasons } from '../../charts/chart.ts'
import { seriesNamed } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { chartAt, chartStep, dataOf } from '../../changing/chart-step.ts'
import { ChartAt, SeriesRef } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

export const moveSeries = defineEdit<HasCharts, WritesCharts>()({
  ...asStep, name: 'moveSeries', refuses: chartReasons, says: 'Puts a series at another position. In a chart of columns and lines, among those of its own kind. A pie shows the first',
  input: z.strictObject({ chart: ChartAt, series: SeriesRef, to: z.int().min(1).max(255).describe('1 for the first') }),
  resolve: (file, input) => {
    const found = chartAt(file, input.chart)
    if (isRefusal(found)) return found
    const chart = dataOf(found), series = seriesNamed(chart, input.series)
    if (isRefusal(series)) return series
    const next = withSeriesAt(chart, series.number, input.to, found.source)
    return isRefusal(next) ? next : chartStep(found, next)
  },
  example: { chart: 'Slide 1/Chart 1', series: 'Services', to: 1 },
})
