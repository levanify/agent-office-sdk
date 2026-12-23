import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import { withoutSeries } from '../../charts/change-series.ts'
import { chartReasons } from '../../charts/chart.ts'
import { seriesNamed } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { chartAt, chartStep, dataOf } from '../../changing/chart-step.ts'
import { linksWithout } from '../../changing/links-after.ts'
import { ChartAt, SeriesRef } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

export const removeSeries = defineEdit<HasCharts, WritesCharts>()({
  ...asStep,
  name: 'removeSeries',
  refuses: chartReasons,
  says: 'Remove series, retaining other colours and labels.',
  input: z.strictObject({ chart: ChartAt, series: SeriesRef }),
  resolve: (file, input) => {
    const found = chartAt(file, input.chart)
    if (isRefusal(found)) return found
    const chart = dataOf(found),
      series = seriesNamed(chart, input.series)
    if (isRefusal(series)) return series
    const next = withoutSeries(chart, series.number, found.source)
    return isRefusal(next) ? next : chartStep(found, next, linksWithout(file, found.at, new Set([series.number])))
  },
  example: { chart: 'Slide 1/Chart 1', series: 'Devices' },
})
