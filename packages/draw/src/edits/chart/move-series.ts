import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { withSeriesAt } from '../../charts/change-series.ts'
import { chartReasons } from '../../charts/chart.ts'
import { seriesSteps } from '../../charts/series-steps.ts'
import { seriesNamed } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { chartAt, chartStep, dataOf } from '../../changing/chart-step.ts'
import { ChartAt, SeriesRef } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

export const moveSeries = defineEdit<HasCharts, WritesCharts>()({
  ...asStep,
  name: 'moveSeries',
  refuses: chartReasons,
  says: 'Reorder series within its type. Pie uses the first.',
  input: taking({
    chart: ChartAt,
    series: SeriesRef,
    to: Schema.Union([
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(255)),
      Schema.Literals(['earlier', 'later', 'reverse']),
    ]).annotate({
      description: 'Plot group index from 1, earlier/later by one, or reverse stacked area layers with series all.',
    }),
  }),
  resolve: (file, input) => {
    const found = chartAt(file, input.chart)
    if (isRefusal(found)) return found
    const chart = dataOf(found)
    if (input.to === 'reverse') {
      if (input.series !== 'all') return refuse('invalid', 'Use series all to reverse every layer')
      const next = withSeriesAt(chart, 'reverse', found.source)
      return isRefusal(next) ? next : chartStep(found, next)
    }
    const series = seriesNamed(chart, input.series)
    if (isRefusal(series)) return series
    const to = typeof input.to === 'number' ? input.to : seriesSteps(chart.spec).get(series.number)?.[input.to]
    if (to === undefined) return refuse('invalid', 'There is no movable series in that direction in this plot group')
    const next = withSeriesAt(chart, { number: series.number, to }, found.source)
    return isRefusal(next) ? next : chartStep(found, next)
  },
  example: { chart: 'Slide 1/Chart 1', series: 'Services', to: 1 },
})
