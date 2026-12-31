import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse, type Refusal } from '@office/core'
import { withDots, withSeries, withStraight } from '../../charts/change-series.ts'
import { chartReasons, type Chart, type Wrong } from '../../charts/chart.ts'
import { flatKinds } from '../../charts/chart-spec.ts'
import { nameOf, seriesNamed, shownSeries } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { ChartSource, gather } from '../../changing/chart-source.ts'
import { chartAt, chartStep, dataOf, newLinks } from '../../changing/chart-step.ts'
import { feeding } from '../../changing/linked-charts.ts'
import { ChartAt, SeriesRef } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

function inTurn<T>(
  chart: Chart,
  items: readonly T[],
  add: (chart: Chart, item: T) => Chart | Refusal<Wrong>,
): Chart | Refusal<Wrong> {
  let next = chart
  for (const item of items) {
    const made = add(next, item)
    if (isRefusal(made)) return made
    next = made
  }
  return next
}
export const addSeries = defineEdit<HasCharts, WritesCharts>()({
  ...asStep,
  name: 'addSeries',
  refuses: chartReasons,
  says: 'Add series or a line at a fixed value or series mean.',
  input: taking({
    chart: ChartAt,
    data: Schema.optional(ChartSource),
    kind: Schema.optional(Schema.Literals(flatKinds)),
    axis: Schema.optional(Schema.Literals(['first', 'second'])),
    straight: Schema.optional(
      taking({
        at: Schema.optional(Schema.Finite),
        averageOf: Schema.optional(SeriesRef),
        name: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))),
      }),
    ).annotate({ description: 'Instead of data: a dashed line' }),
  }),
  resolve: (file, input, context) => {
    const found = chartAt(file, input.chart)
    if (isRefusal(found)) return found
    const chart = dataOf(found),
      { straight } = input
    if ((straight === undefined) === (input.data === undefined))
      return refuse('invalid', 'Give either "data" or "straight"')
    if (straight !== undefined) {
      const of = straight.averageOf === undefined ? undefined : seriesNamed(chart, straight.averageOf)
      if (isRefusal(of)) return of
      if ((of === undefined) === (straight.at === undefined))
        return refuse('invalid', 'Give either "at" or "averageOf"')
      const at = of === undefined ? { value: straight.at ?? 0 } : { averageOf: of.number },
        next = withStraight(
          chart,
          at,
          input.axis,
          straight.name ??
            (of === undefined ? 'Target' : `Average of ${nameOf(of, shownSeries(chart.spec).indexOf(of))}`),
          found.house,
          found.source,
        )
      return isRefusal(next) ? next : chartStep(found, next)
    }
    const gathered = gather(file.charts, context, input.data ?? {}, found.at)
    if (isRefusal(gathered)) return gathered
    const { data } = gathered,
      made =
        data.kind === 'dots'
          ? inTurn(chart, data.series, (to, dots) => withDots(to, dots, found.house, found.source))
          : inTurn(chart, data.series, (to, series) =>
              withSeries(to, series, { kind: input.kind, on: input.axis }, found.source),
            )
    return isRefusal(made)
      ? made
      : chartStep(
          found,
          made,
          newLinks(
            feeding(
              gathered.links,
              data.series.map((_, i) => chart.spec.nextSeries + i),
              false,
            ),
          ),
        )
  },
  example: {
    chart: 'Slide 1/Chart 1',
    data: { series: [{ name: 'Margin', values: [0.21, 0.22, 0.24], format: '0%' }] },
    kind: 'line',
    axis: 'second',
  },
})
