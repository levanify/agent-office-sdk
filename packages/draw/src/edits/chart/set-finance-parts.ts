import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, type Refusal } from '@office/core'
import { withFinanceParts } from '../../charts/change-finance.ts'
import { chartReasons } from '../../charts/chart.ts'
import { pointNamed, seriesNamed, shownSeries } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import type { Data } from '../../charts/chart-spec.ts'
import { Values, Gathering } from '../../changing/chart-source.ts'
import { chartAt, chartStep, dataOf, hiddenRows, newLinks, type ChartReason } from '../../changing/chart-step.ts'
import { fieldRoles, linksWithout } from '../../changing/links-after.ts'
import { ChartAt, LineLook, PointRef, SeriesRef } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

export const setFinanceParts = defineEdit<HasCharts, WritesCharts>()({
  ...asStep,
  name: 'setFinanceParts',
  refuses: chartReasons,
  says: 'Set bridge totals and connectors, football field markers or growth arrow endpoints.',
  input: taking({
    chart: ChartAt,
    connectors: Schema.optional(LineLook.annotate({ description: 'Every bridge connector' })),
    totals: Schema.optional(Schema.Array(PointRef).check(Schema.isMaxLength(1_000))),
    low: Schema.optional(Values),
    high: Schema.optional(Values),
    middle: Schema.optional(Schema.NullOr(Values).annotate({ description: 'null removes the middle marker' })),
    artifact: Schema.optional(Schema.String.check(Schema.isMaxLength(200))),
    oldIsFine: Schema.optional(Schema.Boolean),
    growth: Schema.optional(
      taking({
        series: Schema.optional(SeriesRef),
        from: Schema.optional(PointRef),
        to: Schema.optional(PointRef),
        periods: Schema.optional(
          Schema.NullOr(Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(1_000))).annotate({
            description: 'How many years lie between them, if not one for each point',
          }),
        ),
      }),
    ),
  }),
  resolve: (file, input, context) => {
    const found = chartAt(file, input.chart)
    if (isRefusal(found)) return found
    const chart = dataOf(found),
      to = new Gathering(file.charts, context, input, found.at),
      totals: number[] = [],
      [first] = shownSeries(chart.spec)
    const read = (given: typeof input.low | null, series: number): Data | undefined | Refusal<ChartReason> =>
        given === undefined || given === null ? undefined : to.values(given, undefined, { part: 'values', series }),
      low = read(input.low, fieldRoles.low),
      high = read(input.high, fieldRoles.high),
      middle = read(input.middle, fieldRoles.middle)
    if (isRefusal(low)) return low
    if (isRefusal(high)) return high
    if (isRefusal(middle)) return middle
    const series = input.growth?.series === undefined ? first : seriesNamed(chart, input.growth.series)
    if (isRefusal(series)) return series
    if (series === undefined) return chartStep(found, chart)
    const hidden = hiddenRows(file, found, series.number)
    for (const wanted of input.totals ?? []) {
      const key = pointNamed(chart, series, wanted, hidden)
      if (isRefusal(key)) return key
      totals.push(key)
    }
    const from = input.growth?.from === undefined ? undefined : pointNamed(chart, series, input.growth.from, hidden),
      until = input.growth?.to === undefined ? undefined : pointNamed(chart, series, input.growth.to, hidden)
    if (isRefusal(from)) return from
    if (isRefusal(until)) return until
    const next = withFinanceParts(
      chart,
      {
        connectors: input.connectors,
        totals: input.totals === undefined ? undefined : [...new Set(totals)],
        low,
        high,
        middle: input.middle === null ? null : middle,
        growth:
          input.growth === undefined
            ? undefined
            : {
                series: input.growth.series === undefined ? undefined : series.number,
                from,
                to: until,
                periods: input.growth.periods,
              },
      },
      found.house,
    )
    const replaced = new Set([
      ...(low === undefined ? [] : [fieldRoles.low]),
      ...(high === undefined ? [] : [fieldRoles.high]),
      ...(input.middle === undefined ? [] : [fieldRoles.middle]),
    ])
    return isRefusal(next)
      ? next
      : chartStep(found, next, [
          ...(replaced.size === 0 ? [] : linksWithout(file, found.at, replaced)),
          ...newLinks(to.links),
        ])
  },
  example: { chart: 'Slide 1/Bridge', totals: ['2024', '2025'] },
})
