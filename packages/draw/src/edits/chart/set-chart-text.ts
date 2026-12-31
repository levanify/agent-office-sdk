import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import { withText } from '../../charts/change-look.ts'
import { chartReasons } from '../../charts/chart.ts'
import { seriesNamed } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { Gathering, nameFrom } from '../../changing/chart-source.ts'
import { chartAt, chartStep, newLinks } from '../../changing/chart-step.ts'
import { ChartAt, LabelLook, SeriesRef, Words } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

export const setChartText = defineEdit<HasCharts, WritesCharts>()({
  ...asStep,
  name: 'setChartText',
  refuses: chartReasons,
  says: 'Set chart title, all series labels, legend or data table. null removes.',
  input: taking({
    chart: ChartAt,
    title: Schema.optional(
      Schema.NullOr(Schema.String.check(Schema.isMaxLength(2_000))).annotate({
        description: 'A text, or = and a cell, such as =Revenue!A1',
      }),
    ),
    titleWords: Schema.optional(Words),
    labels: Schema.optional(Schema.NullOr(LabelLook)),
    legend: Schema.optional(Schema.NullOr(Schema.Literals(['right', 'left', 'top', 'bottom', 'corner']))),
    legendLeavesOut: Schema.optional(Schema.Array(SeriesRef).check(Schema.isMaxLength(255))),
    legendWords: Schema.optional(Words),
    table: Schema.optional(Schema.Boolean),
  }),
  resolve: (file, { chart: address, title, legendLeavesOut, ...change }, context) => {
    const found = chartAt(file, address)
    if (isRefusal(found)) return found
    const to = new Gathering(file.charts, context, {}, found.at),
      named = title === null || title === undefined ? title : nameFrom(to, title),
      leftOut: number[] = []
    if (isRefusal(named)) return named
    for (const wanted of legendLeavesOut ?? []) {
      const series = seriesNamed(found.chart, wanted)
      if (isRefusal(series)) return series
      leftOut.push(series.number)
    }
    const next = withText(
      found.chart,
      { ...change, title: named, legendLeavesOut: legendLeavesOut === undefined ? undefined : leftOut },
      found.house,
    )
    return isRefusal(next) ? next : chartStep(found, next, newLinks(to.links))
  },
  example: { chart: 'Slide 1/Chart 1', title: 'Cloud now makes more than half of revenue', legend: 'bottom' },
})
