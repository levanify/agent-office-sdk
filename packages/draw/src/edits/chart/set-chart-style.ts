import type { SlicePin } from '../../charts/chart-spec.ts'
import { quadrants, sliceAngle } from '../../charts/slice-pin.ts'
import { bubbleSizes } from '../../charts/bubble-size.ts'
import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { withStyle } from '../../charts/change-look.ts'
import { chartReasons } from '../../charts/chart.ts'
import { pointNamed, seriesNamed, shownSeries } from '../../charts/find-in-chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { ChartColour } from '../../charts/looks.ts'
import { chartAt, chartStep, hiddenRows } from '../../changing/chart-step.ts'
import { ChartAt, GridLook, PointRef, SeriesRef } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

export const setChartStyle = defineEdit<HasCharts, WritesCharts>()({
  ...asStep,
  name: 'setChartStyle',
  refuses: chartReasons,
  says: 'Style chart colours, bar gaps, grid, background and text size.',
  input: taking({
    chart: ChartAt,
    colours: Schema.optional(
      Schema.Array(ChartColour)
        .check(Schema.isMinLength(1), Schema.isMaxLength(255))
        .annotate({ description: 'In series or pie slice order. Candlestick: rising, falling' }),
    ),
    gap: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(500)).annotate({
        description: '% of bar width',
      }),
    ),
    overlap: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(-100), Schema.isLessThanOrEqualTo(100))),
    alignClusterLabels: Schema.optional(
      Schema.Boolean.annotate({ description: 'Outside labels. Office places each separately' }),
    ),
    bubbleSize: Schema.optional(Schema.Literals(bubbleSizes)),
    bubbleScale: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(300)).annotate({
        description: 'Diameter in %',
      }),
    ),
    gridlines: Schema.optional(GridLook),
    background: Schema.optional(Schema.Union([Schema.Literal('none'), ChartColour])),
    size: Schema.optional(
      Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(400)).annotate({
        description: 'Text size in points',
      }),
    ),
    font: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))),
    areaBlanks: Schema.optional(
      Schema.Literals(['office', 'gap', 'interpolate']).annotate({
        description: 'Inner blanks of stacked areas, before normalizing. Office may show zero.',
      }),
    ),
    slicePin: Schema.optional(
      Schema.NullOr(taking({ series: SeriesRef, point: PointRef, endAt: Schema.Literals(quadrants) })).annotate({
        description: 'Lock slice end, clockwise from top. null releases.',
      }),
    ),
    hole: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(90)).annotate({
        description: 'Hole as % of radius. 0 closes it. Office shows 1% at zero.',
      }),
    ),
    turned: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(360)).annotate({
        description: 'First pie slice start in degrees',
      }),
    ),
    blanks: Schema.optional(Schema.Literals(['gap', 'zero', 'joined'])),
  }),
  resolve: (file, { chart: address, slicePin, ...change }) => {
    const found = chartAt(file, address)
    if (isRefusal(found)) return found
    const { plot } = found.chart.spec
    let pin: SlicePin | null | undefined
    if (slicePin !== undefined) {
      if (plot.kind !== 'pie' && plot.kind !== 'rings')
        return refuse('not_that_kind', 'Only a pie or doughnut has slices')
      if (slicePin === null) pin = null
      else {
        if (change.turned !== undefined) return refuse('invalid', 'Choose a fixed angle or a pinned slice')
        const series = seriesNamed(found.chart, slicePin.series)
        if (isRefusal(series)) return series
        const key = pointNamed(found.chart, series, slicePin.point, hiddenRows(file, found, series.number))
        if (isRefusal(key)) return key
        pin = { series: series.number, key, endAt: slicePin.endAt }
        if (sliceAngle(plot, pin) === undefined) return refuse('invalid', 'Choose a visible slice with a nonzero value')
      }
    }
    const next = withStyle(
      found.chart,
      { ...change, slicePin: pin },
      found.house,
      shownSeries(found.chart.spec).map((s) => s.number),
    )
    return isRefusal(next) ? next : chartStep(found, next)
  },
  example: { chart: 'Slide 1/Chart 1', colours: [{ theme: 'accent1' }, { theme: 'accent2' }], gap: 60 },
})
