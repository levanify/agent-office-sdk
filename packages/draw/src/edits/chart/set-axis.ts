import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import { axisNames, withAxis } from '../../charts/change-axis.ts'
import { retitled } from '../../charts/change-look.ts'
import { chartReasons } from '../../charts/chart.ts'
import type { HasCharts, WritesCharts } from '../../charts/has-charts.ts'
import { chartAt, chartStep } from '../../changing/chart-step.ts'
import { ChartAt, GridLook } from '../../changing/chart-words.ts'
import { asStep } from './put-chart-back.ts'

const Limit = Schema.optional(Schema.NullOr(Schema.Finite))
export const setAxis = defineEdit<HasCharts, WritesCharts>()({
  ...asStep,
  name: 'setAxis',
  refuses: chartReasons,
  says: 'Set axis scale, limits, number format, title, unit, labels and grid. Omit to keep, null for auto.',
  input: taking({
    chart: ChartAt,
    axis: Schema.Literals(axisNames).annotate({ description: 'Scatter uses x/y. second_values is opposite values.' }),
    least: Limit.annotate({ description: 'null may start above zero, even on columns' }),
    most: Limit,
    every: Limit.annotate({ description: 'Tick interval' }),
    minorEvery: Limit,
    log: Limit.annotate({ description: 'Log base, e.g. 10. null resets to linear' }),
    format: Schema.optional(Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)))),
    title: Schema.optional(Schema.NullOr(Schema.String.check(Schema.isMaxLength(2_000)))),
    shown: Schema.optional(Schema.Boolean),
    labels: Schema.optional(
      Schema.Literals(['next', 'low', 'high', 'none']).annotate({ description: 'low is below negative values' }),
    ),
    backwards: Schema.optional(Schema.Boolean),
    unit: Limit.annotate({
      description:
        '1000000 for millions. Fixed 100% needs stacked_column or stacked_bar, unit=target, format="0%", shown=true, unitShown=false. Limits in source units.',
    }),
    unitShown: Schema.optional(Schema.Boolean),
    crosses: Schema.optional(
      Schema.Union([Schema.Literals(['auto', 'least', 'most']), Schema.Finite]).annotate({
        description: 'Crossing on other axis',
      }),
    ),
    gridlines: Schema.optional(GridLook),
    minorGridlines: Schema.optional(GridLook),
    marks: Schema.optional(Schema.Literals(['none', 'in', 'out', 'cross'])),
    turned: Schema.optional(
      Schema.NullOr(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-90), Schema.isLessThanOrEqualTo(90))).annotate({
        description: 'Label degrees',
      }),
    ),
    size: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(400))),
    line: Schema.optional(GridLook.annotate({ description: 'Axis line' })),
    lineWidth: Schema.optional(
      Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.25), Schema.isLessThanOrEqualTo(20)),
    ),
    byDate: Schema.optional(Schema.Boolean.annotate({ description: 'Space labels by date' })),
    levels: Schema.optional(
      Schema.Literals(['one', 'all']).annotate({ description: 'Inner only or years below quarters' }),
    ),
    labelEvery: Schema.optional(
      Schema.NullOr(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(10_000))).annotate({
        description: '2 for alternate labels',
      }),
    ),
  }),
  resolve: (file, { chart: address, axis, ...change }) => {
    const found = chartAt(file, address)
    if (isRefusal(found)) return found
    const next = withAxis(found.chart, axis, change, found.house, retitled())
    return isRefusal(next) ? next : chartStep(found, next)
  },
  example: { chart: 'Slide 1/Chart 1', axis: 'values', least: 0, most: 400, format: '#,##0' },
})
